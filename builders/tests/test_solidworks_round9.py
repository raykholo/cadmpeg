"""Round 9: W01a-h, a tube swept along a helix (constant pitch, reversed, counterclockwise, by height, by height and pitch,
a spiral, a tapered helix and a variable-pitch helix).

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The mock checks call order, signatures, enum values and
selection marks; it is not a kernel. What it cannot say is listed in builders/solidworks-api-audit.md, "Round 9".
"""
from builders.gen.emit_solidworks import BUILDER_VERSION
import json
import math
from pathlib import Path
import re
import unittest

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, PROPERTIES
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

AUDIT = Path(__file__).resolve().parents[1] / 'solidworks-api-audit.md'
SPEC = Path(__file__).resolve().parents[1] / 'spec' / 'recipes' / 'solidworks.json'
IDS = ['W01' + v for v in 'abcdefgh']
MITIGATIONS = ('feature-select2-false-but-selected', 'feature-select-by-name', 'start-point-select-type',
               'variable-helix-call-returned-false', 'pierce-relation-skipped')


def near(test, actual, expected):
    test.assertEqual(len(actual), len(expected), (actual, expected))
    for a, b in zip(actual, expected):
        if isinstance(b, bool):
            test.assertIs(a, b, (actual, expected))
        else:
            test.assertAlmostEqual(a, b, places=9, msg=(actual, expected))


class Round9Base(Round4Base):
    def build_one(self, design_id, revision='34.4.0', **flags):
        # Round 10 gave W01 probe candidates; these round-9 tests exercise the default (first) route, one attempt per recipe.
        original = self.scope['probe_candidates']
        self.scope['probe_candidates'] = lambda design: [] if design['id'].startswith('W01') else original(design)
        self.addCleanup(self.scope.__setitem__, 'probe_candidates', original)
        rows, app, entries = self.build([design_id], revision, **flags)
        return rows[design_id], app, entries

    @staticmethod
    def index_of(app, *prefix, start=0):
        for i in range(start, len(app.calls)):
            if app.calls[i][:len(prefix)] == prefix:
                return i
        raise AssertionError('call %r not found' % (prefix,))

    @staticmethod
    def log(entries, step):
        return [e['Err.Description'] for e in entries if e['step'] == step]


class ScopeTests(Round9Base):
    def test_w01_is_scripted_in_the_spec_and_in_both_front_ends(self):
        recipe = next(r for r in json.loads(SPEC.read_text(encoding='utf-8'))['recipes'] if r['id'] == 'W01')
        self.assertIs(recipe['scripted'], True)
        self.assertNotIn('why_not', recipe)
        by_id = {d['id']: d for d in self.designs}
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for design_id in IDS:
            design = by_id[design_id]
            self.assertTrue(design['scripted'], design_id)
            self.assertEqual(design['why_not'], '')
            self.scope['preflight'](design)
            self.assertIn('Case %d: Unsupported = ""' % self.designs.index(design), macro)

    def test_the_version_is_the_one_being_published(self):
        import builders.gen.emit_solidworks as emitter
        import datetime
        # derived, not pinned (the one literal pin is in test_solidworks_version.py): the version built is the one after the last published
        self.assertEqual(emitter.next_version(emitter.LAST_PUBLISHED, datetime.date(2026, 12, 15)), emitter.BUILDER_VERSION)

    def test_every_variant_builds_on_2026_and_on_the_2018_floor(self):
        for revision in ('34.4.0', '26.5.0'):
            rows, app, entries = self.build(IDS, revision)
            self.assertEqual({i: r['status'] for i, r in rows.items()}, {i: 'ok' for i in IDS}, revision)
            for design_id in IDS:
                self.assertEqual(rows[design_id]['files'], [design_id + '.sldprt', design_id + '.step'])

    def test_what_the_adapter_cannot_build_is_refused_not_guessed(self):
        base = next(d for d in self.designs if d['id'] == 'W01a')

        def refuse(index, **changes):
            design = dict(base, ops=[dict(o) for o in base['ops']])
            design['ops'][index] = dict(design['ops'][index], params=dict(design['ops'][index]['params'], **changes))
            with self.assertRaises(self.scope['NotScripted']) as caught:
                self.scope['preflight'](design)
            return str(caught.exception)
        self.assertIn('axis', refuse(1, axis='Z'))
        self.assertIn('kind', refuse(1, kind='coil'))
        self.assertIn('defined_by', refuse(1, defined_by='turns'))
        self.assertIn('taper', refuse(1, taper_angle=100, taper='outward'))
        self.assertIn('start point', refuse(2, start_point=None) + ' start point')
        self.assertIn('curve', refuse(2, curve='nothing'))


class HelixCallTests(Round9Base):
    # (Reversed, Clockwised, Tapered, Outward, Helixdef, Height, Pitch, Revolution, TaperAngle, Startangle): meters, radians.
    EXPECTED = {
        'W01a': (False, True, False, False, 0, 0.02, 0.005, 4.0, 0.0, 0.0),
        'W01b': (True, True, False, False, 0, 0.02, 0.005, 4.0, 0.0, 0.0),
        'W01c': (False, False, False, False, 0, 0.02, 0.005, 4.0, 0.0, 0.0),
        'W01d': (False, True, False, False, 1, 0.02, 0.005, 4.0, 0.0, 0.0),
        'W01e': (False, True, False, False, 2, 0.02, 0.005, 4.0, 0.0, 0.0),
        'W01f': (False, True, False, False, 3, 0.0, 0.005, 4.0, 0.0, 0.0),
        'W01g': (False, True, True, True, 0, 0.02, 0.005, 4.0, math.radians(10), 0.0),
    }

    def test_insert_helix_arguments_per_variant(self):
        for design_id, expected in self.EXPECTED.items():
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id)
                self.assertEqual(row['status'], 'ok', row)
                helix = [c for c in app.calls if c[0] == 'InsertHelix']
                self.assertEqual(len(helix), 1)
                near(self, helix[0][1:], expected)
                self.assertEqual([type(v) for v in helix[0][1:5]], [bool] * 4)
                self.assertIs(type(helix[0][5]), int)
                self.assertEqual([c for c in app.calls if c[0] == 'InsertVariablePitchHelix'], [])

    def test_the_circle_sketch_is_selected_before_the_helix_is_made(self):
        row, app, entries = self.build_one('W01a')
        first_circle = self.index_of(app, 'CreateCircleByRadius')
        self.assertEqual(app.calls[first_circle][1:], (0.0, 0.0, 0.0, 0.01))
        select = self.index_of(app, 'Select2', 'Sketch', False, 0, start=first_circle)
        self.assertLess(select, self.index_of(app, 'InsertHelix'))

    def test_variable_pitch_calls_for_h(self):
        row, app, entries = self.build_one('W01h')
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual([c for c in app.calls if c[0] == 'InsertHelix'], [])
        names = [c[0] for c in app.calls if c[0].startswith(('InsertVariable', 'AddVariable', 'EndVariable'))]
        # Round 13: the first candidate gives the first region as an ordinary segment at height 0 (no FirstPitchAndDiameter).
        self.assertEqual(names, ['InsertVariablePitchHelix', 'AddVariablePitchHelixSegment', 'AddVariablePitchHelixSegment', 'EndVariablePitchHelix'])
        calls = {c[0]: c[1:] for c in app.calls if c[0] in names}
        segments = [c[1:] for c in app.calls if c[0] == 'AddVariablePitchHelixSegment']
        # HeightAndPitch with the region's cumulative height (5 + 8) / 2 mm x 4 revolutions.
        self.assertEqual(calls['InsertVariablePitchHelix'], (False, True, 2, 0.0))
        near(self, segments[0], (0.0, 0.02, 0.005))
        near(self, segments[1], (0.026, 0.02, 0.008))
        self.assertLess(self.index_of(app, 'Select2', 'Sketch', False, 0, start=self.index_of(app, 'CreateCircleByRadius')),
                        self.index_of(app, 'InsertVariablePitchHelix'))

    def test_the_helix_enum_values_are_the_interop_ones_in_the_macro_and_the_mock(self):
        dumped = {'swHelixDefinedBy_PitchAndRevolution': 0, 'swHelixDefinedBy_HeightAndRevolution': 1,
                  'swHelixDefinedBy_HeightAndPitch': 2, 'swHelixDefinedBy_Spiral': 3}
        planes = {'swRefPlaneReferenceConstraint_Perpendicular': 2, 'swRefPlaneReferenceConstraint_Coincident': 4}
        import builders.gen.emit_solidworks as emitter
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for name, value in {**dumped, **planes}.items():
            self.assertEqual(emitter.SW_CONSTANTS[name], value)
            self.assertIn('Private Const %s As Long = %d' % (name, value), macro)
            self.assertIn('%s = %d\n' % (name, value), python)
        self.assertEqual(sw.ENUMS['swHelixDefinedBy_e'], dumped)
        self.assertEqual({k: v for k, v in sw.ENUMS['swRefPlaneReferenceConstraints_e'].items()},
                         {'swRefPlaneReferenceConstraint_Parallel': 1, 'swRefPlaneReferenceConstraint_Perpendicular': 2,
                          'swRefPlaneReferenceConstraint_Coincident': 4, 'swRefPlaneReferenceConstraint_Distance': 8,
                          'swRefPlaneReferenceConstraint_Angle': 16, 'swRefPlaneReferenceConstraint_Tangent': 32,
                          'swRefPlaneReferenceConstraint_OptionOriginOnCurve': 512})

    def test_the_mock_rejects_a_helixdef_that_is_not_in_the_enum(self):
        app = sw.Application('34.4.0')
        with self.assertRaises(ValueError):
            app.record('InsertHelix', False, True, False, False, 4, 0.0, 0.0, 0.0, 0.0, 0.0)


class PlaneAndSweepTests(Round9Base):
    def test_reference_plane_constraints_and_selection_marks(self):
        for design_id in IDS:
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id)
                self.assertEqual(row['status'], 'ok', row)
                plane = [c for c in app.calls if c[0] == 'InsertRefPlane']
                self.assertEqual(plane, [('InsertRefPlane', 2, 0.0, 4, 0.0, 0, 0.0)])
                at = self.index_of(app, 'InsertRefPlane')
                helix = self.index_of(app, 'Select2', 'Helix', False, 0)
                point = self.index_of(app, 'SelectByID2', '', 'VERTEX')
                self.assertLess(helix, point)
                self.assertLess(point, at)
                self.assertEqual(app.calls[point][3:9], (0.01, 0.0, 0.0, True, 1, 0))

    def test_the_circle_sits_on_the_helix_start_in_the_tilted_plane(self):
        row, app, entries = self.build_one('W01a')
        circles = [c for c in app.calls if c[0] == 'CreateCircleByRadius']
        self.assertEqual(len(circles), 2)
        for value in circles[1][1:4]:
            self.assertAlmostEqual(value, 0.0, places=9)
        self.assertAlmostEqual(circles[1][4], 0.001)
        # The plane is tilted 4.55 degrees off Z; the macro never assumed it was square.
        text = ' '.join(self.log(entries, 'LocalPoint'))
        self.assertIn('plane=on_plane', text)
        matrix = [float(v) for v in re.search(r'matrix=([-0-9.e,]+)', text).group(1).split(',')]
        self.assertAlmostEqual(math.degrees(math.atan2(matrix[5], matrix[4])), 4.55, places=2)
        self.assertEqual(len(self.log(entries, 'profile circle')), 1)
        self.assertIn('center in the profile plane sketch (m) = 0, 0, 0', self.log(entries, 'profile circle')[0])
        self.assertEqual(self.log(entries, 'pierce'), ['Pierce relation added between the circle center and the helix'])
        self.assertIn(('SketchAddConstraints', 'sgATPIERCE'), app.calls)
        self.assertIs(app.pierced, True)

    def test_a_circle_that_is_not_in_the_profile_plane_is_refused(self):
        original = self.scope['Builder'].point

        def off_plane(builder, point):
            local = original(builder, point)
            return (local[0], local[1], 0.002) if builder.sketch_plane == 'on_plane' else local
        from unittest.mock import patch
        with patch.object(self.scope['Builder'], 'point', off_plane):
            row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the profile plane does not contain the helix start', row['error'])
        self.assertEqual([c for c in app.calls if c[0] == 'InsertProtrusionSwept3'], [])

    def test_the_sweep_takes_the_sketch_at_mark_1_and_the_helix_at_mark_4(self):
        for design_id in IDS:
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id)
                profile = self.index_of(app, 'Select2', 'Sketch', False, 1)
                path = self.index_of(app, 'Select2', 'Helix', True, 4, start=profile)
                sweep = self.index_of(app, 'InsertProtrusionSwept3', start=path)
                self.assertEqual(app.calls[sweep][1:], (False, False, 0, False, False, 0, 0, False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True))

    def test_expect_json_is_checked_before_saving(self):
        for design_id, text in (('W01a', 'volume'), ('W01f', 'size')):
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id, geometry={design_id: dict(volume=789.57, bbox=[[-11, -0.997, -11], [11, 20.997, 11]])})
                self.assertEqual(row['status'], 'failed')
                self.assertIn('result differs from expect.json', row['error'])
                self.assertIn(text, row['error'])
                self.assertNotIn(design_id + '.sldprt', self.files)
        # Round 16: the mock builds expect.json's checked volume, which for SolidWorks is 'solidworks_volume' (791.888).
        row, app, entries = self.build_one('W01a')
        self.assertIn('volume=791.8880', self.log(entries, 'expect check')[0])

    def test_the_expect_entries_that_are_not_numbers_are_not_invented(self):
        # g and h carry volume null and manual notes only; only their bounds are checked.
        row, app, entries = self.build_one('W01g')
        report = self.log(entries, 'expect check')[0]
        self.assertNotIn('volume', report)
        self.assertIn('sizeX=28.1730', report)
        row, app, entries = self.build_one('W01h')
        self.assertNotIn('volume', self.log(entries, 'expect check')[0])


class ReadBackTests(Round9Base):
    def test_the_definition_solidworks_shows_is_logged_for_every_variant(self):
        wanted = {
            'W01a': ('DefinedBy=0', 'Height=20 mm', 'Pitch=5 mm', 'Revolution=4', 'Clockwise=True', 'ReverseDirection=False', 'Taper=False', 'VariablePitch=False'),
            'W01b': ('ReverseDirection=True',),
            'W01c': ('Clockwise=False',),
            'W01d': ('DefinedBy=1', 'Height=20 mm', 'Pitch=5 mm', 'Revolution=4'),
            'W01e': ('DefinedBy=2', 'Height=20 mm', 'Pitch=5 mm', 'Revolution=4'),
            'W01f': ('DefinedBy=3', 'Pitch=5 mm', 'Revolution=4'),
            'W01g': ('Taper=True', 'TaperAngle=10 deg', 'TaperOutward=True'),
            'W01h': ('Height=26 mm', 'Pitch=5 mm', 'Revolution=4', 'VariablePitch=True', 'PitchCount=2'),
        }
        for design_id, parts in wanted.items():
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id)
                lines = self.log(entries, 'helix read-back')
                self.assertEqual(len(lines), 1)
                self.assertTrue(lines[0].startswith('%s curve: ' % ('spiral' if design_id == 'W01f' else 'helix')), lines[0])
                for part in parts:
                    self.assertIn(part, lines[0])
                self.assertEqual([c for c in app.calls if c[0] == 'GetDefinition' and c[1] == 'Helix'], [('GetDefinition', 'Helix')])

    def test_the_variable_pitch_height_shown_is_what_is_logged_not_what_was_assumed(self):
        row, app, entries = self.build_one('W01h', variable_height_shown=0.0312)
        self.assertEqual(row['status'], 'ok', row)
        self.assertIn('Height=31.2 mm', self.log(entries, 'helix read-back')[0])

    def test_a_definition_that_differs_from_the_recipe_fails_after_it_is_logged(self):
        for override, text in (({'Revolution': 3.0}, 'Revolution 3, expected 4'), ({'Height': 0.025}, 'Height 25, expected 20'),
                               ({'Pitch': 0.004}, 'Pitch 4, expected 5')):
            with self.subTest(override=override):
                row, app, entries = self.build_one('W01a', helix_readback_overrides=override)
                self.assertEqual(row['status'], 'failed')
                self.assertIn('differs from the recipe', row['error'])
                self.assertIn(text, row['error'])
                self.assertEqual(len(self.log(entries, 'helix read-back')), 1)
                self.assertEqual([c for c in app.calls if c[0] == 'InsertProtrusionSwept3'], [])
        row, app, entries = self.build_one('W01h', helix_readback_overrides={'VariablePitch': False})
        self.assertEqual(row['status'], 'failed')
        self.assertIn('VariablePitch False, expected a variable-pitch helix', row['error'])

    def test_a_missing_definition_is_logged_and_the_build_goes_on(self):
        from unittest.mock import patch
        with patch.object(sw.Feature, 'GetDefinition', lambda self: None):
            row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'ok', row)
        self.assertIn('the helix definition is unavailable', self.log(entries, 'helix read-back')[0])


class FailureTests(Round9Base):
    def test_no_helix_feature_is_an_explicit_failure(self):
        row, app, entries = self.build_one('W01a', helix_not_created=True)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('InsertHelix created no helix or spiral feature (the newest feature is Sketch', row['error'])
        self.assertNotIn('W01a.sldprt', self.files)
        self.assertEqual([c for c in app.calls if c[0] in ('InsertRefPlane', 'InsertProtrusionSwept3')], [])

    def test_a_feature_that_is_not_a_helix_is_refused_by_its_type_name(self):
        from unittest.mock import patch
        with patch.object(sw.Feature, 'GetTypeName2', lambda self: 'RefCurve' if self.kind == 'Helix' else self.kind):
            row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('InsertHelix created no helix or spiral feature (the newest feature is RefCurve', row['error'])

    def test_the_variable_pitch_sequence_that_creates_nothing_fails_explicitly(self):
        from unittest.mock import patch
        with patch.object(sw.FeatureManager, 'EndVariablePitchHelix', lambda self: None):
            row, app, entries = self.build_one('W01h')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('EndVariablePitchHelix created no helix or spiral feature', row['error'])

    def test_no_plane_is_an_explicit_failure(self):
        row, app, entries = self.build_one('W01a', plane_not_created=True)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('InsertRefPlane created no RefPlane feature', row['error'])
        self.assertIn('selected=2', row['error'])

    def test_a_start_point_that_cannot_be_selected_names_every_type_tried(self):
        row, app, entries = self.build_one('W01a', point_select_types=set())
        self.assertEqual(row['status'], 'failed')
        for kind in ('VERTEX', 'POINT', 'EXTSKETCHPOINT'):
            self.assertIn(kind + ' returned False, selected 0', row['error'])
        self.assertIn('could not be selected at (10, 0, 0) mm', row['error'].replace('-0)', '0)'))
        self.assertEqual([c for c in app.calls if c[0] == 'InsertRefPlane'], [])

    def test_a_missing_sketch_is_refused_at_the_helix(self):
        from unittest.mock import patch
        with patch.object(sw.Feature, 'Select2', lambda self, append, mark: False):
            row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('selection failed', row['error'])


class MitigationTests(Round9Base):
    def test_select2_false_but_selected_is_confirmed_by_the_count(self):
        for revision in ('34.4.0', '26.5.0'):
            row, app, entries = self.build_one('W01a', revision, select2_false_but_selects=True)
            self.assertEqual(row['status'], 'ok', row)
            counts = row['mitigations']['feature-select2-false-but-selected']
            self.assertEqual(counts['count'], 3)  # the plane's curve, the profile plane, the sweep path
            self.assertEqual(counts['primary_failed'], counts['fallback_ok'])
            # Select2 was not called twice for a feature that was already selected.
            self.assertEqual(len([c for c in app.calls if c[:2] == ('Select2', 'Helix')]), 3)

    def test_a_helix_that_select2_cannot_select_is_selected_by_name(self):
        row, app, entries = self.build_one('W01a', select2_nothing_kinds={'Helix'})
        self.assertEqual(row['status'], 'ok', row)
        by_name = [c for c in app.calls if c[0] == 'SelectByID2' and c[2] == 'REFERENCECURVES']
        self.assertEqual(len(by_name), 2)  # the plane's curve and the sweep path
        self.assertEqual(by_name[0][1], by_name[1][1])  # the same helix, by its name
        self.assertTrue(by_name[0][1].startswith('Helix'))
        self.assertEqual(by_name[0][7], 0)
        self.assertEqual(by_name[1][7], 4)
        counts = row['mitigations']['feature-select-by-name']
        self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (2, 2, 2))

    def test_the_start_point_falls_back_to_the_next_selection_type(self):
        row, app, entries = self.build_one('W01a', point_select_types={'POINT'})
        self.assertEqual(row['status'], 'ok', row)
        tried = [c[2] for c in app.calls if c[0] == 'SelectByID2' and c[2] in ('VERTEX', 'POINT', 'EXTSKETCHPOINT')]
        self.assertEqual(tried, ['VERTEX', 'POINT'])
        self.assertEqual(row['mitigations']['start-point-select-type'], dict(count=1, primary_failed=1, fallback_ok=1))
        row, app, entries = self.build_one('W01a')
        self.assertNotIn('start-point-select-type', row['mitigations'])

    def test_selectbyid2_returning_false_but_selecting_is_accepted_by_the_count(self):
        row, app, entries = self.build_one('W01a', select_by_id2_returns_false=True)
        self.assertEqual(row['status'], 'ok', row)

    def test_a_pierce_relation_that_fails_is_logged_and_the_build_goes_on(self):
        for revision in ('34.4.0', '26.5.0'):
            row, app, entries = self.build_one('W01a', revision, pierce_fails=True)
            self.assertEqual(row['status'], 'ok', row)
            self.assertEqual(row['mitigations']['pierce-relation-skipped'], dict(count=1, primary_failed=1, fallback_ok=1))
            text = self.log(entries, 'pierce')[0]
            self.assertIn('Pierce relation not added (SketchAddConstraints failed)', text)
            self.assertIn('on the helix start', text)
            self.assertFalse(app.pierced)
            self.assertEqual(app.selections, [])

    def test_variable_pitch_calls_that_return_false_are_noted_and_the_feature_decides(self):
        row, app, entries = self.build_one('W01h', variable_helix_refused=True)
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['mitigations']['variable-helix-call-returned-false']['count'], 1)
        self.assertIn('InsertVariablePitchHelix returned False', ' '.join(self.log(entries, 'helix')))

    def test_every_new_mitigation_is_in_both_front_ends_and_the_audit(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        audit = AUDIT.read_text(encoding='utf-8')
        self.assertIn('## Round 9', audit)
        section = audit.split('## Round 9', 1)[1]
        for name in MITIGATIONS:
            with self.subTest(mitigation=name):
                self.assertIn('"%s"' % name, macro)
                self.assertIn("'%s'" % name, python)
                self.assertIn('`%s`' % name, section)
        # Always-on: none of them waits for revision 34.
        for line in macro.splitlines():
            if re.search(r'RecordMitigation "(%s)"' % '|'.join(MITIGATIONS), line):
                self.assertTrue(line.rstrip().endswith('True, True') or line.rstrip().endswith('False, True'), line)


class SignatureAndVbaTests(Round9Base):
    def test_new_calls_have_the_interop_signatures(self):
        self.assertEqual(METHODS['IModelDoc2']['InsertHelix'], 'BBBBIDDDDD')
        self.assertEqual(METHODS['IModelDoc2']['SketchAddConstraints'], 'S')
        self.assertEqual(METHODS['IFeatureManager']['InsertVariablePitchHelix'], 'BBID')
        self.assertEqual(METHODS['IFeatureManager']['AddVariablePitchHelixFirstPitchAndDiameter'], 'DD')
        self.assertEqual(METHODS['IFeatureManager']['AddVariablePitchHelixSegment'], 'DDD')
        self.assertEqual(METHODS['IFeatureManager']['EndVariablePitchHelix'], '')
        self.assertEqual(METHODS['IHelixFeatureData']['GetRegionParameterAtIndex'], 'II')
        self.assertEqual(METHODS['ISketchArc']['GetCenterPoint2'], '')
        for member in ('DefinedBy', 'Height', 'Pitch', 'Revolution', 'StartingAngle', 'ReverseDirection', 'Clockwise', 'Taper',
                       'TaperAngle', 'TaperOutward', 'VariablePitch', 'PitchCount'):
            self.assertIn(member, PROPERTIES['IHelixFeatureData'])
        audit = AUDIT.read_text(encoding='utf-8').split('## Round 9', 1)[1]
        for name in ('InsertHelix', 'InsertVariablePitchHelix', 'AddVariablePitchHelixFirstPitchAndDiameter', 'AddVariablePitchHelixSegment',
                     'EndVariablePitchHelix', 'IHelixFeatureData', 'InsertRefPlane', 'SelectByID2', 'SketchAddConstraints', 'GetCenterPoint2'):
            self.assertIn(name, audit)

    def test_the_mock_enforces_the_signatures(self):
        app = sw.Application('34.4.0')
        doc = app.NewDocument(app.GetUserPreferenceStringValue(8), 0, 0.0, 0.0)
        with self.assertRaises(AssertionError):
            doc.InsertHelix(False, True, False, False, 0, 0.02, 0.005, 4.0, 0.0)
        with self.assertRaises(TypeError):
            doc.InsertHelix(0, True, False, False, 0, 0.02, 0.005, 4.0, 0.0, 0.0)
        with self.assertRaises(AssertionError):
            doc.FeatureManager.AddVariablePitchHelixSegment(4.0, 0.02)

    def test_the_vba_makes_the_same_calls_and_passes_the_lint(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertEqual(bare_references(macro), [])
        validate_vba_dispatch(macro)
        index = self.designs.index(next(d for d in self.designs if d['id'] == 'W01a'))
        body = macro.split('Private Sub Build%d()' % index, 1)[1].split('End Sub', 1)[0]
        body = re.sub(r'(?m)^\d+ ', '', body)
        self.assertIn('BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")', body)
        self.assertIn('PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)', body)
        self.assertIn('StartSketchOnFeature Ref("profile_plane")', body)
        self.assertIn('ProfileCentre p', body)
        self.assertIn('PierceCircle segment, Ref("curve")', body)
        self.assertIn('SweepAlongHelix(Ref("profile"), Ref("curve"))', body)  # round 13: it selects the path (SelectSweepPath) and picks the route
        self.assertIn('Remember "curve", feature', body)
        self.assertIn('Remember "profile_plane", feature', body)

    def test_the_vba_variants_differ_where_the_recipes_do(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

        def body(design_id):
            index = self.designs.index(next(d for d in self.designs if d['id'] == design_id))
            return re.sub(r'(?m)^\d+ ', '', macro.split('Private Sub Build%d()' % index, 1)[1].split('End Sub', 1)[0])
        self.assertIn('BuildHelix(Ref("axis_circle"), 0, True, True,', body('W01b'))
        self.assertIn('BuildHelix(Ref("axis_circle"), 0, False, False,', body('W01c'))
        self.assertIn('BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#,', body('W01d'))
        self.assertIn('BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#,', body('W01e'))
        self.assertIn('BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#,', body('W01f'))
        self.assertIn('"spiral curve")', body('W01f'))
        self.assertIn('BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, %r#, 0.0#,' % math.radians(10), body('W01g'))
        self.assertIn('BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")', body('W01h'))

    def test_the_vba_helpers_make_the_documented_calls(self):
        macro = re.sub(r'(?m)^\d+ ', '', self.artifacts['builders/dist/solidworks/FixtureBuilder.bas'])
        for text in ('doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle',
                     'doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)',
                     'doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(pitch, diameter)',
                     'doc.FeatureManager.AddVariablePitchHelixSegment(height, diameter, pitch)',
                     'Set candidate = doc.FeatureManager.EndVariablePitchHelix()',
                     'doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)',
                     'doc.SketchAddConstraints "sgATPIERCE"', 'Set helixData = helix.GetDefinition()', 'Set centrePoint = circleSegment.GetCenterPoint2()',
                     'kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")'):
            self.assertIn(text, macro)
        # Each helper assigns only its own name (the lint's rule), and the read-back fails explicitly.
        for name in ('BuildHelix', 'BuildVariableHelix', 'PlaneNormalToCurve', 'NewFeatureAfter', 'NewestName', 'YesNo'):
            self.assertIn('Set %s = ' % name if name not in ('NewestName', 'YesNo') else '%s = ' % name, macro)
        self.assertIn('created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is "', macro)

    def test_the_python_twin_and_the_macro_log_the_same_steps(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for step in ('helix read-back', 'profile circle', 'pierce'):
            self.assertIn('"%s"' % step, macro)
            self.assertIn("'%s'" % step, python)
        for text in ('differs from the recipe', 'does not contain the helix start', 'could not be selected at', 'the helix definition is unavailable'):
            self.assertIn(text.lower(), macro.lower())
            self.assertIn(text.lower(), python.lower())


class InsertOffsetFaceDistanceTests(Round4Base):
    """A05b (field, 34.4.0): the offset insert's distance mate between two circular edges came back as error 0 with and without
    limits. Fallback: a distance mate between the planar end faces the edges bound (A02/A03 face distance mates build)."""
    IDS = ('P03a', 'P16a', 'A05a', 'A05b')

    def setUp(self):
        super().setUp()
        self.scope['probe_candidates'] = lambda design: []

    @staticmethod
    def distance(app):
        return [c for c in app.calls if c[0] == 'AddMate5' and c[1] == 5]

    def test_the_end_faces_take_the_offset_when_the_edge_distance_mate_fails(self):
        rows, app, entries = self.build(self.IDS, '34.4.0', edge_distance_error=True)
        self.assertEqual(rows['A05a']['status'], 'ok')
        row = rows['A05b']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['mitigations']['insert-offset-face-distance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        # Edge call with limits, edge call with limits 0, then the face call: anti-aligned, same offset.
        self.assertEqual([(c[2], c[4], c[5], c[6]) for c in self.distance(app)], [(1, 0.002, 0.002, 0.002), (1, 0.002, 0.0, 0.0), (1, 0.002, 0.002, 0.002)])
        self.assertEqual(len([c for c in app.calls if c[0] == 'GetTwoAdjacentFaces2']), 2)
        self.assertEqual(len([c for c in app.calls if c[0] == 'AddMate5' and c[1] == 1]), 2)  # both concentric mates kept

    def test_closest_is_tried_when_anti_aligned_fails(self):
        rows, app, entries = self.build(self.IDS, '34.4.0', edge_distance_error=True, face_distance_align1_error=True)
        self.assertEqual(rows['A05b']['status'], 'ok', rows['A05b'])
        self.assertEqual([c[2] for c in self.distance(app)][-2:], [1, 2])
        self.assertEqual(rows['A05b']['mitigations']['insert-offset-face-distance']['fallback_ok'], 1)

    def test_without_the_defect_no_fallback_runs(self):
        rows, app, entries = self.build(self.IDS, '34.4.0')
        self.assertEqual(rows['A05b']['status'], 'ok')
        self.assertNotIn('insert-offset-face-distance', rows['A05b']['mitigations'])
        self.assertEqual(len(self.distance(app)), 1)

    def test_no_end_face_is_a_clear_failure_naming_the_adjacent_faces(self):
        def setup(app):
            app.adjacent_faces = (sw.Face(app, (0, 0, 0), (1, 0, 0), cylinder=((0, 0, 0), (0, 0, 1), 0.0025)), None)
        rows, app, entries = self.build(self.IDS, '34.4.0', setup=setup, edge_distance_error=True)
        row = rows['A05b']
        self.assertEqual(row['status'], 'failed')
        for text in ('AddMate5 error 0', 'face distance fallback found no end face', 'face 1: not planar', 'face 2: none'):
            self.assertIn(text, row['error'])
        self.assertEqual(row['mitigations']['insert-offset-face-distance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('RecordMitigation "insert-offset-face-distance", True, True', 'GetTwoAdjacentFaces2()', 'ComponentEdgeEndFace(edgeSpecA)',
                     'For tryAlign = swMateAlignANTI_ALIGNED To swMateAlignCLOSEST', 'fallbackSuccesses("insert-offset-face-distance")',
                     'edgeSpecA = Array("P16a", "edge"', 'edgeSpecB = Array("P03a", "edge"', 'surface.IsPlane()', 'circleData = curve.CircleParams'):
            self.assertIn(text, macro)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for text in ("record_mitigation('insert-offset-face-distance'", 'GetTwoAdjacentFaces2()', 'def circular_edge_end_face', 'swMateAlignCLOSEST'):
            self.assertIn(text, python)



if __name__ == '__main__':
    unittest.main()
