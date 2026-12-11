"""Round 19: the assembly recipes A11 to A19 and A25 (booklet v1.80) in the SolidWorks builder.

Every twin builds in the mock, the builder reads every leaf instance's world transform back (IComponent2.GetTotalTransform, nested
subassemblies composed) and these tests compare that with expect.json's `assemblies` answer read here, independently of the
numbers the generator embedded. The mock solves coincident, distance and angle mates for planes and points (a tiny solver), so a
wrong selection order, alignment or flip shows up as a wrong pose. Nothing here ran on a real SolidWorks: the unproven steps
(limit-mate arguments, SelectByID2 names of origin points and default planes, the MateGroup walk, SetSuppression2 of a mate) are
logged and have failure-injection tests for their fallbacks."""
import json
from pathlib import Path
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base

ROOT = Path(__file__).resolve().parents[2]
ANSWERS = json.loads((ROOT / 'expect.json').read_text())['assemblies']
PARTS = ('P01a', 'P02a', 'P16a')
SCRIPTED = ('A11a A11b A11c A12a A12b A12c A13a A13b A14a A14b A14c A15a A15b A15c A16a A16b A16c A17a A17b '
            'A18a A18b A18c A19a A19b A19c A25a A25b A25c A25d').split()
LANE_2 = 'A20a A20b A20c A21a A21b A21c A22a A22b A23a A23b A23c A26a A26b'.split()


class Round19Base(Round4Base):
    def build_asm(self, ids, **flags):
        wanted = set(ids)
        needed = set(PARTS) | wanted
        return self.build(tuple(d['id'] for d in self.designs if d['id'] in needed), **flags)

    def read_world(self, ids, **flags):
        """Build, and read every leaf instance's world transform with a read of my own (not the builder's check)."""
        seen = {}
        original = self.scope['Builder'].check_placements
        def spy(builder, expected):
            seen[self.scope['current_identity']] = {item['path']: builder.locate(item['path']).GetTotalTransform(True).ArrayData
                                                    for item in expected['instances'] if not item.get('suppressed')}
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', spy):
            rows, app, entries = self.build_asm(ids, **flags)
        return rows, app, entries, seen


class AnswerKeyReadBack(Round19Base):
    def test_nested_pair_placements(self):
        rows, app, entries, seen = self.read_world(('A27b', 'A27a'))
        self.assertEqual(rows['A27a']['status'], 'ok', rows['A27a'])
        self.assertTrue(rows['A27a']['placements'].startswith('pass'))
        centres = {tuple(round(float(v)*1000, 6) for v in t[9:12])
                   for t in seen['A27a'].values()}
        self.assertEqual(centres, {(0, 0, 0), (15, 0, 0), (0, 25, 0), (0, 40, 0)})

    def test_every_twin_builds_and_the_world_poses_match_expect_json(self):
        rows, app, entries, seen = self.read_world(SCRIPTED)
        for design_id in SCRIPTED:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertTrue(rows[design_id]['placements'].startswith('pass'), rows[design_id]['placements'])
                key = ANSWERS[design_id]
                for item in key['instances']:
                    if item.get('suppressed'):
                        continue
                    values = [float(v) for v in seen[design_id][item['path']]]
                    t = [v * 1000 for v in values[9:12]]
                    for got, want in zip(t, item['t']):
                        self.assertAlmostEqual(got, want, delta=0.01, msg=(design_id, item['path'], 't'))
                    if key.get('score_R', True) and item.get('R_scored', True):
                        rotation = [[values[3 * j + i] for j in range(3)] for i in range(3)]
                        for r in range(3):
                            for c in range(3):
                                self.assertAlmostEqual(rotation[r][c], item['R'][r][c], delta=1e-4, msg=(design_id, item['path'], 'R'))
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_suppressed_instances_are_listed_and_not_read(self):
        rows, *_ = self.build_asm(('A25b', 'A25c'))
        self.assertIn('1 suppressed not read', rows['A25b']['placements'])
        self.assertIn('2 instances read back', rows['A25c']['placements'])
        self.assertTrue(ANSWERS['A25b']['instances'][1]['suppressed'])

    def test_the_answer_is_embedded_at_generation_and_not_read_at_runtime(self):
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        by_id = {d['id']: d for d in self.designs}
        self.assertEqual(by_id['A15b']['placements']['instances'][1]['R'][0][:2], [0.866025, -0.5])
        self.assertEqual(by_id['A19b']['placements']['instances'][1]['R_scored'], False)
        self.assertEqual(by_id['A20a']['placements']['score_R'], False)
        for text in (python, macro):
            self.assertNotIn('EXPECT_JSON', text)
            self.assertNotIn("'expect.json'", text)
            self.assertNotIn('"expect.json"', text)
        self.assertIn('CheckPlacement "mid2/pair/block", Array(80.0#, 0.0#, 0.0#)', macro)

    def test_a_wrong_placement_is_reported_not_hidden(self):
        # The part is moved 1 mm after the mates, just before the read-back (a mate that moves it is the builder's own pose check, tested in
        # test_solidworks_round19c_asm.py); the placement check then names it, and the recipe is not "ok" although its files are kept.
        original = self.scope['Builder'].check_placements
        def nudge(builder, expected):
            component = builder.components['block2']
            values = list(component.transform.ArrayData)
            values[9] += 0.001
            component.transform = sw.MathTransform(component.app, tuple(values))
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', nudge):
            rows, app, entries = self.build_asm(('A14a',))
        self.assertEqual(rows['A14a']['status'], 'failed')
        self.assertTrue(rows['A14a']['placements'].startswith('fail'), rows['A14a']['placements'])
        self.assertRegex(rows['A14a']['placements'], r'block2: t = \(\d+,0,10\) mm, expected \(0,0,10\)')
        self.assertTrue(rows['A14a']['error'].startswith('placement check: fail (1 of 2)'), rows['A14a']['error'])
        self.assertEqual(rows['A14a']['files'], ['A14a.sldasm', 'A14a.step'])
        self.assertIn('A14a.sldasm', self.files)                     # saved, and so in the zip
        self.assertTrue(any(e['step'] == 'placement check' and e['Err.Description'].startswith('fail') for e in entries))

    def test_a_rotation_read_the_other_way_round_is_named(self):
        # A turn about Z of 90 degrees, with the nine numbers transposed, is the turn of -90 degrees: the report says so.
        original = sw.Component.GetTotalTransform
        def transposed(component, include):
            values = list(original(component, include).ArrayData)
            values[0:9] = [values[3 * j + i] for i in range(3) for j in range(3)]
            return sw.MathTransform(component.app, tuple(values))
        with patch.object(sw.Component, 'GetTotalTransform', transposed):
            rows, *_ = self.build_asm(('A11a',))
        self.assertTrue(rows['A11a']['placements'].startswith('fail'))
        self.assertIn('it matches when read the other way round', rows['A11a']['placements'])


class PartsAndSubassemblies(Round19Base):
    def test_the_same_part_twice_is_two_instances_of_one_file(self):
        names = {}
        original = self.scope['Builder'].check_placements
        def spy(builder, expected):
            names[self.scope['current_identity']] = {label: str(c.Name2) for label, c in builder.components.items()}
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', spy):
            rows, app, entries = self.build_asm(('A11a',))
        self.assertEqual(names['A11a'], {'block': 'P01a-1', 'block2': 'P01a-2'})
        self.assertEqual([c[1] for c in self.calls(app, 'AddComponent5')], ['P01a', 'P01a'])

    def test_subassembly_files_are_built_first_saved_beside_the_top_file_and_inserted_by_name(self):
        rows, app, entries = self.build_asm(('A12a', 'A13b'))
        self.assertEqual(rows['A12a']['files'], ['A12a.sldasm', 'A12a.step', 'A12-sub.sldasm'])
        self.assertEqual(rows['A13b']['files'], ['A13b.sldasm', 'A13b.step', 'A13-pair.sldasm', 'A13-mid.sldasm'])
        saves = [c[1] for c in self.calls(app, 'SaveAs')]
        a13 = saves[saves.index('A13-pair.sldasm'):]
        self.assertEqual(a13[:4], ['A13-pair.sldasm', 'A13-mid.sldasm', 'A13b.sldasm', 'A13b.step'])
        self.assertLess(saves.index('A12-sub.sldasm'), saves.index('A12a.sldasm'))
        inserted = [(c[1], c[2]) for c in self.calls(app, 'AddComponent5') if c[1].startswith('A1')]
        self.assertEqual(inserted, [('A12-sub', 0), ('A13-pair', 0), ('A13-mid', 0), ('A13-mid', 0)])
        # The one file is zipped once however many recipes list it.
        self.assertEqual(len([n for n in self.zip_names(app) if n.endswith('A12-sub.sldasm')]), 1)

    @staticmethod
    def zip_names(app):
        return [c[1] for c in app.calls if c[0] == 'SaveAs' and c[1].endswith('.sldasm')]

    def test_a_nested_child_is_composed_with_its_parents_in_assembly_space(self):
        # A13b: mid2 is turned 90 degrees about Z at x = 80; its pair's pin stands at (80, 0, 10) whatever the nesting.
        rows, app, entries, seen = self.read_world(('A13b', 'A12c'))
        pin = [float(v) for v in seen['A13b']['mid2/pair/pin']]
        self.assertEqual([round(v * 1000, 6) for v in pin[9:12]], [80.0, 0.0, 10.0])
        self.assertEqual([round(v, 6) for v in pin[0:9]], [0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0])
        block = [float(v) for v in seen['A12c']['sub/block']]
        self.assertEqual([round(v * 1000, 6) for v in block[9:12]], [60.0, 0.0, 0.0])

    def test_a_missing_part_stops_a_subassembly_recipe_with_a_precise_reason(self):
        ids = tuple(d['id'] for d in self.designs if d['id'] in ('P01a', 'P02a', 'A12a'))
        rows, app, entries = self.build(ids)
        self.assertEqual(rows['A12a']['status'], 'not_scripted')
        self.assertIn('P16a was not built', rows['A12a']['error'])


class MatesAndLimits(Round19Base):
    def mate_calls(self, app):
        return self.calls(app, 'AddMate5')

    def test_a_rigid_joint_is_three_coincident_mates(self):
        rows, app, entries = self.build_asm(('A14a', 'A14c'))
        for design_id in ('A14a', 'A14c'):
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        first = self.mate_calls(app)[:3]
        self.assertEqual([c[1] for c in first], [0, 0, 0])            # swMateCOINCIDENT
        self.assertEqual([c[2] for c in first], [1, 0, 0])            # bottom to top anti-aligned, the side faces flush
        # The twin turned 180 degrees about Z mates its own -X and -Y faces to the block's +X and +Y.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('ComponentGeom("block2", "face", -0.01#', macro)

    def test_a_shifted_rigid_joint_uses_a_distance_mate_for_the_shift(self):
        rows, app, entries = self.build_asm(('A14b',))
        distance = [c for c in self.mate_calls(app) if c[1] == 5]
        self.assertEqual(len(distance), 1)
        self.assertEqual(distance[0][4:7], (.005, .005, .005))        # Dist = Upper = Lower, the plain encoding
        self.assertEqual(rows['A14b']['placements'][:4], 'pass')

    def test_the_slider_limits_are_a_distance_mate_with_upper_and_lower(self):
        rows, app, entries = self.build_asm(('A16b', 'A16c'))
        limits = [c for c in self.mate_calls(app) if c[1] == 5]
        # A16b saved at the +20 limit (limits -20 .. 20); A16c limits 0 .. 40 saved at +40. Metres: value, upper, lower.
        self.assertEqual([c[4:7] for c in limits], [(.02, .02, -.02), (.04, .04, 0.0)])
        for design_id in ('A16b', 'A16c'):
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            self.assertEqual(rows[design_id]['mitigations'], {})

    def test_a_turning_motion_is_a_point_a_plane_and_an_angle_limit_mate(self):
        rows, app, entries = self.build_asm(('A15b',))
        mates = self.mate_calls(app)
        self.assertEqual([c[1] for c in mates], [0, 0, 6])
        angle = mates[2]
        self.assertAlmostEqual(angle[9], 0.5235987755982988)            # the pose, 30 degrees
        self.assertAlmostEqual(angle[10], 1.5707963267948966)           # upper +90
        self.assertAlmostEqual(angle[11], -0.7853981633974483)          # lower -45
        selections = [c[1:] for c in self.calls(app, 'SelectByID2')]
        names = [c[0] for c in selections]
        self.assertIn('Point1@Origin@P01a-1@mock-document', names)
        self.assertIn('Point1@Origin@P02a-1@mock-document', names)
        self.assertIn('Right Plane@P01a-1@mock-document', names)
        self.assertEqual({c[1] for c in selections}, {'EXTSKETCHPOINT', 'PLANE'})

    def test_slide_and_turn_and_the_motion_on_a_plane(self):
        rows, app, entries = self.build_asm(('A17b', 'A18b', 'A18c'))
        for design_id in ('A17b', 'A18b', 'A18c'):
            self.assertEqual(rows[design_id]['placements'][:4], 'pass', rows[design_id])
        limit_mates = [c for c in self.mate_calls(app) if c[1] in (5, 6)]
        # A17b: one distance limit (0 .. 40, at 35); A18b and A18c: two distances and one angle each (limits -20 .. 20, -90 .. 90).
        self.assertEqual(len(limit_mates), 1 + 3 + 3)
        self.assertEqual(limit_mates[0][4:7], (.035, .04, 0.0))
        self.assertEqual([c[4:7] for c in limit_mates[1:3]], [(.015, .02, -.02), (.005, .02, -.02)])

    def test_the_turning_motion_about_a_point_has_a_cone_limit_only_where_the_recipe_asks(self):
        rows, app, entries = self.build_asm(('A19a', 'A19b', 'A19c'))
        mates = self.mate_calls(app)
        self.assertEqual([c[1] for c in mates], [0, 0, 0, 6])           # a: one point mate; b: one; c: the point mate and the cone limit
        cone = mates[3]
        self.assertAlmostEqual(cone[9], 0.7853981633974483)
        self.assertAlmostEqual(cone[10], 0.7853981633974483)            # 45 degrees from Z
        self.assertAlmostEqual(cone[11], 0.0)
        for design_id in ('A19a', 'A19b', 'A19c'):
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')

    def test_a_refused_limit_mate_is_asked_for_once_and_no_plain_mate_takes_its_place(self):
        rows, app, entries = self.build_asm(('A16b', 'A15c', 'A18c'), limit_mate_error=True)
        for design_id in ('A16b', 'A15c', 'A18c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
            counts = rows[design_id]['mitigations']['limit-mate-plain']
            self.assertEqual((counts['primary_failed'], counts['fallback_ok']), (counts['count'], 0))
        # A16b: the limit call (value .02, upper .02, lower -.02) came back as error 0; no plain one (limits 0) follows.
        slider = [c for c in self.mate_calls(app) if c[1] == 5 and c[5] != c[6]]
        self.assertEqual([c[4:7] for c in slider][:1], [(.02, .02, -.02)])
        self.assertFalse([c for c in self.mate_calls(app) if c[1] == 5 and c[5] == c[6] == 0.0 and c[4] == .02])
        texts = [e['Err.Description'] for e in entries if e['recipe'] == 'A16b' and e['step'] == 'option' and 'AddMate5' in e['Err.Description']]
        self.assertTrue(any('plan 0 (limits' in t and 'error 0, no mate' in t for t in texts), texts)
        self.assertFalse(any('plain, limits not stored' in t for t in texts), texts)

    def test_a_mate_that_both_plans_cannot_make_fails_the_recipe_with_the_inputs_in_the_message(self):
        rows, app, entries = self.build_asm(('A16b',), mate_error=5)
        self.assertEqual(rows['A16b']['status'], 'failed')
        self.assertIn('refused every plan of mate block2-slider-1', rows['A16b']['error'])
        self.assertIn('error 5', ' '.join(e['Err.Description'] for e in entries if e['step'] == 'option'))

    def test_a_distance_measured_the_other_way_is_undone_and_made_again_with_flip(self):
        rows, app, entries = self.build_asm(('A16b', 'A14b'), mate_distance_flipped=True)
        for design_id in ('A16b', 'A14b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass', rows[design_id])
            counts = rows[design_id]['mitigations']['mate-flip-retry']
            self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (1, 1, 1))
        flips = [c for c in self.mate_calls(app) if c[1] == 5]
        self.assertEqual([c[3] for c in flips], [False, True, False, True])
        self.assertEqual(len(self.calls(app, 'EditUndo2')), 2)

    def test_origin_and_plane_names_fall_back_to_the_instance_name_alone(self):
        rows, app, entries = self.build_asm(('A15a',), reference_select_rejects_assembly_name=True)
        self.assertEqual(rows['A15a']['status'], 'ok', rows['A15a'])
        counts = rows['A15a']['mitigations']['reference-select-without-assembly-name']
        self.assertEqual(counts['primary_failed'], counts['fallback_ok'])
        self.assertEqual(rows['A15a']['placements'][:4], 'pass')

    def test_a_reference_that_cannot_be_selected_fails_with_what_was_tried(self):
        original = sw.Extension.select_reference
        with patch.object(sw.Extension, 'select_reference', lambda *a: False):
            rows, app, entries = self.build_asm(('A15a',))
        self.assertEqual(rows['A15a']['status'], 'failed')
        self.assertIn('did not select it', rows['A15a']['error'])
        self.assertIn('names tried: ', rows['A15a']['error'])
        self.assertIsNotNone(original)


class SuppressionOfAMate(Round19Base):
    def test_a_named_mate_is_suppressed_through_the_mate_group(self):
        rows, app, entries = self.build_asm(('A25d',))
        self.assertEqual(rows['A25d']['status'], 'ok', rows['A25d'])
        suppress = self.calls(app, 'FeatureSetSuppression2')
        self.assertEqual(suppress, [('FeatureSetSuppression2', 'MateFeature', 0, 1)])   # swSuppressFeature, swThisConfiguration
        self.assertEqual(self.calls(app, 'GetFirstSubFeature')[0][1], 'MateGroup')
        self.assertEqual(rows['A25d']['placements'][:4], 'pass')

    def test_the_other_a25_twins_leave_the_mate_alone(self):
        rows, app, entries = self.build_asm(('A25a', 'A25b', 'A25c'))
        self.assertEqual(self.calls(app, 'FeatureSetSuppression2'), [])
        self.assertEqual(self.calls(app, 'GetFirstSubFeature'), [])
        self.assertEqual([c[2] for c in self.calls(app, 'SetSuppression2')], [0, 0])

    def test_a_mate_that_stays_resolved_fails_the_recipe(self):
        rows, app, entries = self.build_asm(('A25d',), feature_suppression_fails=True)
        self.assertEqual(rows['A25d']['status'], 'failed')
        self.assertIn("suppressing mate 'pin_top' failed", rows['A25d']['error'])


class GeneratedMacro(Round19Base):
    def test_the_macro_lints_and_every_new_call_matches_the_documented_signature(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        checked = validate_vba_dispatch(macro)
        self.assertIn(('IComponent2', 'GetChildren'), checked)
        self.assertIn(('IFeature', 'SetSuppression2'), checked)

    def body(self, design_id):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        index = re.search(r'Case (\d+): DesignId = "%s"' % design_id, macro).group(1)
        text = re.search(r'Private Sub Build%s\(\)(.*?)End Sub' % index, macro, re.S).group(1)
        return re.sub(r'^\s*\d+ ', '', text, flags=re.M)

    def test_subassemblies_turns_and_inserts(self):
        text = self.body('A12c')
        self.assertIn('BeginSubassembly "A12-sub"', text)
        self.assertIn('EndSubassembly "A12-sub"', text)
        self.assertIn('InsertSubassembly("A12-sub", "sub", transform, False)', text)
        self.assertIn('transform = Array(0.0#, 1.0#, 0.0#, -1.0#, 0.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.06#, 0.0#, 0.0#, 1, 0, 0, 0)', text)
        self.assertLess(text.index('EndSubassembly'), text.index('InsertSubassembly'))
        again = self.body('A13b')
        self.assertLess(again.index('EndSubassembly "A13-pair"'), again.index('BeginSubassembly "A13-mid"'))
        self.assertIn('InsertSubassembly("A13-pair", "pair"', again)
        self.assertIn('InsertSubassembly("A13-mid", "mid2"', again)

    def test_limit_mates_have_the_documented_arguments_and_no_plain_fallback(self):
        text = self.body('A16b')
        self.assertIn('Set feature = TryMate("block2-slider-3", 0, "limits -0.02..0.02", 5, 0, False, 0.02#, 0.02#, -0.02#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)', text)
        self.assertNotIn('plain, limits not stored', text)          # a plain mate would drive and lock the slide
        self.assertIn('LimitNotStored "block2-slider-3", "-20..20 mm"', text)
        self.assertIn('RecordMitigation "limit-mate-plain", True, True', text)
        self.assertIn('RecordMitigation "mate-flip-retry", True, True', text)
        self.assertIn('doc.EditUndo2 1', text)
        angle = self.body('A15c')
        self.assertIn('TryMate("block-revolute-3", 0, "limits 0..3.14159", 6, 2, False', angle)
        self.assertIn('PickReference "block", "Right", False', angle)
        self.assertIn('PickReference "ring", "Origin", True', angle)

    def test_the_assembly_origin_is_picked_without_a_component(self):
        text = self.body('A19c')
        self.assertIn('PickReference "", "Origin", True', text)
        self.assertIn('PickReference "pin", "Front", False', text)
        self.assertIn('PickReference "", "Front", True', text)

    def test_no_variable_is_called_local(self):
        # LibreOffice Basic (the CI compile gate) does not accept `local` as a variable name; the first round 19 macro failed on it.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertNotRegex(macro, r'(?im)^\s*(\d+\s+)?dim .*\blocal\b')
        self.assertIn('localName = localNames(file & "|" & CStr(labels(i)))', macro)

    def test_mate_suppression_and_the_read_back_are_in_the_macro(self):
        text = self.body('A25d')
        self.assertIn('RememberMate "pin_top"', text)
        self.assertIn('SuppressMate "pin_top"', text)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('Private Sub PlacementChecks(ByVal index As Long)', macro)
        self.assertIn('placementSkipped = placementSkipped + 1', macro)
        self.assertIn('If IsAssembly(index) Then PlacementChecks index', macro)
        self.assertIn('placements', macro)

    def test_every_part_a_subassembly_needs_is_a_dependency_of_the_recipe_that_builds_it(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertRegex(macro, r'DependencyIds = "P01a,P16a,P02a"')
        self.assertIn('MissingDependency = "assembly insert: component P16a was not built successfully"', macro)


class SpecOnlyRecipes(Round19Base):
    def test_mirror_pattern_link_and_configuration_recipes_are_specified_and_scripted_in_round_19b(self):
        # Round 19 specified them without an emitter (scripted false, "lane 2"); round 19b scripts them (test_solidworks_round19b_asm).
        by_id = {d['id']: d for d in self.designs}
        for design_id in LANE_2 + ['A24a', 'A24b']:
            self.assertTrue(by_id[design_id]['scripted'], design_id)
            self.assertEqual(by_id[design_id]['why_not'], '')
            self.assertIn(design_id, ANSWERS)

    def test_the_spec_keeps_the_joint_in_the_motion_words_and_lowers_it_for_solidworks(self):
        spec = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
        a16 = next(r for r in spec['recipes'] if r['id'] == 'A16')
        joint = next(o['joint'] for o in a16['variants']['a']['ops'] if 'joint' in o)
        self.assertEqual((joint['kind'], joint['fixed'], joint['moving'], joint['axis']), ('slider', 'block', 'block2', 'X'))
        self.assertEqual(joint['limits'], {'travel_mm': [-20, 20]})
        lowered = [o['constraint']['type'] for o in next(d for d in self.designs if d['id'] == 'A16a')['ops'] if 'constraint' in o]
        self.assertEqual(lowered, ['coincident', 'coincident', 'distance'])


if __name__ == '__main__':
    unittest.main()
