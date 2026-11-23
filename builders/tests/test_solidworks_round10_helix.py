"""Round 10: W01 (helix and spiral), the field failures of SolidWorks 2026 on builder 2026.11.22.7.

Field evidence (W01a-e): the plane normal to the helix was built, but the circle centre the recipe put at (10, 0, 0) was 0.01 m off
that plane (sketch z -1.155e-02 / -9.97e-03 / +8.38e-03). The plane's own transform shows its normal is the helix tangent at a point
whose radial direction is +Z, so the helix starts at (0, 0, 10) on the Top plane, not at (10, 0, 0). W01f/g: no plane at all (the
selected point is not on the spiral / tapered curve). W01h: the PitchAndRevolution variable-pitch sequence returned True and made
nothing. The mock reproduces each (helix_starts_at_6_oclock, variable_helix_needs_defined); the old route is the recipe's start point.
"""
import math
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round9 import Round9Base
from builders.tests.test_solidworks_vba_lint import bare_references

# Round 11 reordered and trimmed both lists (see test_solidworks_round11_helix.py); round 13 replaced the plane list (test_solidworks_round13_helix.py); the two
# InsertVariablePitchHelix sequences that made no feature on SolidWorks 2026 follow the two modify-definition candidates.
PLANE_NAMES = ['edge-start-vertex+no-pierce', 'edge-end-vertex+no-pierce', 'edge-start-vertex+no-pierce+featuredata',
               'edge-start-vertex+no-pierce+circular-profile', 'edge-start-vertex+no-pierce+path-segments',
               'edge-start-vertex+no-pierce+path-by-name', 'edge-start-vertex', 'curve-start-vertex', 'edge-end-vertex']  # round 13
VARIABLE_NAMES = ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild']  # round 13 replaced the two round 10-12 sequences (see test_solidworks_round13_fillet.py)
PLANE_IDS = ['W01' + v for v in 'abcdefg']
OLD_START = (0.01, 0.0, 0.0)


class Round10Base(Round9Base):
    def build_one(self, design_id, revision='34.4.0', **flags):
        # Unlike the round-9 tests, all probe candidates of the recipe run here.
        rows, app, entries = self.build([design_id], revision, **flags)
        return rows[design_id], app, entries

    def old_route(self):
        """The 2026.11.22.7 route: the start is the recipe's point (10, 0, 0), whatever the curve says."""
        def no_end(builder, feature):
            raise RuntimeError('2026.11.22.7 route: the curve end is not read')
        start = patch.object(self.scope['Builder'], 'curve_start', lambda builder, feature: (OLD_START, feature.tangent
                             if hasattr(feature, 'tangent') else (0.0, 0.0, 1.0)))
        end = patch.object(self.scope['Builder'], 'curve_end', no_end)

        class Both:
            def __enter__(self_inner):
                start.__enter__(); end.__enter__()

            def __exit__(self_inner, *exc):
                end.__exit__(*exc); start.__exit__(*exc)
        return Both()


class FieldFailuresReproduced(Round10Base):
    def test_the_old_route_puts_the_circle_off_the_plane_for_a_to_e(self):
        for design_id in ['W01a', 'W01b', 'W01c', 'W01d', 'W01e']:
            with self.subTest(design=design_id), self.old_route():
                row, app, entries = self.build_one(design_id, helix_starts_at_6_oclock=True)
                self.assertEqual(row['status'], 'failed')
                self.assertIn('the profile plane does not contain the helix start', row['error'])
                self.assertEqual([c for c in app.calls if c[0] == 'InsertProtrusionSwept3'], [])

    def test_the_old_route_makes_no_plane_for_the_spiral_and_the_taper(self):
        for design_id in ('W01f', 'W01g'):
            with self.subTest(design=design_id), self.old_route():
                row, app, entries = self.build_one(design_id, helix_starts_at_6_oclock=True)
                self.assertEqual(row['status'], 'failed')
                probes = {p['name']: p for p in row['probes']}
                self.assertIn('InsertRefPlane created no RefPlane feature', probes['curve-start-vertex']['error'])

    def test_the_old_variable_pitch_sequence_makes_nothing(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_defined=2)
        probes = {p['name']: p for p in row['probes']}
        # Helixdef 1 (HeightAndRevolution) is not the one the kernel wants in this scenario.
        self.assertFalse(probes['height-revolution-rebuild']['ok'])
        self.assertIn('EndVariablePitchHelix created no helix or spiral feature', probes['height-revolution-rebuild']['error'])


class PlaneAtTheCurveStart(Round10Base):
    def test_every_plane_variant_builds_when_the_helix_starts_at_6_oclock(self):
        for design_id in PLANE_IDS:
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id, helix_starts_at_6_oclock=True)
                self.assertEqual(row['status'], 'ok', row.get('error'))
                self.assertEqual(row['probe_kept'], PLANE_NAMES[0])
                self.assertEqual([(p['name'], p['ok']) for p in row['probes']], [(n, True) for n in PLANE_NAMES])
                text = ' '.join(self.log(entries, 'helix start'))
                self.assertIn('SolidWorks starts the curve elsewhere', text)
                self.assertIn('the recipe expected 10, 0, 0', text)
                self.assertTrue(self.log(entries, 'profile plane'))

    def test_the_circle_centre_and_the_plane_follow_the_curve_start_not_the_recipe(self):
        row, app, entries = self.build_one('W01a', helix_starts_at_6_oclock=True)
        selected = [c for c in app.calls if c[0] == 'SelectByID2' and c[2] == 'VERTEX']
        self.assertEqual(selected[0][3:6], (0.0, 0.0, 0.01))
        text = ' '.join(self.log(entries, 'helix start'))
        self.assertIn('curve start (mm) = 0, 0, 10', text)
        self.assertIn('tangent = -0.996849, 0.0793267, 0', text)
        self.assertEqual(self.log(entries, 'plane')[7], 'curve-start-vertex: start point selected as VERTEX')  # round 13: 8th candidate
        self.assertIn('the plane normal is', self.log(entries, 'profile plane')[0])

    def test_the_recipe_start_is_kept_when_the_curve_starts_there(self):
        row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertNotIn('starts the curve elsewhere', ' '.join(self.log(entries, 'helix start')))

    def test_origin_on_curve_is_no_longer_probed(self):
        # Round 13: it made no plane in rounds 10, 11 and 12 (every recipe); every remaining candidate selects the helix and a vertex.
        row, app, entries = self.build_one('W01a', helix_starts_at_6_oclock=True)
        planes = [c for c in app.calls if c[0] == 'InsertRefPlane']
        self.assertEqual([c[1:] for c in planes], [(2, 0.0, 4, 0.0, 0, 0.0)] * len(PLANE_NAMES))
        self.assertNotIn('origin-on-curve', ' '.join(self.log(entries, 'plane')))

    def test_a_plane_that_is_not_perpendicular_to_the_helix_is_refused(self):
        original = sw.FeatureManager._plane_normal_to

        def tilted(start, tangent):
            n = (tangent[0], tangent[1] + 0.01, tangent[2])
            length = math.sqrt(sum(c*c for c in n))
            return original(start, tuple(c/length for c in n))
        with patch.object(sw.FeatureManager, '_plane_normal_to', staticmethod(tilted)):
            row, app, entries = self.build_one('W01a', helix_starts_at_6_oclock=True)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the profile plane is not perpendicular to the helix', row['error'])
        self.assertEqual([c for c in app.calls if c[0] == 'InsertProtrusionSwept3'], [])

    def test_a_plane_that_misses_the_start_is_refused(self):
        original = sw.FeatureManager._plane_normal_to

        def shifted(start, tangent):
            return original((start[0] + 0.002, start[1], start[2]), tangent)
        with patch.object(sw.FeatureManager, '_plane_normal_to', staticmethod(shifted)):
            row, app, entries = self.build_one('W01a', helix_starts_at_6_oclock=True)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the profile plane does not contain the helix start', row['error'])

    def test_a_curve_without_a_reference_curve_is_an_explicit_failure(self):
        with patch.object(sw.Feature, 'GetSpecificFeature2', lambda self: None):
            row, app, entries = self.build_one('W01a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('GetSpecificFeature2 returned nothing', row['error'])


class VariablePitch(Round10Base):
    def test_all_candidates_are_probed_and_the_first_height_route_is_kept(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_defined=2)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertEqual(row['probe_kept'], VARIABLE_NAMES[0])
        self.assertEqual([(p['name'], p['ok']) for p in row['probes']],
                         [(n, n != 'height-revolution-rebuild') for n in VARIABLE_NAMES])

    def test_the_height_candidate_passes_cumulative_heights_and_helixdef_2(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_defined=2)
        calls = [c for c in app.calls if c[0].startswith('InsertVariablePitchHelix') or c[0].startswith('AddVariablePitchHelix')]
        self.assertEqual(calls[0], ('InsertVariablePitchHelix', False, True, 2, 0.0))
        self.assertEqual(calls[1], ('AddVariablePitchHelixSegment', 0.0, 0.02, 0.005))  # round 13: the first region as a segment at height 0
        self.assertEqual(calls[2][0], 'AddVariablePitchHelixSegment')
        self.assertAlmostEqual(calls[2][1], 0.026)  # (5 + 8) / 2 mm x 4 revolutions
        self.assertEqual(calls[2][2:], (0.02, 0.008))
        self.assertIn('Height=26 mm', self.log(entries, 'helix read-back')[0])  # the first candidate

    def test_the_height_revolution_candidate_uses_helixdef_1_and_cumulative_heights(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_sequence='height-revolution-rebuild')
        calls = [c for c in app.calls if c[0] in ('InsertVariablePitchHelix', 'AddVariablePitchHelixSegment')]
        by_name = [(c[3] if c[0] == 'InsertVariablePitchHelix' else c[1]) for c in calls]
        self.assertEqual([round(v, 9) for v in by_name], [2, 0.0, 0.026, 2, 0.026, 1, 0.026])

    def test_the_note_says_which_helixdef_and_argument_was_used(self):
        row, app, entries = self.build_one('W01h', variable_helix_needs_defined=2)
        notes = {p['name']: p.get('note', '') for p in row['probes']}
        self.assertTrue(notes[VARIABLE_NAMES[0]].startswith('segments-only-height-pitch: Helixdef 2; I=T S0=T S1=T; '), notes)
        self.assertIn('Helixdef 1', notes[VARIABLE_NAMES[2]])  # it failed, and a failed probe now keeps its note


class MacroTwin(Round10Base):
    def macro(self):
        return self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_candidates_are_listed_in_the_macro(self):
        macro = self.macro()
        for name in PLANE_NAMES + VARIABLE_NAMES:
            self.assertIn('"%s"' % name, macro)

    def test_the_vba_passes_the_lint_and_makes_the_documented_calls(self):
        macro = re.sub(r'(?m)^\d+ ', '', self.macro())
        self.assertEqual(bare_references(self.macro()), [])
        validate_vba_dispatch(self.macro())
        for text in ('Set reference = curveFeature.GetSpecificFeature2()', 'Set firstEdge = reference.GetFirstSegment()',
                     'Set curveObject = firstEdge.GetCurve()', 'curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag',
                     'values = curveObject.Evaluate2(startParameter, 1)',
                     'first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve',
                     'doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)',
                     'doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)',
                     'AddVariablePitchHelixSegment(height, diameter, pitch)',
                     'p = ProfileStartLocal(', 'VerifyProfilePlane', 'The profile plane is not perpendicular to the helix',
                     'EXTSKETCHPOINT'):
            self.assertIn(text, macro)
        for name in ('PlaneNormalToCurve', 'SelectSketchPoint', 'SelectStartPoint', 'ProfileStartLocal', 'BuildVariableHelix'):
            self.assertIn('%s = ' % name if name in ('SelectSketchPoint', 'SelectStartPoint') else 'Set %s = ' % name if name in ('PlaneNormalToCurve', 'BuildVariableHelix') else '%s = ' % name, macro)

    def test_the_python_twin_and_the_macro_log_the_same_steps(self):
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for step in ('helix start', 'plane', 'profile plane'):
            self.assertIn('"%s"' % step, self.macro())
            self.assertIn("'%s'" % step, python)
        for text in ('does not contain the helix start', 'is not perpendicular to the helix', 'starts the curve elsewhere',
                     'could not be selected by name', 'the helix has no tangent at its start parameter'):
            self.assertIn(text.lower(), self.macro().lower())
            self.assertIn(text.lower(), python.lower())

    def test_the_new_constant_is_the_interop_value(self):
        self.assertIn('swRefPlaneReferenceConstraint_OptionOriginOnCurve = 512\n', self.artifacts['builders/dist/solidworks/build_solidworks.py'])
        self.assertEqual(sw.ENUMS['swRefPlaneReferenceConstraints_e']['swRefPlaneReferenceConstraint_OptionOriginOnCurve'], 512)


if __name__ == '__main__':
    unittest.main()
