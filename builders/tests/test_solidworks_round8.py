"""Round 8: the 20 failures of the 2026.11.22.5 field run (SolidWorks 2026, revision 34.4.0, a volunteer).

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. Each change has a mitigation name, a mock
defect that replays what the field showed (builders/mock/solidworks_com.py, "Round 8"), and a test that the defect
is survived (or, where nothing can be done, that the recipe fails with the precise reason). The mock is not a kernel;
what is verified here is call order, arguments, enum values and the failure texts, not what SolidWorks does.
"""
import math
from pathlib import Path
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

AUDIT = Path(__file__).resolve().parents[1] / 'solidworks-api-audit.md'
STATES = ('P01a', 'P02a', 'A01a', 'A08a', 'A08b')
CORNERS = ('S03a', 'S03b', 'S03c', 'S03d', 'S03e', 'S03f', 'S05a')
HEMS = ('S04a', 'S04b', 'S04f', 'S04g')
ROUNDS = ('S07a', 'S07b', 'S07c')


class InteropValueTests(unittest.TestCase):
    def test_enum_values_are_the_ones_dumped_from_the_interops(self):
        # Dump.dll on swconst 25.5.0 (SolidWorks 2017) and 32.1.0 (2024): identical in both.
        dumped = {
            'swHemPositionTypes_e': {'swHemPositionTypeInside': 0, 'swHemPositionTypeOutside': 1},
            'swBreakCornerTypes_e': {'swBreakCornerTypeFillet': 0, 'swBreakCornerTypeChamfer': 1},
            'swHemTypes_e': {'swHemTypeOpen': 0, 'swHemTypeClosed': 1, 'swHemTypeTearDrop': 2, 'swHemTypeRolled': 3, 'swHemTypeDouble': 4},
            'swCornerReliefError_e': {'swCornerReliefError_None': 0, 'swCornerReliefError_InvalidFaces': 1, 'swCornerReliefError_InvalidBody': 2,
                                      'swCornerReliefError_InvalidCornerType': 3, 'swCornerReliefError_InvalidReliefType': 4,
                                      'swCornerReliefError_IndexNotAvailable': 5, 'swCornerReliefError_GenericFailure': 6},
            'swAddMateError_e': {'swAddMateError_ErrorUknown': 0, 'swAddMateError_NoError': 1},
        }
        for enum, members in dumped.items():
            for name, value in members.items():
                with self.subTest(enum=enum, member=name):
                    self.assertEqual(sw.ENUMS[enum][name], value)

    def test_the_two_wrong_values_that_the_field_run_exposed_are_gone_from_the_macro(self):
        import builders.gen.emit_solidworks as emitter
        self.assertEqual(emitter.SW_CONSTANTS['swHemPositionTypeInside'], 0)
        self.assertEqual(emitter.SW_CONSTANTS['swBreakCornerTypeFillet'], 0)
        self.assertEqual(emitter.SW_CONSTANTS['swCornerReliefError_InvalidBody'], 2)
        self.assertEqual(emitter.SW_CONSTANTS['swMateDISTANCE'], 5)
        self.assertEqual(emitter.SW_CONSTANTS['swAddMateError_ErrorUknown'], 0)

    def test_the_new_members_have_signatures_with_the_interop_argument_counts(self):
        self.assertEqual(METHODS['ICornerReliefFeatureData']['GetBodyScope'], '')
        self.assertEqual(METHODS['ICornerReliefFeatureData']['SetBodyScope'], 'O')


class DrawingViewTests(Round4Base):
    FIELD = (0.0, 0.0, 1.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.175, 0.165, -0.02, 1.0, 0.0, 0.0, 0.0)

    def test_the_field_rotation_is_a_signed_permutation_whose_axis_is_the_z_column(self):
        # Field (D05a, 34.4.0): rows (-3.5e-15, 0, 1), (-1, -3.6e-15, -3.5e-15), (3.6e-15, -1, 1.2e-29). Column 2 is
        # (1, ~0, ~0): the view looks along X; row 2 is (~0, -1, ~0), which the old test compared against it.
        field = (-3.49148133884313e-15, 0, 1, -1, -3.5527136788005e-15, -3.49148133884313e-15, 3.5527136788005e-15, -1, 1.24042335117847e-29,
                 0.175, 0.165, -1.99999999999999e-02, 1, 0, 0, 0)
        self.assertEqual(self.scope['drawing_axis'](field), 0)
        self.assertEqual(self.scope['drawing_axis'](self.FIELD), 0)

    def test_every_signed_axis_permutation_is_accepted_and_names_the_column_axis(self):
        import itertools
        for perm in itertools.permutations(range(3)):
            for signs in itertools.product((1.0, -1.0), repeat=3):
                rows = [[0.0] * 3 for _ in range(3)]
                for i in range(3):
                    rows[i][perm[i]] = signs[i]
                matrix = tuple(v for row in rows for v in row) + (0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0)
                with self.subTest(perm=perm, signs=signs):
                    self.assertEqual(self.scope['drawing_axis'](matrix), perm.index(2))

    def test_an_oblique_or_tilted_view_still_fails(self):
        c, s = math.cos(.5), math.sin(.5)
        for rotation in ((1, 0, 0, 0, c, -s, 0, s, c), (c, s, 0, -s, c, 0, 0, 0, 1),
                         (1, 0, 0, 0, 1, 1e-6, 0, -1e-6, 1)):
            with self.subTest(rotation=rotation), self.assertRaisesRegex(RuntimeError, 'not an axis-aligned view'):
                self.scope['drawing_axis'](tuple(rotation) + (0, 0, 0, 1.0, 0, 0, 0))
        # Within 1e-9 of a permutation is accepted, 1e-8 off is not.
        near = (1e-10, 0, 1, -1, 0, 0, 0, -1, 0, 0, 0, 0, 1.0, 0, 0, 0)
        self.assertEqual(self.scope['drawing_axis'](near), 0)
        off = (1e-8, 0, 1, -1, 0, 0, 0, -1, 0, 0, 0, 0, 1.0, 0, 0, 0)
        with self.assertRaisesRegex(RuntimeError, 'not an axis-aligned view'):
            self.scope['drawing_axis'](off)

    def test_the_drawing_builds_when_the_projected_view_has_the_field_rotation(self):
        for flags in (dict(view_permuted_projection=True), dict(view_permuted_projection=True, view_space_entities=True),
                      dict(view_permuted_projection=True, first_angle=True)):
            with self.subTest(flags=flags):
                rows, app, entries = self.build(('D04a', 'D05a'), '34.4.0', **flags)
                self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
                views = app.currentdoc.views
                self.assertEqual([round(d.value_m * 1000, 6) for v in views for d in v.dimensions], [40.0, 30.0, 5.0, 25.0])
                log = ' '.join(e['Err.Description'] for e in entries if e['recipe'] == 'D05a')
                self.assertIn('beside Drawing View3 looks along X', log)

    def test_the_mock_replays_the_field_matrix(self):
        rows, app, entries = self.build(('D04a', 'D05a'), '34.4.0', view_permuted_projection=True)
        beside = app.currentdoc.views[3]
        self.assertEqual(tuple(beside.ModelToViewTransform.ArrayData)[:9], (0.0, 0.0, 1.0, -1.0, 0.0, 0.0, 0.0, -1.0, 0.0))

    def test_the_macro_checks_the_same_permutation_rule(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('signed axis permutation', 'If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view',
                     'Abs(Abs(value) - 1#) <= 0.000000001', 'Abs(value) <= 0.000000001'):
            self.assertIn(text, macro)
        self.assertNotIn('columnAxis <> rowAxis', macro)


class CornerReliefTests(Round4Base):
    def test_invalid_body_is_survived_by_scoping_the_one_solid_body(self):
        rows, app, entries = self.build(CORNERS, '34.4.0', corner_relief_needs_body_scope=True)
        for design_id in CORNERS[:-1] + ('S05a',):
            row = rows[design_id]
            self.assertEqual(row['status'], 'ok', row)
        for design_id in CORNERS[:-1]:
            self.assertEqual(rows[design_id]['mitigations']['corner-relief-body-scope'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        names = [c[0] for c in app.calls]
        first = names.index('CollectAllCorners')
        order = [n for n in names[first:first + 10] if n in ('CollectAllCorners', 'GetBodyScope', 'SetBodyScope', 'GetBodies2')]
        self.assertEqual(order[:4], ['CollectAllCorners', 'GetBodies2', 'GetBodyScope', 'SetBodyScope'])
        self.assertEqual(order[4], 'CollectAllCorners')
        self.assertEqual(names.count('SetBodyScope'), 4 * len(CORNERS))

    def test_without_the_defect_nothing_is_retried(self):
        rows, app, entries = self.build(('S03a',), '34.4.0')
        self.assertEqual(rows['S03a']['status'], 'ok')
        self.assertNotIn('corner-relief-body-scope', rows['S03a']['mitigations'])
        self.assertNotIn('SetBodyScope', [c[0] for c in app.calls])

    def test_a_scope_that_changes_nothing_fails_with_every_step_named(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', corner_relief_needs_body_scope=True, corner_relief_scope_ignored=True)
        row = rows['S03a']
        self.assertEqual(row['status'], 'failed')
        for text in ('CollectAllCorners returned swCornerReliefError_e 2', 'solid bodies in the part: 1', 'GetBodyScope before=Nothing',
                     'SetBodyScope(the solid body) returned 0', 'CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more'):
            self.assertIn(text, row['error'])
        self.assertEqual(row['mitigations']['corner-relief-body-scope'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual([c[0] for c in app.calls].count('InitializeCornerRelief'), 8)

    def test_two_bodies_leave_no_body_to_choose(self):
        original = sw.Document.GetBodies2

        def two_after_the_collect(doc, kind, visible):
            bodies = original(doc, kind, visible)
            return tuple(bodies) * 2 if doc.app.calls[-2][0] == 'CollectAllCorners' else bodies
        with patch.object(sw.Document, 'GetBodies2', two_after_the_collect):
            rows, app, entries = self.build(('S03a',), '34.4.0', corner_relief_needs_body_scope=True)
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('the part has 2 solid bodies, so there is no one body to pass to SetBodyScope', rows['S03a']['error'])

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('If reliefError = swCornerReliefError_InvalidBody Then', 'RecordMitigation "corner-relief-body-scope", True, True',
                     'cornerData.SetBodyScope(bodyList(LBound(bodyList)))', 'Set scopeBefore = cornerData.GetBodyScope()',
                     'Initialize(TwoBend) once more', 'fallbackSuccesses("corner-relief-body-scope")'):
            self.assertIn(text, macro)


class HemTests(Round4Base):
    def test_the_hem_position_is_inside_zero(self):
        rows, app, entries = self.build(HEMS, '34.4.0', hem_outside_defect=True)
        for design_id in HEMS:
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        hems = self.calls(app, 'InsertSheetMetalHem2')
        self.assertEqual({c[2] for c in hems}, {0})

    def test_outside_position_replays_the_field_failures_and_names_the_numbers(self):
        # Round 9: the Y+ side test is information, not a verdict (probe mode); the Outside hem of the field run is caught by the expect
        # check, which every candidate fails: the volume was exactly 500 mm3 above the expected one.
        with patch.dict(self.scope, {'swHemPositionTypeInside': 1}):
            rows, app, entries = self.build(HEMS, '34.4.0', hem_outside_defect=True)
        for design_id, expected in (('S04a', '16970.80'), ('S04b', '17027.88'), ('S04f', '16970.80')):
            row = rows[design_id]
            self.assertEqual(row['status'], 'failed', row)
            self.assertEqual([p['ok'] for p in row['probes']], [False] * 4)
            # Round 10: a candidate on the wrong side fails on the side first; the two on the right side fail the expect check.
            volume_errors = [p['error'] for p in row['probes'] if 'expected ' + expected in p['error']]
            self.assertEqual(len(volume_errors), 2, row['probes'])
            for error in volume_errors:
                self.assertIn('mm3', error)
        self.assertIn('volume 17470.8000 mm3, expected 16970.80', ' '.join(p['error'] for p in rows['S04f']['probes']))
        # S04g has no volume in its expect.json: nothing in the checks can tell, so the candidates pass and the log carries the numbers.
        self.assertEqual(rows['S04g']['status'], 'ok')
        self.assertIn('Position=Inside(1)', ' '.join(e['Err.Description'] for e in entries if e['recipe'] == 'S04g'))

    def test_the_macro_carries_the_value_and_the_measured_numbers(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('Private Const swHemPositionTypeInside As Long = 0', macro)
        self.assertIn('Position=Inside(" & CStr(swHemPositionTypeInside) & ")', macro)
        self.assertIn('hem side: ', macro)


class CornerRoundTests(Round4Base):
    def test_fillet_is_zero_and_the_volumes_are_the_recipes(self):
        rows, app, entries = self.build(ROUNDS, '34.4.0')
        for design_id in ROUNDS:
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        self.assertEqual([c[1] for c in self.calls(app, 'InsertSheetMetalBreakCorner')], [0, 0, 0])

    def test_a_chamfer_replays_the_field_volumes(self):
        # Field: 11991, 11975 and 11964 mm3 (triangles of r*r/2 per corner) against 11996.14, 11989.27 and 11984.55.
        with patch.dict(self.scope, {'swBreakCornerTypeFillet': 1}):
            rows, app, entries = self.build(ROUNDS, '34.4.0')
        for design_id, volume in zip(ROUNDS, (11991, 11975, 11964)):
            row = rows[design_id]
            self.assertEqual(row['status'], 'failed', row)
            match = re.search(r'volume ([\d.]+) mm3', row['error'])
            self.assertAlmostEqual(float(match.group(1)), volume, delta=0.01, msg=row['error'])

    def test_the_arithmetic_behind_the_expected_volumes(self):
        # 12000 mm3 base, t = 2: a fillet removes t*r*r*(1 - pi/4) per corner.
        for r, corners, expected in ((3, 1, 11996.14), (5, 1, 11989.27), (3, 4, 11984.55)):
            self.assertAlmostEqual(12000 - corners * 2 * r * r * (1 - math.pi / 4), expected, delta=0.01)
        for r, corners, field in ((3, 1, 11991), (5, 1, 11975), (3, 4, 11964)):
            self.assertAlmostEqual(12000 - corners * 2 * r * r / 2, field, delta=0.01)


class ConfigurationActivationTests(Round4Base):
    def test_the_active_configuration_is_not_asked_for_again(self):
        rows, app, entries = self.build(STATES, '34.4.0', show_configuration_false_when_active=True)
        for design_id in ('A08a', 'A08b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        self.assertEqual(rows['A08a']['mitigations'], {'showconfiguration-already-active': {'count': 1}})
        self.assertEqual(rows['A08b']['mitigations'], {'showconfiguration-already-active': {'count': 2}})
        for design_id in ('A08a', 'A08b'):
            reads = [e['Err.Description'] for e in entries if e['recipe'] == design_id and e['step'] == 'saved-file check']
            self.assertTrue(reads and reads[0].startswith('saved file read back: configurations=Default/second'), reads)

    def test_the_mock_replays_the_field_false(self):
        app = sw.Application('34.4.0')
        app.show_configuration_false_when_active = True
        doc = sw.Document(app)
        doc.state.configs = ['Default', 'second']
        doc.state.active = 'second'
        self.assertFalse(doc.ShowConfiguration2('second'))
        self.assertTrue(doc.ShowConfiguration2('Default'))

    def test_a_false_for_a_switch_that_did_not_happen_fails_with_both_facts(self):
        activate = self.scope['activate_configuration']

        class Config:
            def __init__(self, name):
                self.Name = name

        class Manager:
            ActiveConfiguration = Config('Default')

        class Model:
            ConfigurationManager = Manager()

            def ShowConfiguration2(self, name):
                return False
        with self.assertRaisesRegex(RuntimeError, "cannot activate saved configuration 'second': ShowConfiguration2 returned False and the active configuration is 'Default'"):
            activate(Model(), 'second', 'saved configuration')

    def test_a_false_for_a_switch_that_did_happen_is_accepted_and_counted(self):
        activate = self.scope['activate_configuration']

        class Config:
            def __init__(self, name):
                self.Name = name

        class Manager:
            ActiveConfiguration = Config('Default')

        class Model:
            ConfigurationManager = Manager()

            def ShowConfiguration2(self, name):
                Manager.ActiveConfiguration = Config(name)
                return False
        self.scope['mitigations'].clear()
        activate(Model(), 'second', 'saved configuration')
        self.assertEqual(self.scope['mitigations']['showconfiguration-false-but-active'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('Private Sub ActivateConfiguration(', 'RecordMitigation "showconfiguration-already-active", False, True',
                     'ActivateConfiguration doc, wanted,', 'ActivateConfiguration model, CStr(item), "saved configuration"',
                     'ActivateConfiguration model, active, "saved configuration (reactivating)"'):
            self.assertIn(text, macro)
        self.assertNotIn('Not model.ShowConfiguration2(', macro)
        self.assertNotIn('Not doc.ShowConfiguration2(', macro)


class DistanceMateTests(Round4Base):
    IDS = ('P03a', 'P16a', 'A05a', 'A05b')

    def test_limits_zero_is_the_one_retry(self):
        rows, app, entries = self.build(self.IDS, '34.4.0', distance_mate_limits_error=True)
        self.assertEqual(rows['A05a']['status'], 'ok')
        row = rows['A05b']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['mitigations']['distance-mate-no-limits'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        distance = [c for c in self.calls(app, 'AddMate5') if c[1] == 5]
        # Round 9: the first candidate (edge distance, Align 1) makes the two calls; the other four candidates repeat them.
        self.assertEqual([(c[2], c[3], c[4], c[5], c[6]) for c in distance[:2]],
                         [(1, False, 0.002, 0.002, 0.002), (1, False, 0.002, 0.0, 0.0)])
        self.assertEqual(len(distance), 10)

    def test_a_plain_run_makes_one_call(self):
        rows, app, entries = self.build(self.IDS, '34.4.0')
        self.assertEqual(rows['A05b']['status'], 'ok')
        # One call per candidate (round 9 probe mode); the kept candidate's counters are the row's.
        self.assertEqual(len([c for c in self.calls(app, 'AddMate5') if c[1] == 5]), 5)
        self.assertNotIn('distance-mate-no-limits', rows['A05b']['mitigations'])

    def test_when_both_calls_fail_the_detailed_error_keeps_both(self):
        rows, app, entries = self.build(self.IDS, '34.4.0', distance_mate_limits_error='always')
        row = rows['A05b']
        self.assertEqual(row['status'], 'failed')
        for text in ('AddMate5 error 0', 'DistUpper = DistLower = 0 was tried after error 0', '0.002', 'WidthType', '(selected='):
            self.assertIn(text, row['error'])
        self.assertEqual(row['mitigations']['distance-mate-no-limits'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_the_other_mates_are_never_retried(self):
        rows, app, entries = self.build(self.IDS, '34.4.0', mate_error=0)
        self.assertEqual(rows['A05a']['status'], 'failed')
        self.assertNotIn('distance-mate-no-limits', rows['A05a']['mitigations'])
        self.assertEqual(len([c for c in self.calls(app, 'AddMate5') if c[1] == 5]), 0)

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then', 'RecordMitigation "distance-mate-no-limits", True, True',
                     'upper = 0#', 'lower = 0#', 'fallbackSuccesses("distance-mate-no-limits")'):
            self.assertIn(text, macro)


class VariableFilletTests(Round4Base):
    @staticmethod
    def nothing(*args):
        return None

    def test_the_disconnect_fails_cleanly_with_the_exact_reason(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing):
            rows, app, entries = self.build(('P04d',), '34.4.0', fillet_items_need_access=True, fillet_access_selections_disconnects=True)
        row = rows['P04d']
        self.assertEqual(row['status'], 'failed')
        for text in ('variable fillet cannot be built on this SolidWorks revision', 'AccessSelections failed with "Automation error The object invoked '
                     'has disconnected from its clients."', 'FilletItemsCount was -1 right after Edges', 'FeatureFillet3 returned no feature in both shapes'):
            self.assertIn(text, row['error'])
        self.assertEqual(row['mitigations']['fillet-variable-access-selections'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_the_second_variable_fillet_does_not_run_the_routes_again(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing):
            rows, app, entries = self.build(('P04d', 'P04e'), '34.4.0', fillet_items_need_access=True, fillet_access_selections_disconnects=True)
        self.assertEqual(rows['P04e']['status'], 'failed')
        self.assertIn('are not repeated', rows['P04e']['error'])
        self.assertIn('AccessSelections failed with "Automation error The object invoked has disconnected', rows['P04e']['error'])
        self.assertNotIn('fillet3-variable-doc-example', rows['P04e']['mitigations'])
        self.assertNotIn('fillet-variable-featuredata', rows['P04e']['mitigations'])
        self.assertEqual([c[0] for c in app.calls].count('AccessSelections'), 1)
        self.assertEqual(len(self.calls(app, 'CreateDefinition')), 1)

    def test_it_is_a_failure_not_a_skip(self):
        by_id = {d['id']: d for d in self.designs}
        self.assertTrue(by_id['P04d']['scripted'] and by_id['P04e']['scripted'])

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('Private variableFilletDead As String', 'variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with',
                     'If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision'):
            self.assertIn(text, macro)


class MacroLintTests(Round4Base):
    def test_the_final_macro_has_no_bare_reference_to_a_function_that_needs_arguments(self):
        self.assertEqual(bare_references(self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']), [])


class AuditTests(unittest.TestCase):
    def test_the_audit_has_a_round_8_section_with_the_field_result_and_every_change(self):
        audit = AUDIT.read_text(encoding='utf-8')
        self.assertIn('## Round 8', audit)
        section = audit.split('## Round 8', 1)[1]
        for text in ('75 ok', 'corner-relief-body-scope', 'SetBodyScope', 'GetBodyScope', 'swHemPositionTypeInside', 'swBreakCornerTypeFillet',
                     'showconfiguration-already-active', 'showconfiguration-false-but-active', 'distance-mate-no-limits', 'AccessSelections',
                     'signed axis permutation', 'swCornerReliefError_InvalidBody', '25.5.0', '32.1.0', 'unverified'):
            self.assertIn(text, section)


if __name__ == '__main__':
    unittest.main()
