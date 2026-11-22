"""Round 11: P04d/e, the variable-radius fillet, as probe candidates (SolidWorks 2026 / 34.4.0).

Field evidence (several rounds): FeatureFillet3 returned no feature in both shapes and ISimpleFilletFeatureData2.AccessSelections failed with
"Automation error: the object invoked has disconnected from its client". The candidates (VARIABLE_FILLET_CANDIDATES) avoid that call or
use the feature's own data. The mock reproduces the old failure (fillet_access_selections_disconnects, variable_fillet_calls_return_nothing)
and lets each candidate pass or fail on its own; what SolidWorks does with them is not known until a field run.
"""
import re
import unittest

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

NAMES = ['legacy-routes', 'fillet3-no-uniform-flag', 'featurefillet-newer-api', 'constant-then-modify', 'constant-then-modify-access',
         'featuredata-no-access']
FIELD = dict(variable_fillet_calls_return_nothing=True, fillet_items_need_access=True, fillet_access_selections_disconnects=True)


class Base(Round4Base):
    probe_variable_fillet = True

    def probes(self, design_id='P04d', revision='34.4.0', **flags):
        rows, app, entries = self.build([design_id], revision, **flags)
        return rows[design_id], {p['name']: p for p in rows[design_id]['probes']}, app


class InteropValues(unittest.TestCase):
    def test_enum_values_are_the_dumped_ones(self):
        # Dump.dll on swconst 32.1.0.
        for name, value in dict(swFeatureFilletType_Simple=0, swFeatureFilletType_VariableRadius=1, swFeatureFilletType_Face=2,
                                swFeatureFilletType_FullRound=3).items():
            self.assertEqual(sw.ENUMS['swFeatureFilletType_e'].get(name, value), value)
        options = sw.ENUMS['swFeatureFilletOptions_e']
        self.assertEqual((options['swFeatureFilletPropagate'], options['swFeatureFilletUniformRadius'], options['swFeatureFilletVarRadiusType'],
                          options['swFeatureFilletAttachEdges'], options['swFeatureFilletKeepFeatures']), (1, 2, 4, 64, 128))
        self.assertEqual(1 | 64 | 128, 193)


class FieldFailure(Base):
    def test_the_old_routes_fail_as_in_the_field_and_the_others_are_tried_in_fresh_documents(self):
        row, probes, app = self.probes(**FIELD)
        self.assertEqual(list(probes), NAMES)
        self.assertFalse(probes['legacy-routes']['ok'])
        self.assertIn('disconnected from its clients', probes['legacy-routes']['error'])
        self.assertFalse(probes['fillet3-no-uniform-flag']['ok'])
        self.assertFalse(probes['featurefillet-newer-api']['ok'])
        self.assertIn('returned no feature', probes['featurefillet-newer-api']['error'])
        self.assertFalse(probes['constant-then-modify-access']['ok'])
        self.assertIn('AccessSelections on the constant fillet failed', probes['constant-then-modify-access']['error'])
        self.assertFalse(probes['featuredata-no-access']['ok'])
        self.assertIn('reports -1 fillet items', probes['featuredata-no-access']['error'])

    def test_the_edit_of_a_constant_fillet_survives_the_field_failure_and_is_kept(self):
        row, probes, app = self.probes(**FIELD)
        self.assertTrue(probes['constant-then-modify']['ok'], probes['constant-then-modify'])
        self.assertIn('Type after modify=1', probes['constant-then-modify']['note'])
        self.assertEqual(row['status'], 'ok')
        self.assertEqual(row['probe_kept'], 'constant-then-modify')
        self.assertIn(('ModifyDefinition', 'FeatureFillet3', 'SimpleFilletFeatureData2'), [c[:3] for c in app.calls])

    def test_p04e_is_probed_too_and_the_old_skip_does_not_stop_the_new_candidates(self):
        rows, app, entries = self.build(['P04d', 'P04e'], '34.4.0', **FIELD)
        self.assertEqual(rows['P04e']['status'], 'ok')
        self.assertIn('not repeated', {p['name']: p for p in rows['P04e']['probes']}['legacy-routes']['error'])
        self.assertTrue({p['name']: p for p in rows['P04e']['probes']}['constant-then-modify']['ok'])


class EachCandidate(Base):
    def test_fillet3_without_the_uniform_flag_passes_when_that_is_what_the_kernel_wants(self):
        row, probes, app = self.probes(variable_fillet_call_needs_no_uniform=True, variable_fillet_rejects_empty=False)
        self.assertTrue(probes['fillet3-no-uniform-flag']['ok'])
        call = next(c for c in app.calls if c[0] == 'FeatureFillet3' and c[1] == 193)
        self.assertEqual(call[1:5], (193, 0.001, 0.0, 0.0))
        self.assertEqual(call[5], 1)

    def test_the_newer_featurefillet_call_has_seven_arguments_and_the_variable_type(self):
        row, probes, app = self.probes(variable_fillet_calls_return_nothing=False)
        self.assertTrue(probes['featurefillet-newer-api']['ok'])
        call = next(c for c in app.calls if c[0] == 'FeatureFillet')
        self.assertEqual((call[1], call[3]), (193, 1))
        self.assertEqual(len(call), 8)

    def test_constant_then_modify_with_access_sets_both_end_radii_and_releases(self):
        row, probes, app = self.probes(fillet_items_need_access=True)
        self.assertTrue(probes['constant-then-modify-access']['ok'], probes['constant-then-modify-access'])
        self.assertEqual(sorted(c[2] for c in app.calls if c[0] == 'SetRadius')[:2], [0.001, 0.003])
        self.assertIn(('ReleaseSelectionAccess', 'Fillet'), [c[:2] for c in app.calls])
        self.assertIn('radii set start,end=(0.001, 0.003)', probes['constant-then-modify-access']['note'])

    def test_p04e_swaps_the_radii(self):
        row, probes, app = self.probes('P04e', fillet_items_need_access=True)
        self.assertIn('radii set start,end=(0.003, 0.001)', probes['constant-then-modify-access']['note'])

    def test_a_refused_modify_fails_the_edit_candidates_only(self):
        row, probes, app = self.probes(fillet_edit_to_variable_fails=True)
        for name in ('constant-then-modify', 'constant-then-modify-access'):
            self.assertFalse(probes[name]['ok'])
            self.assertIn('ModifyDefinition returned False', probes[name]['error'])
        self.assertTrue(probes['featuredata-no-access']['ok'])

    def test_feature_data_without_access_passes_when_the_count_is_readable(self):
        row, probes, app = self.probes()
        self.assertTrue(probes['featuredata-no-access']['ok'])
        self.assertIn('no AccessSelections', probes['featuredata-no-access']['note'])


class Macro(Base):
    def test_the_vba_twin_has_the_same_candidates_and_obeys_the_lint_rules(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        for name in NAMES:
            self.assertIn('"%s"' % name, macro)
        for text in ('Private Function VariableFilletCandidate', 'doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)',
                     'feature.ModifyDefinition(filletData, doc, Nothing)', 'filletData.IsMultipleRadius = True', 'Private Sub AssignFilletRadii'):
            self.assertIn(text, macro)
        count = re.search(r'Case (\d+): CandidateCount = 6', macro)
        self.assertIsNotNone(count)


if __name__ == '__main__':
    unittest.main()
