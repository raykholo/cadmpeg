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

NAMES = ['legacy-routes', 'fillet3-no-uniform-flag', 'featurefillet-newer-api', 'featuredata-no-access']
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
        self.assertFalse(probes['featuredata-no-access']['ok'])
        self.assertIn('reports -1 fillet items', probes['featuredata-no-access']['error'])

    def test_the_crashing_edit_candidates_are_gone(self):
        # Field run r119 (builder .9): constant-then-modify died at ModifyDefinition and then crashed SolidWorks.
        row, probes, app = self.probes(**FIELD)
        for name in ('constant-then-modify', 'constant-then-modify-access'):
            self.assertNotIn(name, probes)
            self.assertNotIn(name, self.scope['VARIABLE_FILLET_CANDIDATES'])
            self.assertNotIn('"%s"' % name, self.artifacts['builders/dist/solidworks/FixtureBuilder.bas'])
        self.assertEqual(self.scope['VARIABLE_FILLET_CANDIDATES'], NAMES)
        self.assertNotIn('ModifyDefinition', [c[0] for c in app.calls if c[1:2] == ('FeatureFillet3',)])

    def test_p04e_is_probed_too_and_the_old_skip_does_not_stop_the_new_candidates(self):
        rows, app, entries = self.build(['P04d', 'P04e'], '34.4.0', **FIELD)
        self.assertIn('not repeated', {p['name']: p for p in rows['P04e']['probes']}['legacy-routes']['error'])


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
                     'filletData.IsMultipleRadius = True', 'Private Sub AssignFilletRadii'):
            self.assertIn(text, macro)
        count = re.search(r'Case (\d+): CandidateCount = 4', macro)
        self.assertIsNotNone(count)


if __name__ == '__main__':
    unittest.main()
