"""Round 11: P04d/e, the variable-radius fillet, as probe candidates (SolidWorks 2026 / 34.4.0).

Round 13 replaced the four round 11 candidates (all failed twice in the field, run r1232): see test_solidworks_round13_fillet.py for the
candidates, their order and diagnostics. What stays here: the interop enum values, the old route as the fallback of a run without probing, and
that the crashing ModifyDefinition candidates stay gone.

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

FIELD = dict(variable_fillet_calls_return_nothing=True, fillet_items_need_access=True, fillet_access_selections_disconnects=True)
OLD_NAMES = ['legacy-routes', 'fillet3-no-uniform-flag', 'featurefillet-newer-api', 'featuredata-no-access']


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
    def test_the_old_candidates_are_gone_and_the_crashing_edit_candidates_stay_gone(self):
        row, probes, app = self.probes(**FIELD)
        for name in OLD_NAMES + ['constant-then-modify', 'constant-then-modify-access']:
            self.assertNotIn(name, probes)
            self.assertNotIn(name, self.scope['VARIABLE_FILLET_CANDIDATES'])
        self.assertEqual([c for c in app.calls if c[0] == 'ModifyDefinition'], [])
        self.assertNotIn('"constant-then-modify"', self.artifacts['builders/dist/solidworks/FixtureBuilder.bas'])

    def test_the_old_route_without_probing_still_fails_as_in_the_field(self):
        self.probe_variable_fillet = False
        rows, app, entries = self.build(['P04d'], '34.4.0', **FIELD)
        self.assertEqual(rows['P04d']['status'], 'failed')
        self.assertIn('disconnected from its clients', rows['P04d']['error'])


class Macro(Base):
    def test_the_vba_twin_obeys_the_lint_rules(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        self.assertIn('Private Function VariableFilletCandidate', macro)
        self.assertIsNotNone(re.search(r'Case (\d+): CandidateCount = 4', macro))


if __name__ == '__main__':
    unittest.main()
