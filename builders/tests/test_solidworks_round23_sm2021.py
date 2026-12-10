"""Round 23: SolidWorks 2021 (revision 29.5.1) sheet metal, builder 2026.11.25.1, S01a and S02a (the other 24 recipes fail at the same point).

The field (the log lines of S01a and S02a):
  1. InsertSheetMetalBaseFlange2 returned no feature in both forms (the corrected call and the doc-example shape).
  2. IBaseFlangeFeatureData.Initialize raised 438, and SetCustomBendAllowance / GetCustomBendAllowance on the data raised 438 too. The Help lists Initialize
     and GetCustomBendAllowance of IBaseFlangeFeatureData from SOLIDWORKS 2022 FCS (revision 30) and has no SetCustomBendAllowance on it at all.
  3. The base flange built without Initialize read Type=2 KFactor=0.5, and ISheetMetalFeatureData, its allowance object and the base flange's own definition
     all returned True from ModifyDefinition and read back 0.5.

What the mock now models (flags on the app, all under sw2021_sheet_metal):
  sw2021_insert_form = 'verified'  the insert answers Nothing unless it is called in the form the Help example and the calls verified in the wild use
                                   ('v1': only the older 16-argument InsertSheetMetalBaseFlange builds)
  sw2021_gauge_table               a gauge table is in force on the Sheet-Metal feature: K-factor changes are accepted and dropped, unless the same
                                   ModifyDefinition has SetUseGaugeTable(False)
  kfactor_takes                    'baseflange_members' / 'baseflange_members_modify': the pre-2022 members OverrideKFactor / KFactor of the base flange data
The new rungs, in order: baseflange-insert-verified-form, baseflange-insert-verified-form-no-allowance, baseflange-insert-v1 (revisions before 30 only), then after the
existing ladder sheetmetal-kfactor-gauge-off and baseflange-kfactor-members-modify, and kfactor-continue-diagnostic (the recipe carries on, nothing saved).
"""
import hashlib
import json
import re
import unittest
from pathlib import Path
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base

REVISION = '29.5.1'
FIELD = dict(sw2021_sheet_metal=True)
VERIFIED = (0.002, False, 0.001, 0.01, 0.0, False, 0, 0, 1, 'KFactor', False, 2, 0.0001, 0.0001, 0.5, True, False, True, True)


def vba_body(macro, name):
    return re.split(r'\bEnd (?:Function|Sub)\b', macro.split('Private ' + name, 1)[1], maxsplit=1)[0]


class Base2021(Round4Base):
    def lines(self, entries, step='k-factor', recipe='S01a'):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == step]

    def attempts(self, entries):
        return self.lines(entries, 'base flange attempt failed')

    def old_ladder(self):
        """The ladder as it was before this round, as far as a test can ask for it: no insert in the verified form (a revision of 30 or more never makes it)
        and neither of the two new K-factor rungs. What stays different is the carry-on, which only makes the failure more informative."""
        self.scope['BASEFLANGE_INITIALIZE_FROM'] = 0
        for name in ('modify_sheet_gauge_off', 'modify_flange_members'):
            patcher = patch.object(self.scope['Builder'], name, lambda self, tried, label, k: False)
            patcher.start()
            self.addCleanup(patcher.stop)


class FieldReproduction(Base2021):
    """All three field facts at once, and the old ladder against them."""
    KNOBS = dict(FIELD, sw2021_insert_form='verified', sw2021_gauge_table=True, kfactor_takes='allowance_object')

    def test_the_old_calls_fail_on_the_mock_as_in_the_field(self):
        self.old_ladder()
        rows, app, entries = self.build(('S01a',), REVISION, **self.KNOBS)
        row = rows['S01a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        self.assertTrue(row['error'].startswith('the K-factor 0.44 did not take on the Sheet-Metal feature after the base flange built without Initialize: '), row['error'])
        # The field's attempt lines: the corrected call, the doc-example shape, Initialize.
        lines = self.attempts(entries)
        self.assertEqual(len(lines), 3, lines)
        self.assertIn('InsertSheetMetalBaseFlange2 (corrected call) returned no feature: Thickness(m)=0.002 ThickenDir=False Radius(m)=0.001 KFactor=0.44', lines[0])
        self.assertIn('InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature', lines[1])
        self.assertIn("IBaseFlangeFeatureData.Initialize raised AttributeError: Object doesn't support this property or method", lines[2])
        k = self.lines(entries)
        self.assertIn("IBaseFlangeFeatureData.SetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: SetCustomBendAllowance", k)
        self.assertIn("IBaseFlangeFeatureData.GetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: GetCustomBendAllowance", k)
        for rung in ('members of the Sheet-Metal data', 'sheetmetal-kfactor-allowance-object', 'baseflange-kfactor-modify'):
            self.assertIn('%s: ModifyDefinition returned True' % rung, k)
        self.assertIn('sheetmetal-kfactor-allowance-object: read back Type=1 KFactor=0.5', k)
        mitigations = row['mitigations']
        for name in ('baseflange-doc-example', 'baseflange-featuredata', 'baseflange-featuredata-no-initialize', 'baseflange-kfactor-on-data',
                     'sheetmetal-kfactor-allowance-object', 'baseflange-kfactor-modify'):
            self.assertEqual(mitigations[name]['primary_failed'], 1, name)
        self.assertEqual(mitigations['baseflange-featuredata']['fallback_ok'], 1)
        self.assertNotIn('baseflange-insert-verified-form', mitigations)
        self.assertFalse([name for name in self.files if name.startswith('S01a.')], self.files)

    def test_the_old_insert_arguments_return_nothing_and_the_verified_form_builds_on_the_mock(self):
        rows, app, entries = self.build(('S01a',), REVISION, **self.KNOBS)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        corrected, verified = self.calls(app, 'InsertSheetMetalBaseFlange2')  # ('InsertSheetMetalBaseFlange2', Thickness, ..., one entry per argument)
        # DirToUse, UseDefaultRelief, Merge, UseFeatScope, UseAutoSelect
        self.assertEqual((corrected[9], corrected[11], corrected[17], corrected[18], corrected[19]), (1, True, True, False, False))
        self.assertEqual((verified[9], verified[11], verified[17], verified[18], verified[19]), (1, False, False, True, True))
        self.assertEqual(rows['S01a']['mitigations']['baseflange-insert-verified-form'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        # the only k-factor line: the read-back right after the insert, which already holds the K-factor (no rung ran)
        self.assertEqual(self.lines(entries), ['baseflange-insert-verified-form base flange: the Sheet-Metal feature reads Type=2 KFactor=0.44, wanted K-factor 0.44'])


class VerifiedForm(Base2021):
    def test_the_verified_form_with_an_allowance_builds_the_flange_and_the_k_factor_at_once(self):
        rows, app, entries = self.build(('S01a', 'S02a'), REVISION, **dict(FIELD, sw2021_insert_form='verified'))
        for recipe in ('S01a', 'S02a'):
            with self.subTest(recipe=recipe):
                self.assertEqual(rows[recipe]['status'], 'ok', rows[recipe])
                self.assertEqual(rows[recipe]['mitigations']['baseflange-insert-verified-form'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
                self.assertNotIn('baseflange-featuredata', rows[recipe]['mitigations'])
                self.assertNotIn('baseflange-insert-verified-form-no-allowance', rows[recipe]['mitigations'])
                self.assertEqual(self.lines(entries, 'k-factor', recipe), ['baseflange-insert-verified-form base flange: the Sheet-Metal feature reads '
                                                                           'Type=2 KFactor=0.44, wanted K-factor 0.44'])
        inserts = [c for c in self.calls(app, 'InsertSheetMetalBaseFlange2') if c[11] is False]
        self.assertEqual(len(inserts), 2)
        # (Thickness, ThickenDir, Radius, ExtrudeDist1, ExtrudeDist2, FlipExtruDir, EndCondition1, EndCondition2, DirToUse, PCBA, UseDefaultRelief, ReliefType,
        #  ReliefWidth, ReliefDepth, ReliefRatio, UseReliefRatio, Merge, UseFeatScope, UseAutoSelect)
        self.assertEqual(inserts[0][1:], (0.002, False, 0.001, 0.01, 0.0, False, 0, 0, 1, ('KFactor', 2, 0.44), False, 2, 0.0001, 0.0001, 0.5, True, False, True, True))
        self.assertNotIn(('CreateDefinition', 34), app.calls)  # no base flange feature data (S02a's edge flange asks for 37)
        self.assertEqual(self.attempts(entries), [e for e in self.attempts(entries) if 'corrected call' in e])

    def test_the_verified_form_without_an_allowance_sets_the_k_factor_on_the_sheet_metal_feature(self):
        original = sw.FeatureManager.InsertSheetMetalBaseFlange2

        def refuse_the_allowance(self, *args):
            if args[9] is not None:
                return None  # the mock answers Nothing to a call with a real PCBA, as the doc-example shape did
            return original(self, *args)

        with patch.object(sw.FeatureManager, 'InsertSheetMetalBaseFlange2', refuse_the_allowance):
            rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_form='verified'))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-insert-verified-form'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['baseflange-insert-verified-form-no-allowance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(mitigations['sheetmetal-kfactor-allowance-object'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertIn('baseflange-insert-verified-form-no-allowance base flange: the Sheet-Metal feature reads Type=1 KFactor=0.5, wanted K-factor 0.44', self.lines(entries))

    def test_the_older_sixteen_argument_method_when_only_it_builds(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_form='v1'))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-insert-v1'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(mitigations['baseflange-insert-verified-form'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['baseflange-insert-verified-form-no-allowance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertNotIn('baseflange-featuredata', mitigations)
        (call,) = self.calls(app, 'InsertSheetMetalBaseFlange')
        self.assertEqual(call[1:], (0.002, False, 0.001, 0.01, 0.0, False, 0, 0, 1, ('KFactor', 2, 0.44), False, 2, 0.0001, 0.0001, 0.5, True))
        self.assertEqual(len(self.calls(app, 'InsertSheetMetalBaseFlange2')), 3)
        lines = self.attempts(entries)
        self.assertEqual(len(lines), 3, lines)
        self.assertTrue(all('InsertSheetMetalBaseFlange2' in line for line in lines))
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_every_insert_failing_ends_in_the_seven_way_error_after_the_feature_data(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, basefeature_nothing=True, sketch_select_by_id2_fails=True))
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('base flange failed seven ways', rows['S01a']['error'])
        self.assertIn('InsertSheetMetalBaseFlange (baseflange-insert-v1) returned no feature', rows['S01a']['error'])

    def test_the_verified_form_is_not_tried_on_revision_30_and_later(self):
        for revision in ('30.1.0', '34.4.0'):
            with self.subTest(revision=revision):
                rows, app, entries = self.build(('S01a',), revision)
                self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
                self.assertFalse([m for m in rows['S01a']['mitigations'] if 'verified-form' in m])
                self.assertFalse([c for c in self.calls(app, 'InsertSheetMetalBaseFlange2') if c[11] is False])
                self.assertEqual(self.calls(app, 'InsertSheetMetalBaseFlange'), [])

    def test_an_insert_built_flange_on_the_wrong_side_goes_to_the_modify_step(self):
        # ThickenDir does nothing for a closed profile (field, verified calls), so both builds are on the wrong side; the insert route has no ReverseDirection
        # rebuild (a feature-data member) and goes to the ModifyDefinition toggle of the built flange instead of being refused.
        original = self.scope['Builder'].base_flange_feature

        def never_reversed(self, profile, t, r, k, reverse, member='ReverseThickness'):
            return original(self, profile, t, r, k, False, member)

        with patch.object(self.scope['Builder'], 'base_flange_feature', never_reversed):
            rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_form='verified', thicken_wrong_first=True))
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('ModifyDefinition toggle of each', rows['S01a']['error'])
        mitigations = rows['S01a']['mitigations']
        self.assertIn('baseflange-modify-reverse', mitigations)
        self.assertNotIn('baseflange-reverse-direction', mitigations)


class GaugeTable(Base2021):
    def test_the_gauge_table_is_read_logged_and_switched_off_in_the_same_modify_as_the_k_factor(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_gauge_table=True))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        for name in ('sheetmetal-kfactor-allowance-object', 'baseflange-kfactor-modify'):
            self.assertEqual(mitigations[name], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, name)
        self.assertEqual(mitigations['sheetmetal-kfactor-gauge-off'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('baseflange-kfactor-members-modify', mitigations)
        self.assertNotIn('kfactor-continue-diagnostic', mitigations)
        lines = self.lines(entries)
        self.assertIn('sheetmetal-kfactor-allowance-object: read back Type=1 KFactor=0.5', lines)
        state = [l for l in lines if l.startswith('Sheet-Metal feature state: ')]
        self.assertEqual(state, ['Sheet-Metal feature state: UseGaugeTable=True GaugeTableFile=gauge.xls (GetUseGaugeTable returned 0) '
                                 'UseMaterialSheetMetalParameters=False BendRadius=0.001 Thickness=0.002'])
        self.assertIn('sheetmetal-kfactor-gauge-off: SetUseGaugeTable(False) returned 0', lines)
        self.assertIn('sheetmetal-kfactor-gauge-off: UseMaterialSheetMetalParameters=False returned None', lines)
        self.assertIn('sheetmetal-kfactor-gauge-off: read back Type=2 KFactor=0.44', lines)
        # the part is saved with the gauge table off, and the log says so
        self.assertEqual(lines[-1], 'sheetmetal-kfactor-gauge-off: the K-factor 0.44 took with the gauge table off and UseMaterialSheetMetalParameters False; '
                                    'the part is saved with the gauge table off')
        self.assertIn(('SetUseGaugeTable', False), app.calls)
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_without_a_gauge_table_the_rung_is_never_reached(self):
        rows, app, entries = self.build(('S01a',), REVISION, **FIELD)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertNotIn('sheetmetal-kfactor-gauge-off', rows['S01a']['mitigations'])
        self.assertFalse([l for l in self.lines(entries) if l.startswith('Sheet-Metal feature state')])

    def test_two_modifydefinitions_are_dropped_before_the_one_with_the_gauge_table_off_takes(self):
        # The mock itself: a ModifyDefinition with the gauge table still on drops the change, with it off in the same call keeps it.
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_gauge_table=True))
        self.assertEqual(len([c for c in self.calls(app, 'ModifyDefinition') if c[1] == 'SheetMetal']), 3)


class PreSecondGenerationMembers(Base2021):
    def test_the_k_factor_members_on_the_data_before_createfeature(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, kfactor_takes='baseflange_members'))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('sheetmetal-kfactor-allowance-object', mitigations)
        lines = self.lines(entries)
        self.assertEqual(lines[:4], ["IBaseFlangeFeatureData.SetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: SetCustomBendAllowance",
                                     "IBaseFlangeFeatureData.GetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: GetCustomBendAllowance",
                                     'IBaseFlangeFeatureData.OverrideKFactor returned None', 'IBaseFlangeFeatureData.KFactor returned None'])
        self.assertIn(('IBaseFlangeFeatureData', 'OverrideKFactor', (True,), 'put'), app.dispatch_calls)
        self.assertIn(('IBaseFlangeFeatureData', 'KFactor', (0.44,), 'put'), app.dispatch_calls)

    def test_the_k_factor_members_on_the_built_flange_with_modifydefinition(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, kfactor_takes='baseflange_members_modify'))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-kfactor-members-modify'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(mitigations['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        lines = self.lines(entries)
        self.assertIn('baseflange-kfactor-members-modify: UseGaugeTable=False returned None', lines)
        self.assertIn('baseflange-kfactor-members-modify: OverrideKFactor=True returned None', lines)
        self.assertIn('baseflange-kfactor-members-modify: KFactor=0.44 returned None', lines)
        self.assertEqual(lines[-1], 'baseflange-kfactor-members-modify: read back Type=2 KFactor=0.44')


class CarryOnDiagnostic(Base2021):
    """kfactor-continue-diagnostic: the K-factor cannot be set, the recipe is built to its end, nothing is saved, the row says K-factor first."""
    NOTHING_TAKES = dict(FIELD, kfactor_takes='none')

    def test_the_recipe_goes_on_to_its_later_features_and_nothing_is_saved(self):
        rows, app, entries = self.build(('S02a',), REVISION, **self.NOTHING_TAKES)
        row = rows['S02a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        self.assertTrue(row['error'].startswith('the K-factor 0.44 did not take on the Sheet-Metal feature after the base flange built without Initialize: '), row['error'])
        self.assertTrue(row['error'].endswith('; the later features then built without error; nothing was saved'), row['error'])
        # The edge flange of S02a was built after the K-factor failure.
        self.assertTrue([c for c in app.calls if c[0] in ('CreateFeature', 'InsertSheetMetalEdgeFlange2') and 'EdgeFlange' in str(c)])
        self.assertEqual(row['mitigations']['kfactor-continue-diagnostic'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        for name in ('sheetmetal-kfactor-gauge-off', 'baseflange-kfactor-members-modify'):
            self.assertEqual(row['mitigations'][name], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, name)
        self.assertFalse([name for name in self.files if name.startswith('S02a.')], self.files)
        logged = [l for l in self.lines(entries, 'k-factor', 'S02a') if l.startswith('kfactor-continue-diagnostic: ')]
        self.assertEqual(len(logged), 1)
        self.assertTrue(logged[0].endswith('; the recipe goes on to its later features and is not saved'))

    def test_a_later_failure_is_appended_after_the_k_factor_error(self):
        rows, app, entries = self.build(('S02a',), REVISION, **dict(self.NOTHING_TAKES, edgeflange_legacy_nothing=True))
        row = rows['S02a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        error = row['error']
        self.assertTrue(error.startswith('the K-factor 0.44 did not take on the Sheet-Metal feature'), error)
        later = error.index('; S02a: ')
        self.assertLess(error.index('did not take'), later)
        self.assertNotIn('later features then built without error', error)
        self.assertIn('returned no feature', error[later:])
        self.assertFalse([name for name in self.files if name.startswith('S02a.')], self.files)

    def test_a_recipe_without_the_failure_is_saved_as_before(self):
        rows, app, entries = self.build(('S01a', 'S02a'), REVISION, **FIELD)
        for recipe in ('S01a', 'S02a'):
            self.assertEqual(rows[recipe]['status'], 'ok', rows[recipe])
            self.assertEqual(len(rows[recipe]['files']), 2)
            self.assertNotIn('kfactor-continue-diagnostic', rows[recipe]['mitigations'])

    def test_a_failure_does_not_leak_into_the_next_recipe(self):
        rows, app, entries = self.build(('S01a', 'S02a'), REVISION, **dict(FIELD, kfactor_takes='none'))
        self.assertEqual({r['status'] for r in rows.values()}, {'failed'})
        for recipe in ('S01a', 'S02a'):
            self.assertEqual(rows[recipe]['error'].count('did not take on the Sheet-Metal feature'), 1, rows[recipe]['error'])


class ReviewFixes(Base2021):
    def test_a_new_insert_that_raises_does_not_end_the_ladder(self):
        for raises in ('verified', 'v1', 'both'):
            with self.subTest(raises=raises):
                rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_raises=raises))
                self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
                self.assertEqual(rows['S01a']['mitigations']['baseflange-featuredata']['fallback_ok'], 1)
                text = ' '.join(self.attempts(entries))
                if raises in ('verified', 'both'):
                    self.assertIn('InsertSheetMetalBaseFlange2 (baseflange-insert-verified-form) raised AttributeError: Object doesn\'t support this property or method', text)
                    self.assertIn('InsertSheetMetalBaseFlange2 (baseflange-insert-verified-form-no-allowance) raised AttributeError', text)
                if raises in ('v1', 'both'):
                    self.assertIn('InsertSheetMetalBaseFlange (baseflange-insert-v1) raised TypeError: Type mismatch', text)

    def test_a_raising_verified_form_still_reaches_the_older_method(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_form='v1', sw2021_insert_raises='verified'))
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual(rows['S01a']['mitigations']['baseflange-insert-v1'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('baseflange-featuredata', rows['S01a']['mitigations'])

    def test_when_every_way_raises_or_fails_the_error_carries_the_raised_texts(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_raises='both', basefeature_nothing=True, sketch_select_by_id2_fails=True))
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('base flange failed seven ways', rows['S01a']['error'])
        self.assertIn('InsertSheetMetalBaseFlange (baseflange-insert-v1) raised TypeError', rows['S01a']['error'])

    def test_revision_30_runs_neither_new_k_factor_step_nor_the_members_on_the_data(self):
        rows, app, entries = self.build(('S01a',), '30.1.0', **dict(FIELD, kfactor_takes='none'))
        row = rows['S01a']
        self.assertEqual(row['status'], 'failed')
        for name in ('sheetmetal-kfactor-gauge-off', 'baseflange-kfactor-members-modify', 'baseflange-insert-verified-form', 'baseflange-insert-v1'):
            self.assertNotIn(name, row['mitigations'])
        self.assertIn('kfactor-continue-diagnostic', row['mitigations'])  # on every revision: nothing is saved and the row fails
        self.assertEqual(row['files'], [])
        self.assertFalse([l for l in self.lines(entries) if 'OverrideKFactor' in l or 'Sheet-Metal feature state' in l])
        self.assertEqual(self.calls(app, 'InsertSheetMetalBaseFlange'), [])

    def test_revision_34_refuses_a_wrong_side_exactly_as_before(self):
        original = self.scope['Builder'].base_flange_feature

        def never_reversed(self, profile, t, r, k, reverse, member='ReverseThickness'):
            return original(self, profile, t, r, k, False, member)

        with patch.object(self.scope['Builder'], 'base_flange_feature', never_reversed):
            rows, app, entries = self.build(('S01a',), '34.4.0', thicken_wrong_first=True)
        row = rows['S01a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('base flange thickness is not on the +Z side of its sketch', row['error'])
        self.assertNotIn('ModifyDefinition toggle', row['error'])
        self.assertIn('baseflange-thicken-reverse', row['mitigations'])
        self.assertNotIn('baseflange-modify-reverse', row['mitigations'])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)])

    def test_the_call_sequence_of_every_sheet_metal_recipe_is_the_one_origin_main_made(self):
        pinned = json.loads((Path(__file__).parent / 'fixtures_solidworks_sm_calls_main.json').read_text())
        by_id = {d['id']: d for d in self.designs}
        for revision, recipes in pinned.items():
            ids = tuple(sorted(recipes))
            for design_id in ids:
                with self.subTest(revision=revision, recipe=design_id):
                    rows, app, entries = self.build((design_id,), revision)
                    # the mock's own file is the template path of NewDocument: it names the checkout, so it is not part of the sequence
                    # construction sets were made on main too, but its mock did not record them (W07 added that): they stay out of the pin
                    # the STEP schema setting (preference 78) is set and read back once per run since 2026.12.10.2: run setup, not a recipe's calls
                    made = [c for c in app.calls if c[0] != 'ConstructionGeometry'
                            and not (c[0] in ('GetUserPreferenceIntegerValue', 'SetUserPreferenceIntegerValue') and c[1:2] == (78,))]
                    calls = hashlib.sha256(repr(made).replace(sw.__file__, '<mock>').encode()).hexdigest()[:16]
                    mitigations = hashlib.sha256(json.dumps(rows[design_id]['mitigations'], sort_keys=True).encode()).hexdigest()[:16]
                    self.assertEqual({'status': rows[design_id]['status'], 'calls': calls, 'n': len(made), 'mitigations': mitigations}, recipes[design_id])
        self.assertTrue(all(i in by_id for i in ids))

    def test_a_later_not_scripted_keeps_the_k_factor_text_and_fails_the_row(self):
        # The later outcome is NotScripted (a feature the adapter cannot build): it used to turn the row not_scripted and drop the K-factor text.
        def not_scripted(self, p):
            raise self_scope['NotScripted']('the later feature is not scripted')

        self_scope = self.scope
        with patch.object(self.scope['Builder'], 'edge_flange', not_scripted):
            rows, app, entries = self.build(('S02a',), REVISION, **dict(FIELD, kfactor_takes='none'))
            row = rows['S02a']
            self.assertEqual(row['status'], 'failed', row)
            self.assertTrue(row['error'].startswith('the K-factor 0.44 did not take on the Sheet-Metal feature'), row['error'])
            self.assertTrue(row['error'].endswith('; S02a: the later feature is not scripted') or 'the later feature is not scripted' in row['error'], row['error'])
            self.assertEqual(row['files'], [])
            # without the K-factor failure the same NotScripted still gives not_scripted
            rows, app, entries = self.build(('S02a',), REVISION, **dict(FIELD, sw2021_insert_form='verified'))
            self.assertEqual(rows['S02a']['status'], 'not_scripted', rows['S02a'])

    def test_the_extrude_distances_are_the_corrected_calls_own(self):
        rows, app, entries = self.build(('S01a',), REVISION, **dict(FIELD, sw2021_insert_form='verified'))
        corrected, verified = self.calls(app, 'InsertSheetMetalBaseFlange2')
        self.assertEqual(corrected[4:6], verified[4:6])  # ExtrudeDist1, ExtrudeDist2
        self.assertEqual(verified[4:6], (0.01, 0.0))


class Vba2021Round23(Round4Base):
    def macro(self):
        return self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_verified_form_in_the_macro(self):
        macro = self.macro()
        ladder = vba_body(macro, 'Function BaseFlangeFeature(')
        for text in ('If swMajor < BASEFLANGE_INITIALIZE_FROM Then', 'BaseFlangeVerifiedForm(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures, True)',
                     'BaseFlangeVerifiedForm(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures, False)',
                     'BaseFlangeOlderMethod(profileFeature, thickness, radius, kFactor, reverseSide, baseInputs, failures)', 'ways = "seven"',
                     'Err.Raise 5, , "Base flange failed " & ways & " ways: " & failures'):
            self.assertIn(text, ladder)
        self.assertLess(ladder.index('BaseFlangeVerifiedForm('), ladder.index('RecordMitigation "baseflange-doc-example", True, True'))
        self.assertIn('Private Const BASEFLANGE_INITIALIZE_FROM As Long = 30', macro)
        body = vba_body(macro, 'Function BaseFlangeVerifiedForm(')
        for text in ('"baseflange-insert-verified-form"', '"baseflange-insert-verified-form-no-allowance"', 'RecordMitigation rungName, True, True',
                     'InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True, False, True, True)',
                     'InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, Nothing, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True, False, True, True)',
                     'SetSheetKFactor kFactor, rungName & " base flange"', 'NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (" & rungName & ") returned no feature: "'):
            self.assertIn(text, body)
        self.assertIn('Private Const swSheetMetalReliefTear As Long = 2', macro)
        older = vba_body(macro, 'Function BaseFlangeOlderMethod(')
        for text in ('RecordMitigation "baseflange-insert-v1", True, True',
                     'InsertSheetMetalBaseFlange(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, False, swSheetMetalReliefTear, 0.0001, 0.0001, 0.5, True)',
                     'SetSheetKFactor kFactor, "baseflange-insert-v1 base flange"', 'InsertSheetMetalBaseFlange (baseflange-insert-v1) returned no feature: '):
            self.assertIn(text, older)

    def test_the_k_factor_rungs_and_the_carry_on_in_the_macro(self):
        macro = self.macro()
        ladder = vba_body(macro, 'Sub SetSheetKFactor(')
        order = ['ModifySheetK(tried, "members of the Sheet-Metal data", kFactor, False)', 'RecordMitigation "sheetmetal-kfactor-allowance-object", True, True',
                 'RecordMitigation "baseflange-kfactor-modify", True, True', 'RecordMitigation "sheetmetal-kfactor-gauge-off", True, True',
                 'ModifySheetGaugeOff(tried, "sheetmetal-kfactor-gauge-off", kFactor)', 'RecordMitigation "baseflange-kfactor-members-modify", True, True',
                 'ModifyFlangeMembers(tried, "baseflange-kfactor-members-modify", kFactor)', 'RecordMitigation "kfactor-continue-diagnostic", True, True',
                 'kFailure = "the K-factor " & NumberList(Array(kFactor)) & " did not take on the Sheet-Metal feature after the "']
        positions = [ladder.index(text) for text in order]
        self.assertEqual(positions, sorted(positions))
        self.assertNotIn('Err.Raise', ladder)
        gauge = vba_body(macro, 'Function ModifySheetGaugeOff(')
        for text in ('GaugeState(sheetData)', 'sheetData.SetUseGaugeTable(False, "")', 'sheetData.UseMaterialSheetMetalParameters = False',
                     'sheetData.GetCustomBendAllowance()', 'sheetData.SetCustomBendAllowance allowance', 'sheet.ModifyDefinition(sheetData, doc, Nothing)',
                     'ModifySheetGaugeOff = ReadSheetK(kFactor, text)'):
            self.assertIn(text, gauge)
        self.assertLess(gauge.index('SetUseGaugeTable'), gauge.index('sheet.ModifyDefinition'))
        state = vba_body(macro, 'Function GaugeState(')
        for text in ('sheetData.GetUseGaugeTable(useGauge, gaugeFile)', 'sheetData.UseMaterialSheetMetalParameters', 'sheetData.BendRadius', 'sheetData.Thickness'):
            self.assertIn(text, state)
        members = vba_body(macro, 'Function ModifyFlangeMembers(')
        for text in ('baseFlangeData.UseGaugeTable = False', 'baseFlangeData.OverrideKFactor = True', 'baseFlangeData.KFactor = kFactor',
                     'flange.ModifyDefinition(baseFlangeData, doc, Nothing)'):
            self.assertIn(text, members)
        on_data = vba_body(macro, 'Function KFactorOnData(')
        for text in ('baseData.OverrideKFactor = True', 'baseData.KFactor = kFactor'):
            self.assertIn(text, on_data)
        attempt = vba_body(macro, 'Sub AttemptDesign(')
        self.assertIn('kFailure = ""', attempt)
        self.assertLess(attempt.index('BuildDesign index'), attempt.index('If Len(kFailure) > 0 Then Err.Raise 5, , "the later features then built without error; nothing was saved"'))
        self.assertLess(attempt.index('If Len(kFailure) > 0 Then Err.Raise'), attempt.index('SaveFile fs.BuildPath(folder, native)'))
        self.assertIn('If Len(kFailure) > 0 Then message = kFailure & "; " & message', vba_body(macro, 'Sub RunDesign('))
        self.assertIn('If Len(kFailure) > 0 Then TryAttempt = kFailure & "; " & TryAttempt', vba_body(macro, 'Function TryAttempt('))

    def test_the_wrong_side_steps_in_the_macro(self):
        body = vba_body(self.macro(), 'Function BaseFlange(')
        self.assertIn('If baseRoute = "featuredata" Then', body)
        self.assertLess(body.index('If baseRoute = "featuredata" Then'), body.index('RecordMitigation "baseflange-reverse-direction", True, True'))
        self.assertLess(body.index('RecordMitigation "baseflange-reverse-direction", True, True'), body.index('If verdict = "wrong" Then', body.index('Step 3') - 600))
        # revisions of 30 or more refuse an insert-route wrong side exactly as before
        self.assertIn('ElseIf verdict = "other" Or (baseRoute <> "featuredata" And swMajor >= BASEFLANGE_INITIALIZE_FROM) Then', body)

    def test_the_new_insert_rungs_and_steps_are_guarded_and_gated_in_the_macro(self):
        macro = self.macro()
        for function in ('Function BaseFlangeVerifiedForm(', 'Function BaseFlangeOlderMethod('):
            body = vba_body(macro, function)
            self.assertLess(body.index('On Error GoTo Failed'), body.index('doc.FeatureManager.InsertSheetMetalBaseFlange'), function)
            self.assertIn('Failed:', body)
            self.assertIn(') raised " & errText', body)
        ladder = vba_body(macro, 'Sub SetSheetKFactor(')
        self.assertLess(ladder.index('If swMajor < BASEFLANGE_INITIALIZE_FROM Then'), ladder.index('RecordMitigation "sheetmetal-kfactor-gauge-off", True, True'))
        self.assertLess(ladder.index('RecordMitigation "baseflange-kfactor-members-modify", True, True'), ladder.index('RecordMitigation "kfactor-continue-diagnostic", True, True'))
        self.assertIn('the part is saved with the gauge table off', ladder)
        self.assertIn('If swMajor < BASEFLANGE_INITIALIZE_FROM Then', vba_body(macro, 'Function KFactorOnData('))
        self.assertIn('Or (baseRoute <> "featuredata" And swMajor >= BASEFLANGE_INITIALIZE_FROM) Then', vba_body(macro, 'Function BaseFlange('))
        self.assertNotIn('0.02', vba_body(macro, 'Function BaseFlangeVerifiedForm(') + vba_body(macro, 'Function BaseFlangeOlderMethod('))

    def test_the_macro_still_lints_and_dispatches(self):
        lint_vba(self.macro())
        validate_vba_dispatch(self.macro())

    def test_both_runtimes_name_the_same_rungs(self):
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        macro = self.macro()
        for name in ('baseflange-insert-verified-form', 'baseflange-insert-verified-form-no-allowance', 'baseflange-insert-v1', 'sheetmetal-kfactor-gauge-off',
                     'baseflange-kfactor-members-modify', 'kfactor-continue-diagnostic'):
            self.assertIn("'%s'" % name, python, name)
            self.assertIn('"%s"' % name, macro, name)
        self.assertIn('BASEFLANGE_INITIALIZE_FROM = 30', python)


if __name__ == '__main__':
    unittest.main()
