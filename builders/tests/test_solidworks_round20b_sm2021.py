"""Round 20b: every sheet-metal recipe failed on SolidWorks 2021 (revision 29) in the field run of 2026.11.24.3.

The field facts the mock now models (flag sw2021_sheet_metal):
  1. InsertSheetMetalBaseFlange2 returned Nothing, twice, for a profile sketch selected with IFeature.Select2.
  2. IBaseFlangeFeatureData has no Initialize: Err 438 "Object doesn't support this property or method". The raise threw away the reasons
     attempts 1 and 2 had failed, so the log never said why.
The ladder is now: corrected call, doc-example shape, feature data (members set directly when Initialize raises, K-factor on the Sheet-Metal
feature afterwards), then the corrected call with the profile selected by SelectByID2. Every failure is logged as it happens.
"""
import re
import unittest

from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base

REVISION = '29.1.0'


class SheetMetal2021(Round4Base):
    def attempt_lines(self, entries):
        return [e['Err.Description'] for e in entries if e['step'] == 'base flange attempt failed']

    def test_without_initialize_the_members_are_set_directly_and_the_k_factor_goes_on_the_sheet_metal_feature(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        # Round 23: revision 29 now tries the verified form twice (PCBA given, then Nothing) between the corrected call and the doc-example shape.
        self.assertEqual(len(self.calls(app, 'InsertSheetMetalBaseFlange2')), 4)  # attempts 1, the two verified forms, and 2
        self.assertNotIn(('InitializeBaseFlange', False, True, 1, 0.5), app.calls)
        create = next(c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'BaseFlangeFeatureData')
        self.assertEqual(dict(create[2]), {'BendRadius': .001, 'ReverseThickness': False, 'Thickness': .002, 'UseGaugeTable': False})
        self.assertIn(('ModifyDefinition', 'SheetMetal', 'SheetMetalFeatureData'), app.calls)
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-featuredata-no-initialize'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(mitigations['baseflange-featuredata'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('baseflange-selectbyid', mitigations)
        check = next(e for e in entries if e['step'] == 'expect check')
        self.assertIn('k_factor=0.44', check['Err.Description'])

    def test_every_failed_attempt_is_logged_when_it_happens_with_its_inputs_and_what_is_selected(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        lines = self.attempt_lines(entries)
        # Round 23: three lines more (the verified form with and without an allowance, the older 16-argument method), between the corrected call and the
        # doc-example shape.
        self.assertEqual(len(lines), 6, lines)
        self.assertIn('corrected call', lines[0])
        self.assertIn('DirToUse=1', lines[0])
        self.assertIn('(selected=1 mark0=1 mark1=0)', lines[0])
        self.assertIn('profile feature type=Sketch', lines[0])
        self.assertIn('baseflange-insert-verified-form)', lines[1])
        self.assertIn('baseflange-insert-verified-form-no-allowance)', lines[2])
        self.assertIn('InsertSheetMetalBaseFlange (baseflange-insert-v1)', lines[3])
        self.assertIn('doc-example shape', lines[4])
        self.assertIn('DirToUse=0', lines[4])
        self.assertIn('IBaseFlangeFeatureData.Initialize raised AttributeError', lines[5])
        self.assertIn("Object doesn't support this property or method", lines[5])

    def test_select_by_id2_is_the_fourth_route(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, basefeature_nothing=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        (picked,) = [c for c in app.calls if c[0] == 'SelectByID2' and c[2] == 'SKETCH']
        self.assertEqual(picked[3:], (0.0, 0.0, 0.0, False, 0, 0))
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-selectbyid'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(mitigations['baseflange-featuredata'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        # Round 23: two Insert calls more (the verified form twice) and three lines more (and the older method's call).
        self.assertEqual(len(self.calls(app, 'InsertSheetMetalBaseFlange2')), 5)
        self.assertEqual(len(self.calls(app, 'InsertSheetMetalBaseFlange')), 1)
        lines = self.attempt_lines(entries)
        self.assertEqual(len(lines), 7, lines)
        self.assertIn('CreateFeature(IBaseFlangeFeatureData) returned no feature', lines[6])
        self.assertIn('feature data without Initialize', lines[6])

    def test_when_everything_fails_the_error_and_the_log_carry_every_reason(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, basefeature_nothing=True, sketch_select_by_id2_fails=True)
        self.assertEqual(rows['S01a']['status'], 'failed')
        error = rows['S01a']['error']
        wanted = ('base flange failed seven ways', 'corrected call', 'doc-example shape', 'Initialize raised AttributeError',
                  "Object doesn't support this property or method", 'CreateFeature(IBaseFlangeFeatureData) returned no feature',
                  'SelectByID2 route failed', 'selection by SelectByID2 failed', 'Thickness(m)=0.002', 'KFactor=0.44',
                  'profile feature type=Sketch')
        for text in wanted:
            self.assertIn(text, error)
        logged = ' '.join(self.attempt_lines(entries))
        for text in wanted[1:]:
            self.assertIn(text, logged)
        self.assertEqual(rows['S01a']['files'], [])

    def test_the_wrong_side_retry_runs_the_ladder_again_on_2021(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, thicken_wrong_first=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)])

    def test_a_good_revision_is_untouched(self):
        rows, app, entries = self.build(('S01a',), '34.4.0')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual(self.attempt_lines(entries), [])
        self.assertFalse([m for m in rows['S01a']['mitigations'] if m.startswith('baseflange')])

    def test_old_ladder_without_initialize_fails_the_recipe_in_the_mock(self):
        # The ladder as it stood: attempt 3 called Initialize unguarded. On this mock that is the field's Err 438.
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S01a']['status'], 'ok')
        with self.assertRaises(AttributeError):
            app.currentdoc.FeatureManager.CreateDefinition(34).Initialize(False, True, None, False, 1, True, 0.5, 0.0, 0.0)


def vba_body_of(macro, name):
    return re.split(r'\bEnd (?:Function|Sub)\b', macro.split('Private ' + name, 1)[1], maxsplit=1)[0]


class SheetMetal2021Vba(Round4Base):
    def body(self, name):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        return re.split(r'\bEnd (?:Function|Sub)\b', macro.split('Private ' + name, 1)[1], maxsplit=1)[0]

    def test_vba_has_the_same_attempts_and_logs_each_failure(self):
        ladder = self.body('Function BaseFlangeFeature(')
        for text in ('RecordMitigation "baseflange-doc-example", True, True', 'RecordMitigation "baseflange-featuredata", True, True',
                     'RecordMitigation "baseflange-selectbyid", True, True', 'BaseFlangeByData(', 'BaseFlangeBySelectId(',
                     'SetSheetKFactor kFactor, "base flange built without Initialize"', 'Base flange failed " & ways & " ways: "',
                     'NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary() & ProfileNote(profileFeature)',
                     'NoteBaseFlangeAttempt failures, "InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: '):
            self.assertIn(text, ladder)
        self.assertNotIn('Base flange failed three ways', ladder)
        data = self.body('Function BaseFlangeByData(')
        for text in ('On Error Resume Next', 'baseData.Initialize False, True, allowance', 'RecordMitigation "baseflange-featuredata-no-initialize", True, True',
                     'IBaseFlangeFeatureData.Initialize raised', 'IBaseFlangeFeatureData route failed with', 'baseData.Thickness = thickness',
                     'baseData.UseGaugeTable = False', 'CreateFeature(IBaseFlangeFeatureData) returned no feature'):
            self.assertIn(text, data)
        # Initialize is the only line under Resume Next, and the handler is back before the members are set.
        self.assertLess(data.index('baseData.Initialize'), data.index('On Error GoTo Failed', data.index('baseData.Initialize')))
        self.assertLess(data.index('On Error GoTo Failed', data.index('baseData.Initialize')), data.index('baseData.Thickness'))
        select = self.body('Function BaseFlangeBySelectId(')
        self.assertIn('PrepareBaseFlange(profileFeature, kFactor, True, True)', select)
        self.assertIn('SelectByID2(profileFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0)', self.body('Function PrepareBaseFlange('))
        self.assertIn('AppendLog currentFolder, currentIdentity, "base flange attempt failed"', self.body('Sub NoteBaseFlangeAttempt('))

    def test_the_macro_still_lints_and_dispatches(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)

    def test_the_old_non_2_method_is_called_only_by_the_round_23_rung(self):
        # Round 23: the Help gives its sixteen arguments (the first sixteen of the 2 method); it is called in one place, on revisions before 30.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertEqual(len(re.findall(r'InsertSheetMetalBaseFlange\(', macro)), 1)
        self.assertIn('InsertSheetMetalBaseFlange(', vba_body_of(macro, 'Function BaseFlangeOlderMethod('))


if __name__ == '__main__':
    unittest.main()
