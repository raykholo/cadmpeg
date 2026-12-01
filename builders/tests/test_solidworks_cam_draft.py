"""Light checks on the SOLIDWORKS CAM draft (builders/drafts/solidworks-cam). No SolidWorks needed."""
import re
import unittest
from pathlib import Path

import test_solidworks_vba_lint as lint

DRAFT = Path(__file__).resolve().parents[1] / 'drafts' / 'solidworks-cam'
MACRO = DRAFT / 'FixtureBuilder-CAM.bas'
EXTRA_BUILTINS = set('vbmethod vbget vblet callbyname vbexclamation isobject typename ascw freefile vbcalltype seek vbfromunicode'.split())


def macro_text():
    return MACRO.read_text(encoding='utf-8')


class CamDraftTests(unittest.TestCase):
    def test_option_explicit_and_every_name_is_declared(self):
        src = macro_text()
        self.assertEqual(src.splitlines()[1], 'Option Explicit')
        self.assertEqual(lint.undeclared(src), [])
        saved = set(lint.VBA_BUILTINS)
        lint.VBA_BUILTINS |= EXTRA_BUILTINS
        try:
            self.assertEqual(lint.undeclared_reads(src), [])
        finally:
            lint.VBA_BUILTINS.clear()
            lint.VBA_BUILTINS.update(saved)

    def test_no_function_uses_another_one_without_parentheses(self):
        self.assertEqual(lint.bare_references(macro_text()), [])

    def test_no_line_over_1023_characters_and_no_long_continuation_run(self):
        run = 0
        for number, line in enumerate(macro_text().splitlines(), 1):
            self.assertLessEqual(len(line), 1023, 'line %d' % number)
            run = run + 1 if line.endswith(' _') else 0
            self.assertLessEqual(run, 24, 'line %d' % number)

    def test_every_recipe_id_in_spec_is_in_the_macro_or_by_hand(self):
        spec = (DRAFT / 'SPEC.md').read_text(encoding='utf-8')
        by_hand = (DRAFT / 'BY-HAND.md').read_text(encoding='utf-8')
        macro = macro_text()
        ids = sorted(set(re.findall(r'SW-M\d\d[a-z]\b', spec)))
        self.assertGreaterEqual(len(ids), 20)
        for recipe in ids:
            with self.subTest(recipe=recipe):
                self.assertTrue(recipe in by_hand or recipe[3:] in macro, recipe)

    def test_the_macro_recipe_list_covers_every_fusion_m_id_and_the_two_new_ones(self):
        import json
        spec = json.loads((DRAFT.parents[2] / 'portal' / 'cam-recipes.json').read_text(encoding='utf-8'))
        wanted = []
        for r in spec['recipes']:
            wanted += [r['id'] + 'a'] + [t['id'] for t in r.get('twins', [])]
        listed = re.search(r'RecipeList = "([^"]+)"', macro_text()).group(1).split(',')
        for recipe in wanted:
            self.assertIn(recipe, listed)
        self.assertIn('M12a', listed)
        self.assertIn('M13a', listed)

    def test_the_macro_writes_only_under_the_neutral_folder(self):
        src = macro_text()
        # the only drive paths in the macro are the neutral default root and the fallback of it
        drives = re.findall(r'"([A-Za-z]:\\[^"]*)"', src)
        self.assertEqual(sorted(set(drives)), ['C:\\FixtureBuilder'])
        self.assertIn('\\Documents\\FixtureBuilder', src)
        for forbidden in ('CurDir', 'ChDir', 'MyDocuments', '%TEMP%', 'Environ$("TEMP")', 'Environ$("USERPROFILE")'):
            self.assertNotIn(forbidden, src)
        # The Desktop is used only to copy the finished zip to (DesktopCopy); nothing is built or saved there.
        desktop = [l for l in src.splitlines() if 'SpecialFolders' in l or 'Namespace(0)' in l]
        self.assertEqual(desktop, ['    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")',
                                   '    If Len(desk) = 0 Then desk = CreateObject("Shell.Application").Namespace(0).Self.Path'])
        self.assertEqual(len(re.findall(r'\.CopyFile\b', src)), 1)
        self.assertIn('fs.CopyFile zipFile, fs.BuildPath(desk, fs.GetFileName(zipFile)), True', src)
        for number, line in enumerate(src.splitlines(), 1):
            code = line.split("'")[0] if '"' not in line.split("'")[0][-1:] else line
            if re.search(r'\bWriteText\b', code) and not code.strip().startswith(('Private', 'Print')):
                self.assertRegex(code, r'WriteText (runFolder|folder)\b', 'line %d' % number)
            if re.search(r'\bOpen .* For (Output|Append)\b', code):
                self.assertRegex(code, r'(runFolder|path)', 'line %d' % number)
            if re.search(r'\.(DeleteFile|CreateFolder|SaveAs)\b', code):
                self.assertRegex(code, r'(runFolder|folder|path|target)', 'line %d' % number)
        self.assertIn('PersonalReason(target)', src)

    def test_no_cam_member_name_is_written_in_the_macro(self):
        # clean room: CAM members come from cam-members.ini only; CallByName never gets a literal member name
        # The one literal is SolidWorks' own Application.SldWorks, read late-bound so the module also compiles outside SolidWorks.
        for line in macro_text().splitlines():
            if 'CallByName' in line and 'CallByName(Application, "SldWorks", VbGet)' not in line:
                self.assertNotRegex(line, r'CallByName\([^,]+,\s*"')
        self.assertNotRegex(macro_text(), r'\bCW[A-Z][A-Za-z]+\b')

    def test_the_version_constant_and_the_finish_message(self):
        src = macro_text()
        self.assertIn('Private Const BUILDER_VERSION As String = "2026.12.01.1-cam-draft"', src)
        self.assertIn('Succeeded. Attach this file in the DM:', src)
        self.assertIn('FixtureBuilder-CAM.log', src)
        self.assertIn('results.json', src)

    def test_coverage_names_every_cam_step_the_macro_calls(self):
        coverage = (DRAFT / 'API-COVERAGE.md').read_text(encoding='utf-8')
        steps = sorted(set(re.findall(r'CamTry "(C\d\d)"', macro_text())))
        self.assertGreaterEqual(len(steps), 10)
        for step in steps:
            self.assertIn('| %s |' % step, coverage)
            headings = [l for l in (DRAFT / 'BY-HAND.md').read_text(encoding='utf-8').splitlines() if l.startswith('**C')]
            self.assertTrue(any(step in h for h in headings), step)


PROBE = DRAFT / 'CamApiProbe.bas'
# Names the shared lint does not know: Windows API Declares, VBA pointer built-ins, #If constants and hex literals (&H10 reads as H10).
PROBE_KNOWN = set('''CLngPtr CopyMemory Debug DispCallFunc H10 H40 HFFFF LoadTypeLibEx ObjPtr RegCloseKey RegEnumKeyExW
    RegOpenKeyExW RegQueryValueExW StrPtr VarPtr VariantCopy Win64 vbLong vbNullChar'''.split())


class CamProbeTests(unittest.TestCase):
    """The CAM API probe runs inside SolidWorks as a macro: no PowerShell, no terminal, no admin rights."""

    def test_option_explicit_and_every_name_is_declared(self):
        src = PROBE.read_text(encoding='utf-8')
        self.assertEqual(src.splitlines()[0], 'Attribute VB_Name = "CamApiProbe"')
        self.assertIn('\nOption Explicit\n', src)
        self.assertEqual(lint.undeclared(src), [])
        saved = set(lint.VBA_BUILTINS)
        lint.VBA_BUILTINS |= EXTRA_BUILTINS
        try:
            self.assertEqual(sorted(set(lint.undeclared_reads(src)) - PROBE_KNOWN), [])
        finally:
            lint.VBA_BUILTINS.clear()
            lint.VBA_BUILTINS.update(saved)
        self.assertEqual(lint.bare_references(src), [])

    def test_no_line_over_1023_characters(self):
        for number, line in enumerate(PROBE.read_text(encoding='utf-8').splitlines(), 1):
            self.assertLessEqual(len(line), 1023, 'line %d' % number)

    def test_writes_only_the_listing_in_the_neutral_folder(self):
        src = PROBE.read_text(encoding='utf-8')
        # The Desktop as Windows resolves it; Public Documents\FixtureBuilder only when the Desktop cannot be written.
        self.assertIn('SpecialFolders("Desktop")', src)
        self.assertIn('desk & "\\SolidWorksCAM-API.txt"', src)
        self.assertIn('folder & "\\SolidWorksCAM-API.txt"', src)
        self.assertIn('Environ$("PUBLIC")', src)
        self.assertIn('& "\\Documents\\FixtureBuilder"', src)
        self.assertEqual(src.count('CreateTextFile('), 2)
        self.assertIn('explorer.exe /select,', src)
        self.assertIn('Attach this file in the DM', src)
        code = '\n'.join(l.split("'")[0] for l in src.splitlines())
        self.assertNotRegex(code, r'\bOpen .* For (Output|Append|Binary)\b')
        for forbidden in ('DeleteFile', 'RegSetValue', 'RegCreateKey', 'RegDeleteKey', 'SaveAs'):
            self.assertNotIn(forbidden, code)

    def test_strips_user_and_computer_names_before_writing(self):
        src = PROBE.read_text(encoding='utf-8')
        for name in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME'):
            self.assertIn('Environ$("%s")' % name, src)
        self.assertIn('ts.WriteLine Scrub(CStr(s))', src)

    def test_both_macros_run_no_other_program(self):
        for path in (PROBE, MACRO):
            src = path.read_text(encoding='utf-8').lower()
            code = '\n'.join(l.split("'")[0] for l in src.splitlines())
            for forbidden in ('powershell', 'cmd.exe', 'cmd /c', 'wscript.shell").run "power', 'shell(', 'compress-archive'):
                with self.subTest(path=path.name, forbidden=forbidden):
                    self.assertNotIn(forbidden, code)


if __name__ == '__main__':
    unittest.main()
