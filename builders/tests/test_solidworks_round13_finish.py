"""Round 13: the finish message matches the other builders: counts, the Discord direct message step, a log line, Explorer reveal
and a message box for a person at the screen, nothing but the log when unattended, and no second box under the launcher."""
import os
from pathlib import Path
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / 'dist' / 'solidworks'
NEXT = 'Attach this file in the DM:\n'


def rows(**counts):
    return [{'status': status} for status, n in counts.items() for _ in range(n)]


class FinishMessagePython(Round4Base):
    def test_exact_wording_plural(self):
        text = self.scope['finish_message'](rows(ok=3, failed=1, not_scripted=2), 'C:/z/a.zip')
        self.assertEqual(text, '6 recipes: 3 built, 1 failed, 2 not scripted (details in FixtureBuilder.log).\n' + NEXT + 'C:/z/a.zip')

    def test_singular(self):
        text = self.scope['finish_message'](rows(ok=1), 'z.zip')
        self.assertEqual(text, '1 recipe: 1 built, 0 failed, 0 not scripted (details in FixtureBuilder.log).\n' + NEXT + 'z.zip')

    def test_skipped_clause_only_when_present(self):
        text = self.scope['finish_message'](rows(ok=2, skipped_built=4), 'z.zip')
        self.assertTrue(text.startswith('6 recipes: 2 built, 0 failed, 0 not scripted, 4 already built in an earlier run (details in FixtureBuilder.log).\n'))
        self.assertNotIn('already built', self.scope['finish_message'](rows(ok=2), 'z.zip'))

    def test_unattended(self):
        with patch.dict(os.environ, {'FIXTURE_UNATTENDED': '1'}):
            self.assertTrue(self.scope['unattended']())

    def test_run_logs_the_finish_text_and_still_returns_results(self):
        import json, tempfile
        self.scope['DESIGNS'] = self.designs[:1]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            results = self.scope['run'](app, output)
            log = next(Path(output).glob('*/FixtureBuilder.log')).read_text().splitlines()
            lines = [json.loads(line)['Err.Description'] for line in log]
        self.assertIsInstance(results, list)
        self.assertTrue(any(l.startswith('1 recipe: ') and 'details in FixtureBuilder.log' in l and NEXT in l for l in lines), lines)


class FinishMessageVba(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.bas = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        cls.launcher = (DIST / 'FixtureLauncher.bas').read_text(encoding='utf-8')
        cls.main = re.search(r'Public Sub main\(\)(.*?)\nEnd Sub', cls.bas, re.S).group(1)

    def test_function_builds_the_exact_text(self):
        body = re.search(r'Private Function FinishMessage\(.*?\nEnd Function', self.bas, re.S).group(0)
        for piece in ('noun = "recipe"', '" built, "', '" failed, "', '" not scripted"',
                      '", " & CStr(alreadyBuilt) & " already built in an earlier run"', '" (details in FixtureBuilder.log)."',
                      '"Attach this file in the DM:"', 'If alreadyBuilt > 0 Then'):
            self.assertIn(piece, body)

    def test_success_path_uses_it_and_saves_it(self):
        self.assertIn('finishText = FinishMessage(', self.main)
        self.assertIn('AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")', self.main)   # the log never gets the Desktop path (2026.12.02.1)
        self.assertIn('SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastFinish", finishText', self.main)
        self.assertNotIn('Created " & root', self.main)

    def test_reveal_and_box_are_guarded(self):
        self.assertIn('Trim$(Environ$("FIXTURE_UNATTENDED")) = "1"', self.bas)
        tail = self.main[self.main.index('Cleanup:'):]
        self.assertIn('Not launched And Not IsUnattended()', tail)
        self.assertIn('explorer.exe /select,""" & sendPath & """"', tail)
        self.assertLess(tail.index('explorer.exe'), tail.index('MsgBox BoxText(finishText, sendPath)'))   # the text goes through the privacy scrub (2026.11.25.3), but for the path to attach (2026.12.02.1)
        self.assertIn('If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage)', tail)  # the error box is suppressed only when unattended

    def test_launched_by_is_read_and_cleared(self):
        self.assertIn('GetSetting("DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", "") = "launcher"', self.main)
        tail = self.main[self.main.index('Cleanup:'):]
        self.assertIn('SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LaunchedBy", ""', tail)

    def test_lint(self):
        self.assertEqual(bare_references(self.bas), [])

    def test_launcher_has_no_second_box_and_no_thread(self):
        self.assertNotIn('thread', self.launcher.lower())
        main = re.search(r'Public Sub main\(\)(.*?)\nEnd Sub', self.launcher, re.S).group(1)
        self.assertLess(main.index('"LaunchedBy", "launcher"'), main.index('RunBuilder('))
        self.assertLess(main.index('RunBuilder('), main.rindex('"LaunchedBy", ""'))
        finish = re.search(r'Private Sub FinishRun\(\)(.*?)\nEnd Sub', self.launcher, re.S).group(1)
        self.assertIn('"LastFinish"', finish)
        self.assertIn('RevealZip sendPath', finish)
        self.assertIn('"LastSend"', finish)
        self.assertIn('BoxText(finishText, sendPath)', finish)
        self.assertIn('explorer.exe /select,', self.launcher)
        self.assertIn('Discord direct message', self.launcher)

    def test_upload_stays_opt_in(self):
        self.assertIn('"UploadConsent", "no") = "yes"', self.launcher)


if __name__ == '__main__':
    unittest.main()
