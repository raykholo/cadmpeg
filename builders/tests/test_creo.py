"""Creo probe: generated as committed, parses as PowerShell, keeps the shared finish message and privacy rules."""
import re
import shutil
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))

import emit_creo  # noqa: E402

SCRIPT = (ROOT / 'dist' / 'creo' / 'probe_creo.ps1').read_text(encoding='utf-8')
PAGE = (ROOT / 'dist' / 'creo' / 'probe_creo.html').read_text(encoding='utf-8')


class CreoProbeTest(unittest.TestCase):
    def test_committed_probe_is_what_the_emitter_makes(self):
        self.assertEqual(SCRIPT, emit_creo.emit()[emit_creo.TARGET])
        self.assertEqual(PAGE, emit_creo.emit()[emit_creo.JS_TARGET])

    def test_creojs_page_runs_the_same_checks_and_ships_no_vendor_file(self):
        self.assertIn("const PROBE_VERSION = '%s'" % emit_creo.PROBE_VERSION, PAGE)
        self.assertIn('<script src="creojs.js"></script>', PAGE)
        self.assertFalse((ROOT / 'dist' / 'creo' / 'creojs.js').exists())
        for name in ('create_part', 'create_feature_call', 'save_part', 'export_step_part', 'assemble_component', 'erase_probe_models'):
            self.assertIn("'%s'" % name, PAGE)
        self.assertIn('%USERPROFILE%', PAGE)
        self.assertIn('send it to Dutchy in a Discord direct message', PAGE)

    def test_version_follows_the_shared_rule(self):
        self.assertIn("$PROBE_VERSION = '%s'" % emit_creo.PROBE_VERSION, SCRIPT)
        emit_creo.version_guard.check_version_date(emit_creo.PROBE_VERSION, emit_creo.LAST_PUBLISHED)

    def test_param_block_stays_first(self):
        code = [line for line in SCRIPT.splitlines() if line.strip() and not line.lstrip().startswith('#')]
        self.assertTrue(code[0].startswith('param('), code[0])

    def test_finish_message_names_counts_next_step_and_zip(self):
        self.assertIn('Creo probe: $Passed of $Total checks passed (details in probe.log).', SCRIPT)
        self.assertIn('Next: send this zip to Dutchy in a Discord direct message:', SCRIPT)

    def test_never_overwrites_a_run_folder_and_keeps_the_path_out_of_the_zip(self):
        self.assertIn("probe_creo-$PROBE_VERSION-$n", SCRIPT)
        self.assertIn("$_.Name -ne 'run.log'", SCRIPT)
        self.assertNotIn('Remove-Item', SCRIPT)
        self.assertNotRegex(SCRIPT, r'-Force\b(?!\s*\|\s*Out-Null)')

    def test_privacy_scrub_and_scan(self):
        for name in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME'):
            self.assertIn('$env:' + name, SCRIPT)
        self.assertIn('left out of the zip', SCRIPT)
        # Zip entries use forward slashes (Compress-Archive in 5.1 writes backslashes).
        self.assertIn('"CreoProbe-$label/" + $file.Name', SCRIPT)
        self.assertNotIn('Compress-Archive', SCRIPT)

    def test_own_session_only_and_no_option_file_writes(self):
        self.assertIn('-g:no_graphics -i:rpc_input', SCRIPT)
        self.assertNotRegex(SCRIPT, r'\.Connect\(')
        self.assertNotRegex(SCRIPT, r'config\.pro\b(?!`)', 'the script must not touch config.pro (only the docs mention it)')

    def test_no_join_path_on_a_drive_that_may_not_exist(self):
        for line in SCRIPT.splitlines():
            if 'Join-Path' in line:
                self.assertNotRegex(line, r"Join-Path \$(root|Pick|Common|dir)", line)

    @unittest.skipUnless(shutil.which('pwsh'), 'pwsh not installed')
    def test_powershell_parses_it(self):
        path = ROOT / 'dist' / 'creo' / 'probe_creo.ps1'
        command = ("$t=$null;$e=$null;[void][System.Management.Automation.Language.Parser]::ParseFile('%s',[ref]$t,[ref]$e);"
                   '$e | ForEach-Object { $_.Extent.StartLineNumber.ToString() + ": " + $_.Message }; exit $e.Count') % path
        result = subprocess.run(['pwsh', '-NoProfile', '-Command', command], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


if __name__ == '__main__':
    unittest.main()
