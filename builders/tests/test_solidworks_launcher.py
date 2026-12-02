"""The SolidWorks launcher macro, latest.json manifest and the builder's LastZip setting."""
import hashlib
import json
from pathlib import Path
import re
import tempfile
import unittest

from builders.gen import core, generate
from builders.tests.test_solidworks_vba_lint import bare_references, functions, ASSIGN

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / 'dist' / 'solidworks'


def emitted():
    with tempfile.TemporaryDirectory(dir=None) as folder:
        generate.generate(Path(folder))
        return {name: (Path(folder) / 'solidworks' / name).read_bytes()
                for name in ('FixtureLauncher.bas', 'latest.json', 'FixtureBuilder.bas')}


class LauncherTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.fresh = emitted()
        cls.launcher = (DIST / 'FixtureLauncher.bas').read_text(encoding='utf-8')
        cls.builder = (DIST / 'FixtureBuilder.bas').read_bytes()
        cls.manifest = json.loads((DIST / 'latest.json').read_text(encoding='utf-8'))

    def test_dist_is_in_sync_with_the_generator(self):
        for name, data in self.fresh.items():
            self.assertEqual((DIST / name).read_bytes(), data, name + ' is stale; run python3 builders/gen/generate.py')

    def test_manifest_matches_the_emitted_builder(self):
        emit = core.load_emitter('solidworks')
        self.assertEqual(self.manifest['version'], emit.BUILDER_VERSION)
        self.assertEqual(self.manifest['sha256'], hashlib.sha256(self.builder).hexdigest())
        self.assertEqual(self.manifest['url'], 'https://fixtures.dutchmancad.xyz/builders/solidworks/FixtureBuilder.bas')
        self.assertEqual(set(self.manifest), {'version', 'sha256', 'url'})

    def test_launcher_downloads_and_verifies(self):
        text = self.launcher
        self.assertIn('Attribute VB_Name = "FixtureLauncher"', text)
        self.assertIn('Option Explicit', text)
        self.assertIn('https://fixtures.dutchmancad.xyz/builders/solidworks/latest.json', text)
        self.assertIn('System.Security.Cryptography.SHA256Managed', text)          # no PowerShell (2026.12.02.1): Windows' own COM objects
        # 2026.12.02.1: Windows' CryptoAPI first (SHA256Managed's COM class needs .NET 3.5, off on a fresh Windows 10/11).
        # CALG_SHA_256 must be the Long &H800C& (the Integer &H800C sign-extends to FFFF800C: NTE_BAD_ALGID, rog 2026-12-01),
        # and the AES provider is named.
        self.assertIn('CryptCreateHash(prov, &H800C&, 0, 0, h)', text)
        self.assertIn('Microsoft Enhanced RSA and AES Cryptographic Provider', text)
        self.assertLess(text.index('text = CryptoSha256(filePath)'), text.index('CreateObject("System.Security.Cryptography.SHA256Managed")'))
        self.assertIn('CreateObject("WinHttp.WinHttpRequest.5.1")', text)
        self.assertIn('http.Option(9) = 2048', text)                                 # TLS 1.2
        self.assertIn('no manifest, checksum not verified', text)
        self.assertIn('CHECKSUM MISMATCH', text)
        self.assertIn('Environ$("LOCALAPPDATA")', text)

    def test_launcher_loads_the_builder_by_its_module_name(self):
        name = re.search(r'Attribute VB_Name = "(\w+)"', self.builder.decode('utf-8')).group(1)
        self.assertIn('Private Const BUILDER_MODULE As String = "%s"' % name, self.launcher)
        for needle in ('host.VBE.ActiveVBProject', 'VBComponents.Import', 'VBComponents.Remove', 'host.Run BUILDER_MODULE & ".main"',
                       'RunMacro2', 'ManualFallback', 'File > Import File', 'Trust access to the VBA project object model'):
            self.assertIn(needle, self.launcher)

    def test_launcher_uploads_with_winhttp_to_builder_endpoint(self):
        text = self.launcher
        self.assertNotIn('curl.exe', text)
        self.assertIn('"Accept", "application/json"', text)
        self.assertIn('name=""bundle""', text)
        self.assertIn('multipart/form-data; boundary=', text)
        self.assertIn('LoadLink() & "/builder"', text)
        self.assertNotIn('/bulk', text)

    def test_settings_keys_and_log_masking(self):
        for key in ('OutputRoot', 'RunMode', 'UploadLink', 'UploadConsent', 'LastZip'):
            self.assertIn('"%s"' % key, self.launcher)
        self.assertIn('SETTINGS_APP As String = "DutchmanFixtures"', self.launcher)
        self.assertIn('SETTINGS_SECTION As String = "SolidWorksBuilder"', self.launcher)
        self.assertIn('Public Sub main()', self.launcher)
        self.assertIn('Public Sub settings()', self.launcher)
        self.assertIn('Public Sub upload()', self.launcher)
        self.assertIn('MaskTail', self.launcher)
        self.assertIn('Scrub(text)', self.launcher)  # every log line goes through the token scrubber
        self.assertIn('launcher.log', self.launcher)

    def test_the_builder_records_its_zip(self):
        text = self.builder.decode('utf-8')
        self.assertIn('If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"', text)
        self.assertLess(text.index('zipMade = MakeZip(folder)'), text.index('"LastZip"'))

    def test_launcher_passes_the_vba_lint(self):
        self.assertEqual(bare_references(self.launcher), [])
        names = set(functions(self.launcher))
        for name, (_, body) in functions(self.launcher).items():
            for target in ASSIGN.findall(body):
                self.assertFalse(target in names and target != name, '%s assigns to %s' % (name, target))

    def test_the_token_is_masked_in_the_launcher_logic(self):
        # Model the VBA MaskToken/MaskTail rule: all but the last four characters of the token are hidden.
        def mask_tail(s):
            return '*' * len(s) if len(s) <= 4 else '*' * (len(s) - 4) + s[-4:]
        link = 'https://fixtures.dutchmancad.xyz/v/abcdef123456'
        p = link.index('/v/')
        masked = link[:p + 3] + mask_tail(link[p + 3:])
        self.assertTrue(masked.endswith('3456'))
        self.assertNotIn('abcdef', masked)

    def test_upload_keeps_the_portal_json_on_refusal(self):
        # The /builder endpoint answers JSON on refusal too: the body is kept, and success is the HTTP status (201 new batch, 200 already recorded).
        body = re.search(r'Private Function PostFile\(.*?\nEnd Function', self.launcher, re.S).group(0)
        self.assertIn('receipt = OneLine(CStr(http.ResponseText))', body)
        self.assertIn('If http.Status = 200 Or http.Status = 201 Then', body)
        self.assertIn('/builder', self.launcher)

    def sub_body(self, name):
        m = re.search(r'Public Sub %s\(\)(.*?)\nEnd Sub' % name, self.launcher, re.S)
        return m.group(1)

    def test_main_never_asks_about_upload(self):
        body = self.sub_body('main')
        self.assertNotIn('InputBox', body)
        self.assertNotIn('MsgBox(', body)
        self.assertNotIn('ChooseUpload', body)
        self.assertNotIn('AskUpload', body)
        self.assertNotIn('vbYesNo', body)

    def test_upload_consent_defaults_to_no(self):
        self.assertNotIn('"UploadConsent", "")', self.launcher)
        self.assertIn('"UploadConsent", "no") = "yes"', self.launcher)
        self.assertIn('"UploadConsent", "no") & _', self.launcher)

    def test_settings_can_enable_disable_and_clear(self):
        self.assertIn('ChooseUpload', self.sub_body('settings'))
        m = re.search(r'Private Sub ChooseUpload\(\)(.*?)\nEnd Sub', self.launcher, re.S)
        body = m.group(1)
        self.assertIn('vbYesNo', body)
        self.assertIn('private portal link, which stays on this computer', body)
        self.assertIn('"UploadConsent", "yes"', body)
        self.assertIn('"UploadConsent", "no"', body)
        self.assertIn('"UploadLink", ""', body)  # clearing the stored link
        self.assertIn('"UploadLink", link', body)

    def test_manual_upload_explains_opt_in(self):
        body = self.sub_body('upload')
        self.assertIn('Len(LoadLink()) = 0', body)
        self.assertIn('run settings', body)

    def test_end_of_run_without_consent_is_friendly(self):
        m = re.search(r'Private Sub FinishRun\(\)(.*?)\nEnd Sub', self.launcher, re.S)
        body = m.group(1)
        self.assertIn('"UploadConsent", "no") = "yes" And Len(LoadLink()) > 0', body)
        else_part = body.split('Else', 1)[1]
        self.assertIn('zipPath', else_part)
        self.assertIn('Attach this file in the DM:', else_part)
        self.assertIn('"LastSend"', else_part)
        self.assertIn('LastFinish', else_part)
        self.assertIn('vbInformation', else_part)
        for bad in ('vbExclamation', 'fail', 'error', 'fallback', 'did not work', 'could not'):
            self.assertNotIn(bad, else_part.lower() if bad.islower() else else_part)


if __name__ == '__main__':
    unittest.main()
