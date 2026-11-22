"""The Solid Edge repro-pair generator (builders/solidedge/repro): script and README only, no identity, no API names in text for cadmpeg."""
import pathlib
import re
import sys
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[2]
FOLDER = ROOT / 'builders' / 'solidedge' / 'repro'
sys.path.insert(0, str(ROOT / 'builders' / 'gen'))
import version_guard as vg  # noqa: E402

ISSUES = ['1863', '1865', '1866', '1867', '1868', '1869', '1870', '1871', '1872', '1873', '1874']
# Text that must never appear in anything published from this folder: home or profile paths, share paths, email addresses.
IDENTITY = [
    r'/var/home', r'/home/', r'/Users/', r'/mnt/', r'[A-Za-z]:\\Users\\(?!Public\b)[^\\\s]+', r'\\\\[A-Za-z0-9-]+\\',
    r'@[A-Za-z0-9-]+\.(com|org|net|io|xyz)\b',
]
# Solid Edge API, type-library, enum and constant names: allowed in the script's code, never in text meant for cadmpeg.
API_NAMES = [
    r'\b(?:ig|se)[A-Z][A-Za-z]{3,}\b', r'\.tlb\b', r'type[ -]?librar', r'\bSolidEdge\.[A-Za-z]', r'\bInterop\b', r'\bProgID\b',
    r'\b(?:ExtrudedProtrusions?|RevolvedProtrusions?|ExtrudedCutouts?|RefPlanes?|ProfileSets?|Profiles\.Add|Models\.Add|'
    r'AddFinite\w*|AddThroughAll|AddParallelByDistance|Circles2d|Lines2d|Relations2d|Holes2d|SaveAs|Documents\.Add)\b',
    r'\b(?:FeatureTopologyQueryTypeConstants|FeaturePropertyConstants|PatternOffsetTypeConstants|SheetMetalGlobalConstants|AddBodyTypeConstants)\b',
    r'\b0x[0-9A-Fa-f]{4,}\b',
]


def read(name):
    return (FOLDER / name).read_text(encoding='utf-8')


class SolidEdgeReproTests(unittest.TestCase):
    def test_folder_holds_the_script_and_readme_only(self):
        names = sorted(p.name for p in FOLDER.iterdir())
        self.assertEqual(names, ['README.md', 'build_repro.ps1'])

    def test_no_identity_in_published_files(self):
        for name in ('README.md', 'build_repro.ps1'):
            text = read(name)
            for pattern in IDENTITY:
                hit = re.search(pattern, text, re.IGNORECASE)
                self.assertIsNone(hit, '%s: identity-like text %r matches %s' % (name, hit and hit.group(0), pattern))

    def test_readme_has_no_api_names_and_the_licence_line(self):
        text = read('README.md')
        self.assertIn('Please use a licensed copy.', text)
        for pattern in API_NAMES:
            hit = re.search(pattern, text)
            self.assertIsNone(hit, 'README names the API: %r matches %s' % (hit and hit.group(0), pattern))
        self.assertIn('CC0', text)
        self.assertIn('never reuses', text)
        for issue in ISSUES:
            self.assertIn(issue, text)

    def test_readme_only_uses_markdown_the_portal_renders(self):
        # The portal's small renderer trims lines (no code fences) and reads _ and * as emphasis outside code spans.
        text = read('README.md')
        self.assertNotIn('```', text)
        outside = re.sub(r'`[^`]*`', '', text)
        self.assertNotRegex(outside, r'[_*]')

    def test_version_is_dated_today_or_earlier(self):
        match = re.search(r"^\$ReproVersion = '([0-9.]+)'$", read('build_repro.ps1'), re.M)
        self.assertIsNotNone(match)
        vg.check_version_date(match.group(1), match.group(1))

    def test_one_command_per_issue(self):
        script = read('build_repro.ps1')
        match = re.search(r"ValidateSet\(([^)]*)\)", script)
        self.assertIsNotNone(match)
        self.assertEqual(re.findall(r"'(\d+)'", match.group(1)), ISSUES)
        start = script.index('Select Case issue')
        run = script[start:script.index('End Select', start)]
        for issue in ISSUES:
            self.assertIn('Case "%s"' % issue, run)

    def test_issue_1869_sketches_are_consumed_by_a_feature(self):
        script = read('build_repro.ps1')
        # before: block of 40 x 30 mm extruded 10 mm; after: boss from a r5 circle at (12,7) on a plane at z=10, 5 mm high.
        self.assertIn('model=Block(doc,0,0.01)', script)
        circle = script[script.index('Private Sub CircleBoss'):script.index('Private Sub ExpectMm3')]
        self.assertIn('AddParallelByDistance(BasePlane(doc,"XY"),0.01,2)', circle)
        self.assertIn('Coordinate(p,0.012,0.007,0.01,0)', circle)
        self.assertIn('AddByCenterRadius', circle)
        self.assertIn(',0.005)', circle)
        self.assertIn('ExtrudedProtrusions.AddFinite(p,2,2,0.005)', circle)
        self.assertNotIn('TopCap', script)
        self.assertIn('ExpectMm3(doc,12000)', script)
        self.assertIn('ExpectMm3(doc,12000+Math.PI*25*5)', script)

    def test_strip_scan_and_reopen_are_built_in(self):
        script = read('build_repro.ps1')
        for needle in ('BlankIdentity', '[ReproPrivacy]::Strip(', '[ReproPrivacy]::Scan(', '[StepNeutral]::Clean(', '[ReproBuilder]::Verify(',
                       'final-identity-scan', 'Fail-Pair', 'USERNAME', 'COMPUTERNAME', 'RegisteredOwner', 'RegisteredOrganization', 'Win32_UserAccount', 'USERPROFILE'):
            self.assertIn(needle, script)

    def test_unreadable_data_block_is_zeroed_before_reopen_without_saving(self):
        script = read('build_repro.ps1')
        self.assertIn('"JVisibleData"', script)
        self.assertIn('Array.Clear(data, 0, data.Length)', script)  # same length, zeros
        self.assertNotIn('DestroyElement("JVisibleData")', script)  # removing it makes the file unopenable
        strip = script.index('[ReproPrivacy]::Strip(')
        zero = script.index('[ReproPrivacy]::BlankVisible(')
        reopen = script.index('[ReproBuilder]::Verify(')
        self.assertTrue(strip < zero < reopen)
        self.assertIn('data blocks zeroed', script)
        verify = script[script.index('Function Verify'):]
        verify = verify[:verify.index('End Function')]
        self.assertIn('doc.Close(False', verify)
        self.assertNotIn('.Save', verify)
        self.assertIn('512-byte data block', read('README.md'))

    def test_identity_terms_are_never_written_or_printed(self):
        script = read('build_repro.ps1')
        sinks = re.compile(r'Write-Host|Write-Output|Say |Set-Content|Add-Content|Out-File|ConvertTo-Json|Write-Error|throw')
        terms = re.compile(r'\$termText|\$identity|\$ordered|\$env:USERNAME|\$env:USERPROFILE|\$env:COMPUTERNAME|\$fullName|\$windowsKey')
        for number, line in enumerate(script.split('\n'), 1):
            if sinks.search(line) and terms.search(line):
                # The only allowed sink use is a count of terms, never a term.
                self.assertRegex(line, r'\.Count|Where-Object', 'line %d may write an identity term' % number)
        # Results and the log record the run folder NAME, never a path.
        self.assertIn("run_folder = $runName", script)
        for number, line in enumerate(script.split('\n'), 1):
            if re.search(r'Write-Host|\bSay\b', line):
                self.assertNotRegex(line, r'\$(parent|OutputFolder|logFile)\b|Join-Path|GetFullPath', 'line %d may print a path' % number)

    def test_new_folder_per_run_and_nothing_existing_is_removed(self):
        script = read('build_repro.ps1')
        self.assertIn("while (Test-Path -LiteralPath (Join-Path $parent $runName))", script)
        self.assertIn('Fresh output required', script)
        self.assertNotRegex(script, r'Remove-Item[^\n]*-Recurse')
        self.assertNotRegex(script, r'Directory\.Delete')

    def test_served_like_the_other_builder_downloads(self):
        web = (ROOT / 'portal' / 'src' / 'web.rs').read_text(encoding='utf-8')
        block = web[web.index('const BUILDER_SUBFOLDERS'):]
        block = block[:block.index('];')]
        for piece in ('"solidedge"', '"repro"', '"Solid Edge repro pairs for cadmpeg"', '&["build_repro.ps1"]'):
            self.assertIn(piece, block)
        self.assertIn('/builders/{app}/{file}/{leaf}', web)
        self.assertIn('async fn builder_folders_serve_their_guide_and_script_and_nothing_else', web)
        deploy = (ROOT / 'portal' / 'deploy' / 'deploy.sh').read_text(encoding='utf-8')
        sync_dist = deploy.index('"$repo/builders/dist/"')
        sync_repro = deploy.index('"$repo/builders/solidedge/repro/"')
        self.assertLess(sync_dist, sync_repro, 'the dist sync deletes, so the repro sync must come after it')
        smoke = (ROOT / 'portal' / 'deploy' / 'smoke-public.sh').read_text(encoding='utf-8')
        self.assertIn('/builders/solidedge/repro/build_repro.ps1', smoke)

    def test_grammar_gate_compiles_the_script(self):
        grammar = (ROOT / 'builders' / 'ci' / 'grammar.sh').read_text(encoding='utf-8')
        self.assertIn('builders/solidedge/repro/build_repro.ps1', grammar)


if __name__ == '__main__':
    unittest.main()


class StepPassTests(unittest.TestCase):
    def test_step_pass_waits_for_a_complete_file_and_reports_slug_reasons(self):
        src = (ROOT / 'builders/solidedge/repro/build_repro.ps1').read_text(encoding='utf-8')
        # The STEP pass waits for the trailer before cleaning, so a file Solid Edge is still writing isn't failed.
        wait = src.index("EndsWith('END-ISO-10303-21;')")
        self.assertLess(wait, src.index('[StepNeutral]::Clean('))
        self.assertIn("throw 'step-not-complete'", src)
        # StepNeutral's own errors are slugs, so Get-Reason (which hides any other message) reports them.
        import re
        start = src.index('class StepNeutral')
        body = src[start:src.index('\n}', start)]
        msgs = re.findall(r'throw new Exception\("([^"]+)"\)', body)
        self.assertTrue(msgs)
        for m in msgs:
            self.assertRegex(m, r'^[a-z][a-z0-9-]{2,40}$')
