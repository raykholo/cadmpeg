"""Creo: the probes and the kit (fixture list, Creo.JS parent builder, recipes file, pack script) as generated,
parsed, and the parent's logic run under Node against a recording stand-in for Creo.JS."""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))

import core  # noqa: E402
import emit_creo  # noqa: E402

DIST = ROOT / 'dist' / 'creo'
SCRIPT = (DIST / 'probe_creo.ps1').read_text(encoding='utf-8')
PAGE = (DIST / 'probe_creo.html').read_text(encoding='utf-8')
BUILDER = (DIST / 'build_creo.html').read_text(encoding='utf-8')
PACK = (DIST / 'pack_creo.ps1').read_text(encoding='utf-8')
KIT = json.loads((DIST / 'creo_fixtures.json').read_text(encoding='utf-8'))
DESIGNS = {d['id']: d for d in KIT['designs']}
NODE = shutil.which('node')
PWSH = shutil.which('pwsh')


def creojs_blocks(page):
    return re.findall(r'<script type="text/creojs" id="[^"]+">([\s\S]*?)</script>', page)


class CreoProbeTest(unittest.TestCase):
    def test_committed_files_are_what_the_emitter_makes(self):
        out = emit_creo.emit()
        for relative, text in out.items():
            self.assertEqual((ROOT.parent / relative).read_text(encoding='utf-8'), text, relative)
        self.assertEqual(sorted(p.name for p in DIST.iterdir()),
                         sorted([Path(r).name for r in out] + ['README.md']))

    def test_versions_follow_the_shared_rule(self):
        self.assertIn("$PROBE_VERSION = '%s'" % emit_creo.PROBE_VERSION, SCRIPT)
        self.assertIn("var BUILDER_VERSION = '%s'" % emit_creo.BUILDER_VERSION, BUILDER)
        emit_creo.version_guard.check_version_date(emit_creo.PROBE_VERSION, emit_creo.PROBE_LAST_PUBLISHED)
        emit_creo.version_guard.check_version_date(emit_creo.BUILDER_VERSION, emit_creo.LAST_PUBLISHED)

    def test_param_block_stays_first(self):
        for text in (SCRIPT, PACK):
            code = [line for line in text.splitlines() if line.strip() and not line.lstrip().startswith('#')]
            self.assertTrue(code[0].startswith('param('), code[0])

    def test_probe_finish_message_names_counts_next_step_and_zip(self):
        self.assertIn('Creo probe: $Passed of $Total checks passed (details in probe.log).', SCRIPT)
        self.assertIn('Next: send this zip to Dutchy in a Discord direct message:', SCRIPT)

    def test_probe_never_overwrites_a_run_folder_and_keeps_the_path_out_of_the_zip(self):
        self.assertIn("probe_creo-$PROBE_VERSION-$n", SCRIPT)
        self.assertIn("$_.Name -ne 'run.log'", SCRIPT)
        # The one delete is the half-written zip this run just made, when packing fails; nothing else is removed.
        for text, var in ((SCRIPT, '$ZipPath'), (PACK, '$zipPath')):
            self.assertEqual(re.findall(r'Remove-Item[^\n]*', text), ['Remove-Item -LiteralPath %s -Force -ErrorAction SilentlyContinue' % var])
            self.assertNotIn('Compress-Archive', text)

    def test_probe_privacy_scrub_and_scan(self):
        for name in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME'):
            self.assertIn('$env:' + name, SCRIPT)
            self.assertIn('$env:' + name, PACK)
        self.assertIn('left out of the zip', SCRIPT)
        self.assertIn('left out of the zip', PACK)
        self.assertIn('"CreoProbe-$label/" + $file.Name', SCRIPT)

    def test_probe_starts_its_own_session_only(self):
        self.assertIn('-g:no_graphics -i:rpc_input', SCRIPT)
        self.assertNotRegex(SCRIPT, r'\.Connect\(')

    def test_no_join_path_on_a_drive_that_may_not_exist(self):
        for text in (SCRIPT, PACK):
            for line in text.splitlines():
                if 'Join-Path' in line:
                    self.assertNotRegex(line, r"Join-Path \$(root|Pick|Common|dir|Folder)", line)

    def test_creojs_probe_runs_the_same_checks_and_ships_no_vendor_file(self):
        self.assertIn("const PROBE_VERSION = '%s'" % emit_creo.PROBE_VERSION, PAGE)
        for page in (PAGE, BUILDER):
            self.assertIn('<script src="creojs.js"></script>', page)
        self.assertFalse((DIST / 'creojs.js').exists())
        for name in ('create_part', 'create_feature_call', 'save_part', 'export_step_part', 'assemble_component', 'erase_probe_models'):
            self.assertIn("'%s'" % name, PAGE)
        self.assertIn('%USERPROFILE%', PAGE)


class CreoKitTest(unittest.TestCase):
    def test_the_common_set_is_the_one_alibre_and_solid_edge_share(self):
        alibre = {d['id']: d['ops'] for d in core.iter_recipes(core.load_spec('alibre'))}
        solidedge = {d['id']: d['ops'] for d in core.iter_recipes(core.load_spec('solidedge'))}
        # The P, S and A01-A10 designs are written the same way in both specs. The A11-A26 assemblies (booklet v1.80) are
        # written per program (each builder states its joints, limits and subassembly files in its own API's terms), so
        # they are not compared; Creo's list follows the Alibre spec.
        def shared(i):
            return i in alibre and not (i[0] == 'A' and int(i[1:3]) >= 11)
        common = {i: ops for i, ops in solidedge.items() if shared(i)}
        alibre_common = {i: ops for i, ops in alibre.items() if i in solidedge and shared(i)}
        self.assertEqual(alibre_common, common, 'the Alibre and Solid Edge specs no longer agree on the common P, S and A set')
        self.assertEqual(list(DESIGNS), list(alibre))
        self.assertEqual(len(DESIGNS), 141)
        self.assertEqual({i[0] for i in DESIGNS}, {'P', 'S', 'A'})

    def test_each_design_has_what_a_contributor_needs(self):
        for i, d in DESIGNS.items():
            self.assertEqual(d['file'], i.lower() + ('.asm' if i[0] == 'A' else '.prt'))
            self.assertEqual(d['step'], i.lower() + '.step')
            self.assertEqual(d['template'], emit_creo.TEMPLATES[d['kind']])
            self.assertTrue(d['steps'].strip(), i)
            self.assertTrue(d['ops'], i)
            if i[0] == 'A':
                self.assertTrue(d['uses'], i)
        self.assertEqual(DESIGNS['P01a']['expect']['volume'], 6000)
        self.assertGreaterEqual(len(KIT['creo_tools']), 15)
        self.assertIn('mmns_part_solid_abs', KIT['how'])

    def test_single_changes(self):
        self.assertEqual(DESIGNS['P01b']['single_change'], {'op': 1, 'op_type': 'extrude', 'path': 'distance', 'from': 10, 'to': 12})
        self.assertEqual(DESIGNS['P01b']['twin_of'], 'P01a')
        self.assertNotIn('single_change', DESIGNS['P01a'])
        self.assertNotIn('single_change', DESIGNS['P03a'])   # P03a adds a hole to P01a
        self.assertEqual(sum('single_change' in d for d in DESIGNS.values()), 20)
        self.assertIsNone(emit_creo.single_change([{'a': 1, 'b': 2}], [{'a': 2, 'b': 3}]))
        self.assertIsNone(emit_creo.single_change([{'t': 'x'}], [{'t': 'y'}]))

    def test_recipes_file_has_one_entry_per_design(self):
        text = (DIST / 'creo_recipes.creojs').read_text(encoding='utf-8')
        for i in DESIGNS:
            self.assertEqual(len(re.findall(r'^  // %s: \(ctx\)' % i, text, re.M)), 1, i)
        self.assertIn('var RECIPES = {', text)
        self.assertIn('never paste PTC sample code', text)

    def test_builder_carries_the_kit_and_the_shared_finish_message(self):
        blocks = creojs_blocks(BUILDER)
        self.assertEqual(len(blocks), 1)
        literal = re.search(r'^var KIT = (.*);$', blocks[0], re.M).group(1)
        self.assertEqual(json.loads(literal.replace('<\\/', '</')), KIT)
        self.assertIn("' recipe' + (rows.length === 1 ? '' : 's') + ': '", BUILDER)
        self.assertIn("' not scripted (details in FixtureBuilder.log).\\n'", BUILDER)
        self.assertIn('<script type="text/creojs" src="creo_recipes.creojs"></script>', BUILDER)
        self.assertIn("'MODELED_BY'", BUILDER)

    def test_pack_finish_message_is_the_shared_one(self):
        self.assertIn('recipe$plural`: $built built, $failed failed, $skipped not scripted (details in FixtureBuilder.log).'
                      '`nNext: send this zip to Dutchy in a Discord direct message:`n$shown', PACK)
        self.assertIn('"$label/$name"', PACK)

    def test_kit_guide_is_the_docs_page_and_carries_both_prompts(self):
        kit = (DIST / 'KIT.md').read_text(encoding='utf-8')
        self.assertEqual(kit, (ROOT / 'docs' / 'creo-kit.md').read_text(encoding='utf-8'))
        self.assertIn('**1. Script the designs in Creo.JS**', kit)
        self.assertIn('**2. Make the designs by hand, with the builder as the checker**', kit)
        self.assertIn('CC0', kit)
        self.assertIn('no PTC sample code', kit)


class CreoPrivacyTest(unittest.TestCase):
    """The shared privacy block (creo_privacy.ps1) in the probe and the pack script. No PowerShell runs here, so its
    patterns are checked with Python's re (same syntax for what they use) and its wiring is checked as text."""
    BLOCK = (ROOT / 'gen' / 'creo_privacy.ps1').read_text(encoding='utf-8')

    def pattern(self):
        # $PersonalPattern = $ProfilePattern + '|OneDrive|' + $HomePattern, as in the block.
        self.assertIn("$PersonalPattern = $ProfilePattern + '|OneDrive|' + $HomePattern", self.BLOCK)
        return re.compile(self.ps_value('ProfilePattern') + '|OneDrive|' + self.ps_value('HomePattern'), re.I)

    def test_both_scripts_carry_the_same_block_once(self):
        for name in ('probe_creo.ps1', 'pack_creo.ps1'):
            text = (DIST / name).read_text(encoding='utf-8')
            self.assertEqual(text.count(self.BLOCK.strip()), 1, name)
            self.assertNotIn('@@CREO_PRIVACY@@', text)
            for fn in ('function Personal(', 'function Scrub(', 'function Leaks(', 'function Inflate(', 'DeflateStream'):
                self.assertIn(fn, text)

    def test_the_path_pattern_finds_a_person_and_spares_public(self):
        p = self.pattern()
        for hit in ('C:\\Users\\alice\\Documents', 'C:\\\\Users\\\\alice\\\\x', 'D:\\OneDrive - Acme\\x', '/home/alice/x', '/Users/alice/x', 'C:/Users/alice/x',
                    'C:\\Users\\JOSEPE~1\\x', 'saved in C:\\Users\\ray.'):
            self.assertTrue(p.search(hit), hit)
        for miss in ('/Users/Shared/fixtures/x', 'C:\\Users\\Default\\x', 'C:\\Users\\Public\\FixtureOut\\creo-1', 'C:\\\\Users\\\\Public\\\\FixtureOut', 'D:\\fixtures\\creo-1', 'p01a.prt'):
            self.assertFalse(p.search(miss), miss)

    def ps_value(self, name):
        return re.search(r"^\$%s = '((?:[^']|'')+)'$" % name, self.BLOCK, re.M).group(1)

    def test_scrub_patterns_replace_the_whole_profile_folder(self):
        profile = re.compile(self.ps_value('ProfilePattern'), re.I)
        for text, want in (('C:\\Users\\Alice Smith\\x.prt', '%USERPROFILE%\\x.prt'),
                           ('C:\\Users\\JOSEPE~1\\x', '%USERPROFILE%\\x'),
                           ('saved in C:\\Users\\ray.', 'saved in %USERPROFILE%'),
                           ('"C:\\\\Users\\\\ray\\\\x"', '"%USERPROFILE%\\\\x"'),
                           ('C:\\Users\\Public\\FixtureOut', 'C:\\Users\\Public\\FixtureOut')):
            self.assertEqual(profile.sub('%USERPROFILE%', text), want, text)

    def test_names_count_as_guarded_words(self):
        # WordPattern: (?<![\p{L}\p{N}]) + name + (?![\p{L}\p{N}]), for 3+ letters that are not common words; used for the
        # user name, the profile folder's own name, the PC name, the domain and the logon server. Mirrored with Python's re.
        self.assertIn("return '(?<![\\p{L}\\p{N}])' + [regex]::Escape($w) + '(?![\\p{L}\\p{N}])'", self.BLOCK)
        self.assertIn("if ($w.Length -lt 3 -or $CommonNames -contains $w.ToLower()) { return $null }", self.BLOCK)
        for needle in ('@($env:USERNAME, ', '@($profileLeaf, ', '@($env:COMPUTERNAME, ', '@($env:USERDOMAIN, ', '@($env:LOGONSERVER, '):
            self.assertIn(needle, self.BLOCK)
        self.assertIn('[IO.Path]::GetFileName($env:USERPROFILE', self.BLOCK)
        for word in ("'admin'", "'user'", "'owner'", "'public'", "'work'", "'workgroup'"):
            self.assertIn(word, self.BLOCK)
        def word(w):
            return re.compile(r'(?<![^\W_])' + re.escape(w.strip('\\/ ')) + r'(?![^\W_])', re.I)
        for w, hit in (('ray', 'D:\\ray-work\\x'), ('ray', '/Volumes/ray-ssd/x'), ('jsmith.ACME', 'E:\\jsmith.ACME\\x'),
                       ('DESKTOP-7Q2', 'saved on DESKTOP-7Q2.'), ('\\\\DC01', 'logon DC01 ok')):
            self.assertTrue(word(w).search(hit), (w, hit))
        for w, miss in (('ray', 'D:\\array\\x'), ('ray', 'D:\\x-ray2\\y'), ('DC01', 'DC012')):
            self.assertFalse(word(w).search(miss), (w, miss))
        for pattern_use in ('foreach ($pattern in $Words.Keys) { if ([regex]::IsMatch($path, $pattern',
                            'foreach ($pattern in $Words.Keys) { $s = [regex]::Replace($s, $pattern, $Words[$pattern]',
                            'foreach ($pattern in $Words.Keys) { if ([regex]::IsMatch($text, $pattern'):
            self.assertIn(pattern_use, self.BLOCK)

    def test_personal_folders_include_onedrive_and_redirected_documents(self):
        for needle in ('$env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer', '$env:HOMESHARE',
                       "[Environment]::GetFolderPath('MyDocuments')", "[Environment]::GetFolderPath('Desktop')",
                       'foreach ($folder in $PersonalFolders) { if ($path.StartsWith($folder'):
            self.assertIn(needle, self.BLOCK)

    def test_scrub_takes_the_whole_path_tail_and_keeps_json_valid(self):
        tail = self.ps_value('Tail').replace("''", "'")
        profile = re.compile(self.ps_value('ProfilePattern') + tail, re.I)
        for text in ('C:\\Users\\bob\\Dropbox (Acme Corp)\\x.prt', 'C:\\Users\\John Smith\\Desktop\\x.prt',
                     'D:\\Users\\jsmith.ACME\\OneDrive - Acme Corp\\y'):
            out = profile.sub('%USERPROFILE%', text)
            self.assertEqual(out, '%USERPROFILE%', text)
        doc = json.dumps({'error': 'cannot open C:\\Users\\bob\\Acme Corp\\a "q" b', 'n': 1})
        cleaned = json.loads(profile.sub('%USERPROFILE%', doc))
        self.assertNotIn('Acme', cleaned['error'])
        self.assertEqual(cleaned['n'], 1)
        self.assertIn("$s = [regex]::Replace($s, '\\\\\\\\+[A-Za-z0-9._$-]{2,}[\\\\/]' + $Tail, '%SHARE%')", self.BLOCK)
        share = re.compile(r'\\\\+[A-Za-z0-9._$-]{2,}[\\/]' + tail)
        for text in ('opened \\\\fs01\\Acme Projects\\My Part.x', 'opened \\\\fs01\\Acme Projects\\x. next'):
            self.assertEqual(share.sub('%SHARE%', text), 'opened %SHARE%', text)
        for text in ('C:\\Users\\bob\\Dropbox (Acme Corp). next', 'C:\\Users\\bob\\My Part.x', '\\Users\\bob\\a b'):
            self.assertEqual(profile.sub('%USERPROFILE%', 'x ' + text), 'x %USERPROFILE%', text)
        for exempt, kept in (('C:\\Users\\Public\\x', True), ('C:\\Users\\Public.acme\\x', False), ('C:\\Users\\Shared.bob\\x', False)):
            self.assertEqual(profile.sub('%USERPROFILE%', exempt) == exempt, kept, exempt)

    def test_a_failed_pack_or_probe_leaves_no_half_written_zip(self):
        for name, var in (('pack_creo.ps1', '$zipPath'), ('probe_creo.ps1', '$ZipPath')):
            text = (DIST / name).read_text(encoding='utf-8')
            self.assertIn('Remove-Item -LiteralPath %s -Force -ErrorAction SilentlyContinue\n    throw' % var, text)

    def test_scanning_fails_closed_and_errors_print_scrubbed(self):
        # A file that cannot be read or scanned counts as leaking (it is left out); the pack leaves every unlisted file
        # in the folder out of the zip, which holds only listed design files plus the scrubbed results.json and log.
        pack = (DIST / 'pack_creo.ps1').read_text(encoding='utf-8')
        self.assertEqual(pack.count('CreateEntryFromFile('), 0)
        self.assertIn('if (LeaksBytes $bytes) { $leaked += $file } else { $mine[$file] = $bytes }', pack)
        self.assertIn('foreach ($name in $entries.Keys)', pack)
        self.assertNotIn('Get-ChildItem -LiteralPath $Folder -File |', pack.split('function Newest')[0])
        for name in ('probe_creo.ps1', 'pack_creo.ps1'):
            text = (DIST / name).read_text(encoding='utf-8')
            trap = text.index("Write-Host ('Stopped: ' + (Scrub ([string]$_.Exception.Message)))")
            # The trap and the block come before anything that can fail: the version check, folders, Creo.
            self.assertLess(text.index('function Scrub('), text.index("if ($PSVersionTable.PSEdition -eq 'Core')"))
            self.assertLess(trap, text.index("if ($PSVersionTable.PSEdition -eq 'Core')"))

    def hit_bytes(self, data, words=()):
        """Python mirror of HitBytes: the block's patterns over Latin-1, UTF-8, a legacy code page and UTF-16 at both
        alignments (PowerShell does not run here, so this checks the patterns and the decodings it relies on)."""
        self.assertIn('[Text.Encoding]::UTF8, [Text.Encoding]::Default', self.BLOCK)
        self.assertIn('Unicode.GetString($bytes, 1,', self.BLOCK)
        pattern = self.pattern()
        views = [data.decode('latin-1'), data.decode('utf-8', 'replace'), data.decode('cp1251', 'replace'),
                 data[:len(data) // 2 * 2].decode('utf-16-le', 'replace'), data[1:][:(len(data) - 1) // 2 * 2].decode('utf-16-le', 'replace')]
        return any(pattern.search(v) or any(re.search(r'(?<![^\W_])' + re.escape(w) + r'(?![^\W_])', v, re.I) for w in words) for v in views)

    def test_a_utf16_path_at_an_odd_offset_is_found_raw_and_inflated(self):
        import zlib
        for path in ('C:\\Users\\alice\\fixtures\\p01a.prt', '\\Users\\alice\\x', '/Users/alice/x'):
            wide = path.encode('utf-16-le')
            for raw in (b'\x00' + wide, b'abc' + wide, b'\x07\x00' + wide):
                self.assertTrue(self.hit_bytes(raw), (path, raw[:3]))
                # Inside a zlib stream: ScanBytes inflates it and runs the same HitBytes on the result.
                stream = zlib.compress(raw)
                self.assertTrue(self.hit_bytes(zlib.decompressobj().decompress(stream)), path)
        self.assertFalse(self.hit_bytes(b'\x00' + 'C:\\Users\\Public\\FixtureOut\\p01a.prt'.encode('utf-16-le')))
        self.assertFalse(self.hit_bytes(b'\x00' + '/Users/Shared/x'.encode('utf-16-le')))

    def test_non_latin_names_are_found_in_utf8_utf16_and_the_ansi_code_page(self):
        name = '\u0418\u0432\u0430\u043d'  # a Cyrillic user name
        for data in (('D:\\%s-work\\x' % name).encode('utf-8'), ('D:\\%s-work\\x' % name).encode('cp1251'),
                     b'\x00' + ('D:\\%s-work\\x' % name).encode('utf-16-le'), ('C:\\Users\\%s\\x' % name).encode('utf-8')):
            self.assertTrue(self.hit_bytes(data, words=(name,)), data)
        self.assertFalse(self.hit_bytes('D:\\\u0418\u0432\u0430\u043d\u043e\u0432\u043a\u0430\\x'.encode('utf-8'), words=(name,)))

    def test_a_scan_cap_counts_as_a_hit(self):
        self.assertIn("if ($out.Length -ge 64MB) { $capped = $true; break }", self.BLOCK)
        self.assertIn("if ($capped) { throw", self.BLOCK)
        self.assertIn('try { return (ScanBytes ([IO.File]::ReadAllBytes($path))) } catch { return $true }', self.BLOCK)
        self.assertIn('try { return (ScanBytes $bytes) } catch { return $true }', self.BLOCK)

    def test_step_header_carries_only_the_bare_file_name(self):
        def ps(name):
            return re.search(r"^    \$%s = (.+)$" % name, self.BLOCK, re.M).group(1)
        q = "'(?:[^']|'')*'"
        self.assertEqual(ps('q'), '"%s"' % q)
        lst = r'\(\s*(?:' + q + r'\s*(?:,\s*' + q + r'\s*)*)?\)'
        self.assertEqual(ps('list'), "'\\(\\s*(?:' + $q + '\\s*(?:,\\s*' + $q + '\\s*)*)?\\)'")
        pattern = (r'FILE_NAME\s*\(\s*' + q + r'\s*,\s*(' + q + r')\s*,\s*' + lst + r'\s*,\s*' + lst + r'\s*,\s*(' + q +
                   r')\s*,\s*(' + q + r')\s*,\s*' + q + r'\s*\)')
        self.assertIn("$pattern = 'FILE_NAME\\s*\\(\\s*' + $q + '\\s*,\\s*(' + $q + ')\\s*,\\s*' + $list + '\\s*,\\s*' + $list +"
                      " '\\s*,\\s*(' + $q + ')\\s*,\\s*(' + $q + ')\\s*,\\s*' + $q + '\\s*\\)'", self.BLOCK)
        header = ("HEADER;\nFILE_DESCRIPTION((''),'2;1');\nFILE_NAME('D:\\Acme Corp\\fixtures\\P01A.stp','2026-11-25T10:00:00',"
                  "('alice'),('Acme Corp'),\n'PTC Creo STEP', 'Creo Parametric 10.0', 'alice''s licence');\nENDSEC;")
        out = re.sub(pattern, lambda m: "FILE_NAME('p01a.step',%s,('Fixture Builder'),(''),%s,%s,'')" % m.groups(), header, flags=re.I)
        self.assertIn("FILE_NAME('p01a.step','2026-11-25T10:00:00',('Fixture Builder'),(''),'PTC Creo STEP','Creo Parametric 10.0','')", out)
        self.assertNotRegex(out, 'alice|Acme')
        pack = (DIST / 'pack_creo.ps1').read_text(encoding='utf-8')
        self.assertIn("if ($file -like '*.step') { $bytes = CleanStep $bytes $file }", pack)

    def test_compressed_streams_are_inflated(self):
        # zlib, gzip and zip entries: the three headers StreamStart knows, and the inflated text is scanned.
        self.assertIn('0x78', self.BLOCK)
        self.assertIn('0x1F -and $b1 -eq 0x8B', self.BLOCK)
        self.assertIn('$bytes[$i + 2] -eq 3 -and $bytes[$i + 3] -eq 4', self.BLOCK)
        self.assertIn('if ($null -ne $inner -and (HitBytes $inner)) { return $true }', self.BLOCK)
        self.assertIn('Unicode.GetString($bytes, 1,', self.BLOCK)

    def test_output_folders_are_public_and_a_personal_one_is_refused(self):
        probe = (DIST / 'probe_creo.ps1').read_text(encoding='utf-8')
        self.assertIn("'FixtureOut', 'CreoProbe'", probe)
        self.assertNotIn("Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'CreoProbe'", probe)
        self.assertLess(probe.index('function Personal('), probe.index('if (Personal $OutputFolder)'))
        self.assertLess(probe.index('if (Personal $OutputFolder)'), probe.index('New-Item -ItemType Directory'))
        pack = (DIST / 'pack_creo.ps1').read_text(encoding='utf-8')
        self.assertIn('if (Personal $Folder)', pack)
        # A leaking design is failed in the zipped results.json; results.json and the log go in scrubbed.
        self.assertIn("$row.status = 'failed'", pack)
        self.assertIn("$clean = Scrub $texts[$name]", pack)
        page = (DIST / 'probe_creo.html').read_text(encoding='utf-8')
        self.assertIn('working_folder_public', page)

    def test_probe_page_scrub_handles_escaped_paths(self):
        if not NODE:
            self.skipTest('node not installed')
        page = (DIST / 'probe_creo.html').read_text(encoding='utf-8')
        line = re.search(r'const scrub = \(text\) => String\(text\)[\s\S]*?;\n', page).group(0)
        js = line + "console.log(JSON.stringify([scrub(JSON.stringify('C:\\\\Users\\\\alice\\\\x')), scrub('C:\\\\Users\\\\Public\\\\F'), scrub('D:\\\\OneDrive - Acme\\\\y'), scrub('C:\\\\Users\\\\Alice Smith\\\\z'), scrub('/Users/Shared/q')]));"
        done = subprocess.run([NODE, '-e', js], capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stderr)
        escaped, public, onedrive, spaced, shared = json.loads(done.stdout)
        self.assertNotIn('Smith', spaced)
        self.assertEqual(shared, '/Users/Shared/q')
        self.assertNotIn('alice', escaped)
        self.assertEqual(public, 'C:\\Users\\Public\\F')
        self.assertNotIn('Acme', onedrive)


@unittest.skipUnless(NODE, 'node not installed')
class CreoBuilderLogicTest(unittest.TestCase):
    """build_creo.html's parent under Node, with a recording stand-in for Creo.JS (builders/mock/creo_js.js)."""

    def run_builder(self, scenario):
        with tempfile.TemporaryDirectory(prefix='creo-js-', dir=os.environ.get('TMPDIR')) as folder:
            path = Path(folder) / 'scenario.json'
            path.write_text(json.dumps(scenario), encoding='utf-8')
            done = subprocess.run([NODE, str(ROOT / 'mock' / 'creo_js.js'), str(DIST / 'build_creo.html'), str(path)],
                                  capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stderr)
        out = json.loads(done.stdout)
        out['rows'] = {r['id']: r for r in json.loads(out['result']['results'])}
        return out

    def test_hand_made_base_is_opened_checked_and_its_twin_made_by_the_parent(self):
        out = self.run_builder({'options': {'only': 'P01a P01b P02a A01a', 'version': '10.0.3.0'}, 'hand': {'p01a.prt': {'dims': [20, 30, 10]}}})
        rows = out['rows']
        self.assertEqual(list(rows), ['P01a', 'P01b', 'P02a', 'A01a'])
        self.assertEqual((rows['P01a']['status'], rows['P01a']['made']), ('ok', 'opened'))
        self.assertEqual((rows['P01b']['status'], rows['P01b']['made']), ('ok', 'twin of P01a'))
        self.assertEqual(rows['P01b']['measured']['volume'], 7200)
        self.assertEqual(rows['P01b']['files'], ['p01b.prt', 'p01b.step'])
        self.assertEqual(rows['P02a']['status'], 'not_scripted')
        self.assertIn('write P02a in creo_recipes.creojs', rows['P02a']['error'])
        self.assertEqual(rows['A01a']['version'], '10.0.3.0')
        self.assertIn(['ExportIntf3D', 'p01b.prt', 'p01b', 'EXPORT_STEP'], out['calls'])
        # Personal parameters are blank by the time each file is saved.
        saves = [c for c in out['calls'] if c[0] == 'Save']
        self.assertEqual(saves, [['Save', 'p01a.prt', '{"s":""}'], ['Save', 'p01b.prt', '{"s":""}']])
        self.assertIn('2 built, 0 failed, 2 not scripted (details in FixtureBuilder.log).', out['result']['finish'])
        self.assertTrue(out['result']['saved'])
        self.assertEqual(json.loads(out['files']['results.json']), json.loads(out['result']['results']))
        for line in out['files']['FixtureBuilder.log'].splitlines():
            self.assertRegex(line, r'^\S+ builder=%s recipe=\S+ step=' % re.escape(emit_creo.BUILDER_VERSION))

    def test_a_part_off_the_answer_key_fails_and_is_not_saved(self):
        out = self.run_builder({'options': {'only': 'P01a P01b'}, 'hand': {'p01a.prt': {'dims': [20, 30, 11]}}})
        row = out['rows']['P01a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('volume 6600.000 mm3, expected 6000', row['error'])
        self.assertIn('bounding box max z 11.000, expected 10', row['error'])
        self.assertFalse([c for c in out['calls'] if c[0] == 'Save'])
        self.assertEqual(out['rows']['P01b']['status'], 'not_scripted')

    def test_a_contributor_function_runs_and_its_reason_is_kept(self):
        recipes = ("var RECIPES = { P01a: (ctx) => ctx.fromTemplate('template_block.prt', [[10, 10]]),"
                   " P02a: (ctx) => ctx.notScripted('Creo.JS has no revolve call'),"
                   " P03a: (ctx) => { throw new Error('C:\\\\Users\\\\someone\\\\x\\\\boom'); } };")
        out = self.run_builder({'options': {'only': 'P01a P02a P03a'}, 'recipes': recipes,
                                'hand': {'template_block.prt': {'dims': [20, 30, 10]}}})
        rows = out['rows']
        self.assertEqual((rows['P01a']['status'], rows['P01a']['made']), ('ok', 'scripted'))
        self.assertEqual(rows['P02a']['error'], 'Creo.JS has no revolve call')
        self.assertEqual(rows['P03a']['status'], 'failed')
        self.assertNotIn('someone', rows['P03a']['error'])
        # A personal path goes whole, its tail included (the lead's rule), so the placeholder is all that is left.
        self.assertIn('%USERPROFILE%', rows['P03a']['error'])

    def test_a_twin_whose_number_matches_several_dimensions_is_refused(self):
        # A base whose extrude depth equals another of its dimensions: the parent will not guess which one to change.
        recipes = "var RECIPES = { P01a: (ctx) => ctx.copyAs(ctx.open('odd.prt')) };"
        out = self.run_builder({'options': {'only': 'P01a P01b', 'useExisting': False}, 'recipes': recipes,
                                'hand': {'odd.prt': {'dims': [20, 30, 10, 10, 0]}}})
        self.assertEqual(out['rows']['P01a']['status'], 'ok')
        row = out['rows']['P01b']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('expected exactly one dimension of 10 to change to 12, found 2', row['error'])


    def test_a_working_directory_that_names_the_person_is_refused(self):
        for cwd in ('C:\\Users\\alice\\Documents\\creo\\', 'D:\\OneDrive - Acme\\fixtures\\', '\\\\server\\share\\x\\'):
            out = self.run_builder({'cwd': cwd, 'options': {'only': 'P01a'}, 'hand': {'p01a.prt': {'dims': [20, 30, 10]}}})
            self.assertTrue(out['result']['finish'].startswith('Not started: '), cwd)
            self.assertIn('C:\\Users\\Public\\FixtureOut\\creo-1', out['result']['finish'])
            self.assertNotIn('alice', json.dumps(out['result']))
            self.assertEqual([c for c in out['calls'] if c[0] in ('RetrieveModel', 'Save')], [])
            self.assertEqual(out['files'], {})
        for cwd in ('C:\\Users\\Public\\FixtureOut\\creo-1\\', 'D:\\fixtures\\creo-1\\'):
            out = self.run_builder({'cwd': cwd, 'options': {'only': 'P01a'}, 'hand': {'p01a.prt': {'dims': [20, 30, 10]}}})
            self.assertEqual(out['rows']['P01a']['status'], 'ok', cwd)

    def test_name_holding_parameters_are_blanked_before_saving(self):
        params = {'PTC_WM_CREATED_BY': 'alice', 'NOTE': 'C:\\Users\\alice smith\\parts\\x.prt', 'CONTACT': 'alice@example.com',
                  'MATERIAL': 'steel', 'SOURCE': 'D:\\fixtures\\creo-1\\x.prt'}
        out = self.run_builder({'options': {'only': 'P01a'}, 'hand': {'p01a.prt': {'dims': [20, 30, 10], 'params': params}}})
        saved = [c[2] for c in out['calls'] if c[0] == 'Params'][0]
        self.assertEqual(saved['MATERIAL'], 'steel')
        for name in ('PTC_WM_CREATED_BY', 'NOTE', 'CONTACT', 'SOURCE', 'MODELED_BY'):
            self.assertEqual(saved[name], '', name)

    def test_error_text_names_nobody_even_with_spaces_and_shared_folders_stay(self):
        recipes = ("var RECIPES = { P01a: (ctx) => { throw new Error('cannot open C:\\\\Users\\\\Alice Smith\\\\OneDrive - Acme\\\\x.prt'); },"
                   " P02a: (ctx) => { throw new Error('cannot open C:\\\\Users\\\\JOSEPE~1\\\\x.prt.'); },"
                   " P03a: (ctx) => { throw new Error('cannot open /Users/Shared/x.prt'); },"
                   " P04a: (ctx) => { throw new Error('cannot open C:\\\\Users\\\\bob\\\\Dropbox (Acme Corp). next'); },"
                   " P05a: (ctx) => { throw new Error('cannot open \\\\\\\\fs01\\\\Acme Projects\\\\My Part.x'); },"
                   " P06a: (ctx) => { throw new Error('cannot open C:\\\\Users\\\\Public.acme\\\\x.prt'); } };")
        rows = self.run_builder({'options': {'only': 'P01a P02a P03a P04a P05a P06a'}, 'recipes': recipes})['rows']
        for fid in ('P01a', 'P02a', 'P04a', 'P05a', 'P06a'):
            self.assertNotRegex(rows[fid]['error'], 'Alice|Smith|Acme|acme|JOSEPE|bob|Part|fs01', fid)
        self.assertIn('/Users/Shared/x.prt', rows['P03a']['error'])

    BLOCK = {'model': 'p01a.prt', 'dims': [20, 30, 10]}
    RING = {'model': 'p02a.prt', 'dims': [60, 60, 40]}
    PIN = {'model': 'p16a.prt', 'dims': [5, 5, 20]}
    RZ90 = [[0, -1, 0], [1, 0, 0], [0, 0, 1]]

    def test_an_assembly_is_checked_against_its_answer_key(self):
        good = {'components': [dict(self.BLOCK, t=[0, 0, 0]), dict(self.BLOCK, t=[40, 0, 0], R=self.RZ90)]}
        out = self.run_builder({'options': {'only': 'A11a'}, 'hand': {'a11a.asm': good}})
        row = out['rows']['A11a']
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(row['measured']['solids'], 2)
        self.assertEqual(row['measured']['bbox'], [[-10, -15, 0], [55, 15, 10]])
        self.assertEqual(row['measured']['not_checked'], ['free', 'dof'])
        self.assertEqual(row['files'], ['a11a.asm', 'a11a.step'])

    def test_an_assembly_part_in_the_wrong_place_fails_with_the_numbers(self):
        off = {'components': [dict(self.BLOCK, t=[0, 0, 0]), dict(self.BLOCK, t=[41, 0, 0], R=self.RZ90)]}
        out = self.run_builder({'options': {'only': 'A11a'}, 'hand': {'a11a.asm': off}})
        row = out['rows']['A11a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('bounding box max x 56.000, expected 55', row['error'])
        self.assertIn('(P01a) at (41.000, 0.000, 0.000), expected (40, 0, 0)', row['error'])
        self.assertFalse([c for c in out['calls'] if c[0] == 'Save'])
        unturned = {'components': [dict(self.BLOCK, t=[0, 0, 0]), dict(self.BLOCK, t=[40, 0, 0])]}
        row = self.run_builder({'options': {'only': 'A11a'}, 'hand': {'a11a.asm': unturned}})['rows']['A11a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('turned [[1,0,0],[0,1,0],[0,0,1]], expected', row['error'])

    def test_nested_subassembly_placements_are_read_in_the_top_frame(self):
        sub = {'model': 'a12-sub.asm', 't': [60, 0, 0], 'components': [dict(self.BLOCK, t=[0, 0, 0]), dict(self.PIN, t=[0, 0, 10])]}
        out = self.run_builder({'options': {'only': 'A12b'}, 'hand': {'a12b.asm': {'components': [dict(self.RING, t=[0, 0, 0]), sub]}}})
        row = out['rows']['A12b']
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(row['measured']['levels'], 2)
        pin = [p for p in row['measured']['parts'] if p['part'] == 'p16a'][0]
        self.assertEqual((pin['path'], pin['t']), ('a12-sub/p16a', [60, 0, 10]))

    def test_a_suppressed_part_is_listed_but_not_counted(self):
        asm = {'components': [dict(self.BLOCK, t=[0, 0, 0]), dict(self.PIN, t=[0, 0, 10], suppressed=True), dict(self.RING, t=[60, 0, 0])]}
        row = self.run_builder({'options': {'only': 'A25b'}, 'hand': {'a25b.asm': asm}})['rows']['A25b']
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(row['measured']['solids'], 2)
        asm['components'][1]['suppressed'] = False
        row = self.run_builder({'options': {'only': 'A25b'}, 'hand': {'a25b.asm': asm}})['rows']['A25b']
        self.assertIn('3 active parts, expected 2', row['error'])

    def test_twins_the_booklet_says_creo_cannot_make_carry_its_reason(self):
        self.assertEqual(emit_creo.creo_skips(), {'A19c': "Creo's Ball connection has no cone limit",
                                                  'A23b': 'Creo has no embedded copy to break the link to'})
        out = self.run_builder({'options': {'only': 'A19c A23b'}, 'hand': {'a23b.asm': {'components': [dict(self.BLOCK, t=[0, 0, 0])]}}})
        for twin, reason in emit_creo.creo_skips().items():
            row = out['rows'][twin]
            self.assertEqual(row['status'], 'not_scripted')
            self.assertEqual(row['error'], 'Creo cannot make this: %s (booklet, Creo tools)' % reason)
        self.assertNotIn(['RetrieveModel', 'a23b.asm'], out['calls'])

    def test_every_assembly_from_a11_carries_its_answer_key(self):
        rows = {d['id']: d for d in emit_creo.designs()}
        keys = emit_creo.assembly_keys()
        self.assertEqual(len(keys), 44)
        for fid, want in keys.items():
            self.assertEqual(rows[fid]['expect']['assembly'], want)


@unittest.skipUnless(NODE, 'node not installed')
class CreoPagesParse(unittest.TestCase):
    def test_every_script_block_parses(self):
        check = 'new Function(require("fs").readFileSync(0, "utf8"))'
        for name in ('probe_creo.html', 'build_creo.html'):
            page = (DIST / name).read_text(encoding='utf-8')
            for block in re.findall(r'<script(?: type="text/creojs" id="[^"]+")?>([\s\S]*?)</script>', page):
                done = subprocess.run([NODE, '-e', check], input=block, capture_output=True, text=True)
                self.assertEqual(done.returncode, 0, name + ': ' + done.stderr)
        recipes = (DIST / 'creo_recipes.creojs').read_text(encoding='utf-8')
        done = subprocess.run([NODE, '-e', check], input=recipes, capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stderr)


@unittest.skipUnless(PWSH, 'pwsh not installed')
class CreoPowerShellParses(unittest.TestCase):
    def test_powershell_parses_them(self):
        for name in ('probe_creo.ps1', 'pack_creo.ps1'):
            path = DIST / name
            command = ("$t=$null;$e=$null;[void][System.Management.Automation.Language.Parser]::ParseFile('%s',[ref]$t,[ref]$e);"
                       '$e | ForEach-Object { $_.Extent.StartLineNumber.ToString() + ": " + $_.Message }; exit $e.Count') % path
            result = subprocess.run([PWSH, '-NoProfile', '-Command', command], capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, name + ': ' + result.stdout + result.stderr)


if __name__ == '__main__':
    unittest.main()
