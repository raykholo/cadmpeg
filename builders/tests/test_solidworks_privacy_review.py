"""Fixes from the independent review of the privacy work (builder 2026.11.25.3). Each class names the finding it closes; each test fails on
the code before the fix. The twin is run; the VBA is read as text (nothing here ran on a real Windows)."""
import json
import os
import re
import tempfile
from pathlib import Path
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round21_sm2021 import vba_body
from builders.tests.test_solidworks_round4 import Round4Base

JANE = dict(USERPROFILE='C:\\Users\\Jane Smith', USERNAME='jsmith', PUBLIC='C:\\Users\\Public')


class Review(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def env(self, **values):
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**values)})
        patcher.start()
        self.addCleanup(patcher.stop)

    def scrub(self, text, **env):
        self.env(**env)
        return self.scope['scrub_text'](text)


class ScrubBeforeStrip(Review):
    """Finding 1: the generic drive-path strip stopped at the first space and left the rest of a personal path behind."""

    def test_safe_error_leaves_nothing_of_a_profile_path_with_a_space(self):
        self.env(**JANE)
        for message in ('cannot open C:\\Users\\Jane Smith\\OneDrive - Acme Tooling\\a.sldprt',
                        'cannot open "D:\\jsmith\\OneDrive - Acme Tooling\\a.sldprt" now'):
            with self.subTest(message=message):
                text = self.scope['safe_error'](RuntimeError(message))
                for left in ('Smith', 'jsmith', 'Jane', 'Acme', 'OneDrive', 'a.sldprt'):
                    self.assertNotIn(left, text)

    def test_the_path_strip_takes_the_rest_of_the_line_not_the_first_word(self):
        self.env(**JANE)
        text = self.scope['safe_error'](RuntimeError('open E:\\Parts\\My Folder\\a b.sldprt failed'))
        self.assertNotIn('My Folder', text)
        self.assertNotIn('a b', text)

    def test_the_vba_scrubs_first_and_strips_to_the_line_end(self):
        clean = vba_body(self.builder, 'Function CleanError')
        self.assertLess(clean.index('text = PrivacyScrub(text)'), clean.index('regex.Pattern = "[A-Za-z]:'))
        self.assertIn('regex.Pattern = "[A-Za-z]:[\\\\/][^""\'\\r\\n]*"', clean)


class RootForms(Review):
    """Finding 2: the twin's root pattern replaced four backslashes where re.escape leaves two, so the doubled (JSON) and forward-slash forms of a
    profile, OneDrive or Documents folder outside \\Users were never matched."""
    ENV = dict(USERPROFILE='D:\\Corp\\OneDriveX\\jo', USERNAME='jo', PUBLIC='C:\\Users\\Public', MYDOCUMENTS='E:\\Docs\\jo')

    def test_plain_doubled_and_forward_slash_forms_of_a_root_outside_users_are_scrubbed(self):
        for form in ('D:\\Corp\\OneDriveX\\jo\\a.sldprt', 'D:\\\\Corp\\\\OneDriveX\\\\jo\\\\a.sldprt', 'D:/Corp/OneDriveX/jo/a.sldprt',
                     'E:\\Docs\\jo\\a.sldprt', 'E:\\\\Docs\\\\jo\\\\a.sldprt', 'E:/Docs/jo/a.sldprt'):
            with self.subTest(form=form):
                text = self.scrub('saved "%s" ok' % form, **self.ENV)
                self.assertNotIn('Corp', text)
                self.assertNotIn('OneDriveX', text)
                self.assertNotIn('Docs', text)
                self.assertNotIn('a.sldprt', text)
                self.assertIn('<user>', text)

    def test_the_verdict_table_agrees_in_both_twins(self):
        self.env(**self.ENV)
        for form in ('D:\\Corp\\OneDriveX\\jo', 'D:/Corp/OneDriveX/jo/x', 'e:\\docs\\jo'):
            self.assertIn('inside your', self.scope['personal_why'](form))
        # The pattern the twin builds is the text of the VBA's RootPattern: the escaped separator pair becomes [\\/]+.
        self.assertEqual(self.scope['root_pattern']('D:\\Corp'), 'D:[\\\\/]+Corp')
        vba = vba_body(self.builder, 'Function RootPattern')
        self.assertIn('Replace(EscapeRegex(root), "\\\\", "[\\\\/]+")', vba)


RAY = dict(USERPROFILE='C:\\Users\\ray', USERNAME='ray', PUBLIC='C:\\Users\\Public')


class ThreeCharacterNames(Review):
    """Decision 3: a name of 3 or more characters is a word (no letter or digit next to it); 1 and 2 characters stay whole-segment."""

    def test_ray_is_refused_and_scrubbed_inside_a_folder_name(self):
        self.env(**RAY)
        self.assertIn('contains your Windows user name', self.scope['personal_path_reason']('D:\\Dropbox (Ray)\\Fixtures'))
        self.assertEqual(self.scrub('D:\\Dropbox (Ray)\\Fixtures', **RAY), 'D:\\Dropbox (<user>)\\Fixtures')
        self.assertIn('contains your Windows user name', self.scope['personal_path_reason']('D:\\ray-work\\x'))

    def test_ray_is_not_found_inside_a_longer_word(self):
        self.env(**RAY)
        self.assertEqual(self.scope['personal_path_reason']('D:\\array\\Fixtures'), '')
        self.assertEqual(self.scrub('D:\\array\\Fixtures and ray2', **RAY), 'D:\\array\\Fixtures and ray2')
        self.assertFalse(self.scope['name_inside_components']('ab'))
        self.assertTrue(self.scope['name_inside_components']('ray'))

    def test_the_common_words_stay_whole_segment_names(self):
        for word in ('admin', 'user', 'users', 'owner', 'public', 'default', 'test', 'cad', 'work', 'data', 'home', 'the', 'and', 'pro', 'dev', 'lab',
                     'app', 'sys', 'doc', 'docs', 'temp', 'office', 'pc', 'laptop', 'desktop'):
            with self.subTest(word=word):
                self.assertFalse(self.scope['name_inside_components'](word))
                self.assertIn('|%s|' % word, vba_body(self.builder, 'Function NameInsideComponents'))
        self.assertIn('Len(user) >= 3', vba_body(self.builder, 'Function NameInsideComponents'))

    def test_a_one_or_two_letter_name_is_matched_only_as_a_whole_folder_name(self):
        env = dict(USERPROFILE='', USERNAME='jo', PUBLIC='')
        self.assertEqual(self.scrub('D:\\jo\\x D:\\jon\\jo. and jolly', **env), 'D:\\<user>\\x D:\\jon\\<user>. and jolly')


class DefaultRootOnlyByFolderRules(Review):
    """Decision 8: the default root is checked by the \\Users and UNC rules only, so a user named Documents or Public is not locked out."""

    def test_a_user_named_like_the_default_roots_folders_is_not_refused_there(self):
        for name in ('Documents', 'Public', 'FixtureBuilder', 'Fixture'):
            with self.subTest(name=name):
                self.env(USERPROFILE='C:\\Users\\' + name, USERNAME=name, PUBLIC='C:\\Users\\Public')
                self.assertEqual(self.scope['personal_path_reason'](self.scope['default_output_root']()), '')
        self.env(USERPROFILE='C:\\Users\\Public', USERNAME='Public', PUBLIC='D:\\Shared\\Public')
        self.assertEqual(self.scope['personal_path_reason']('D:\\Shared\\Public\\Documents\\FixtureBuilder'), '')

    def test_the_other_folders_are_still_checked_by_name(self):
        self.env(USERPROFILE='C:\\Users\\Documents', USERNAME='Documents', PUBLIC='C:\\Users\\Public')
        self.assertIn('contains your Windows user name', self.scope['personal_path_reason']('D:\\Documents\\x'))

    def test_the_default_root_is_still_refused_when_it_is_a_users_or_unc_folder(self):
        self.env(USERPROFILE='C:\\Users\\bob', USERNAME='bob', PUBLIC='C:\\Users\\bob\\Public')
        self.assertIn('personal folder of a Windows user', self.scope['personal_path_reason'](self.scope['default_output_root']()))
        self.env(USERPROFILE='C:\\Users\\bob', USERNAME='bob', PUBLIC='\\\\srv\\share')
        self.assertIn('network share', self.scope['personal_path_reason'](self.scope['default_output_root']()))

    def test_the_vba_applies_the_identity_rules_only_off_the_default_root(self):
        why = vba_body(self.builder, 'Function PersonalWhy')
        self.assertIn('ByVal identity As Boolean', why)
        self.assertEqual(why.count('And identity Then'), 4)
        self.assertIn('PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))', vba_body(self.builder, 'Function PersonalPathReason'))
        self.assertIn('PersonalWhy(path, True)', vba_body(self.builder, 'Function PersonalTemplateReason'))


CYR = dict(USERPROFILE='C:\\Users\\Иван', USERNAME='Иван', PUBLIC='C:\\Users\\Public')


class JsonStaysValid(Review):
    """Finding 4: the sweep's tail ate the backslash of a JSON-escaped quote and left results.json unparsable; the writers scrub BEFORE the JSON."""

    def test_the_sweep_leaves_a_path_followed_by_an_escaped_quote_valid_json(self):
        self.env(**RAY)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            path = Path(folder) / 'results.json'
            path.write_text(json.dumps([{'id': 'A', 'error': 'cannot open C:\\Users\\bob\\x.sldprt"q" and D:\\ray\\w\\"z"'}]), encoding='utf-8')
            raw = path.read_text(encoding='utf-8')
            self.assertIn('\\"q\\"', raw)
            self.assertEqual(self.scope['sweep_file'](path), '')
            rows = json.loads(path.read_text(encoding='utf-8'))
        self.assertNotIn('bob', rows[0]['error'])
        self.assertIn('q', rows[0]['error'])

    def test_a_path_ending_in_a_doubled_backslash_before_the_closing_quote_stays_valid(self):
        self.env(**RAY)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            path = Path(folder) / 'results.json'
            path.write_text(json.dumps({'error': 'folder C:\\Users\\bob\\Documents\\'}), encoding='utf-8')
            self.scope['sweep_file'](path)
            self.assertEqual(sorted(json.loads(path.read_text(encoding='utf-8'))), ['error'])

    def test_the_writers_scrub_every_value_before_the_json_and_keep_non_latin_names_matchable(self):
        self.env(**CYR)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            folder = Path(folder)
            self.scope['write_results'](folder, [{'id': 'A', 'error': 'in C:\\Users\\Иван\\x "y"', 'files': ['Иван.sldprt'], 'mitigations': {}}])
            text = (folder / 'results.json').read_text(encoding='utf-8')
            self.assertNotIn('\\u0418', text)             # ensure_ascii off: the name is not hidden behind an escape
            rows = json.loads(text)
            self.scope['log_line'](folder, 'x', 'opened C:\\Users\\Иван\\a.sldprt "q"')
            log = [json.loads(l) for l in (folder / 'FixtureBuilder.log').read_text(encoding='utf-8').splitlines()]
        self.assertNotIn('Иван', rows[0]['error'])
        self.assertNotIn('Иван', log[0]['Err.Description'])
        self.assertIn('"q"', log[0]['Err.Description'])

    def test_the_vba_tail_ends_at_an_escaped_quote_and_the_values_are_scrubbed_before_quote(self):
        scrub = vba_body(self.builder, 'Function PrivacyScrub')
        tail = '(?:[^""\'\\r\\n<>|\\\\]|\\\\\\\\|\\\\(?![""\']))*"'
        self.assertEqual(scrub.count(tail), 3)
        probe = vba_body(self.builder, 'Function ProbeEntry')
        self.assertIn('Quote(Left$(CleanError(errorText), 300))', probe)
        self.assertIn('Quote(CleanError(message))', vba_body(self.builder, 'Sub RecordRow') if 'Sub RecordRow' in self.builder else self.builder)


class NeedlesAndCase(Review):
    """Findings 5 and 7: the length and common-word rule is applied to the DECODED name, then the name is encoded; a non-Latin name in another case
    is still found, in the bytes of a stray file and in the text of a log."""

    def scan(self, data, **env):
        self.env(**env)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            path = Path(folder) / 'x.bin'
            path.write_bytes(data)
            return self.scope['sweep_scan'](path)

    def test_a_cyrillic_name_differing_only_in_case_is_found_in_every_encoding(self):
        for written in ('Иван', 'ИВАН', 'иван'):
            for encoding in ('utf-8', 'utf-16-le'):
                with self.subTest(written=written, encoding=encoding):
                    self.assertTrue(self.scan(b'junk ' + written.encode(encoding) + b' junk', **CYR))

    def test_a_cyrillic_name_differing_only_in_case_is_scrubbed_from_text(self):
        self.assertEqual(self.scrub('в папке D:\\ИВАН\\x и Dropbox (иван)', **CYR), 'в папке D:\\<user>\\x и Dropbox (<user>)')

    def test_the_word_rule_is_decided_on_the_decoded_name(self):
        three = dict(USERPROFILE='', USERNAME='张伟明', PUBLIC='')     # 3 characters, 9 bytes in UTF-8, 6 in UTF-16: a word either way
        two = dict(USERPROFILE='', USERNAME='李明', PUBLIC='')         # 2 characters, 6 bytes in UTF-8: a whole folder name only
        self.assertTrue(self.scan('ab 张伟明 cd'.encode('utf-8'), **three))
        self.assertTrue(self.scan('ab 张伟明 cd'.encode('utf-16-le'), **three))
        self.assertFalse(self.scan('ab 李明 cd'.encode('utf-8'), **two))
        self.assertFalse(self.scan('ab 李明 cd'.encode('utf-16-le'), **two))
        self.assertTrue(self.scan('\\李明\\'.encode('utf-16-le'), **two))
        # A common word of 5 characters is a whole folder name only, in every encoding.
        office = dict(USERPROFILE='', USERNAME='office', PUBLIC='')
        for encoding in ('utf-8', 'utf-16-le'):
            self.assertFalse(self.scan('myoffice1'.encode(encoding), **office))
            self.assertTrue(self.scan('\\office\\'.encode(encoding), **office))

    def test_the_vba_decides_on_the_decoded_name_and_tries_three_case_forms(self):
        stray = vba_body(self.builder, 'Function StrayHasNeedle')
        self.assertIn('isWord = NameInsideComponents(LCase$(word))', stray)
        self.assertEqual(stray.count(', isWord) Then hit = True'), 3)
        for form in ('forms(0) = word', 'forms(1) = LCase$(word)', 'forms(2) = UCase$(word)'):
            self.assertIn(form, stray)
        self.assertIn('data = AsciiLower(ReadLatin1(path, 4194304))', stray)
        needle = vba_body(self.builder, 'Function NeedleInBytes')
        self.assertIn('ByVal word As Boolean', needle)
        self.assertNotIn('NameInsideComponents', needle)
        case = vba_body(self.builder, 'Function CaseForms')
        self.assertIn('LCase$(word)', case)
        self.assertIn('UCase$(word)', case)
        self.assertIn('CaseForms(needle)', vba_body(self.builder, 'Function ScrubNeedle'))


class OwnFiles(Review):
    """Finding 6: own files are found by name without regard to case; a DXF is scrubbed like text; a PDF is scanned and a hit deletes it and fails
    the row; the compressed .sld* files are not scanned."""

    def sweep(self, name, data, expected=None, **env):
        self.env(**(env or RAY))
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            path = Path(folder) / name
            path.write_bytes(data)
            note = self.scope['sweep_file'](path, expected)
            return note, (path.read_bytes() if path.exists() else None)

    def test_an_own_file_is_never_a_stray_whatever_the_case_of_its_extension(self):
        note, left = self.sweep('P01a.SLDPRT', b'..\\ray\\..', expected={'P01a.sldprt'})
        self.assertEqual((note, left), ('', b'..\\ray\\..'))
        note, left = self.sweep('p01a.sldprt', b'..\\ray\\..', expected={'P01A.SLDPRT'})
        self.assertEqual((note, left), ('', b'..\\ray\\..'))
        note, left = self.sweep('other.sldprt', b'..\\ray\\..', expected={'P01a.sldprt'})
        self.assertIn('removed (stray file, name found)', note)

    def test_an_own_dxf_is_scrubbed_as_text(self):
        note, left = self.sweep('D05a.dxf', b'0\nTEXT\n1\nC:\\Users\\bob\\x.sldprt\n', expected={'D05a.dxf'})
        self.assertEqual(note, '')
        self.assertNotIn(b'bob', left)
        self.assertIn(b'<user>', left)

    def test_an_own_pdf_with_a_name_is_removed_and_a_clean_one_stays(self):
        note, left = self.sweep('D05a.pdf', b'%PDF-1.4 /Author (ray) /Producer (x)', expected={'D05a.pdf'})
        self.assertIn('D05a.pdf removed', note)
        self.assertIsNone(left)
        note, left = self.sweep('D05a.pdf', b'%PDF-1.4 /Author (Fixture Builder)', expected={'D05a.pdf'})
        self.assertEqual((note, left), ('', b'%PDF-1.4 /Author (Fixture Builder)'))

    def test_the_sld_files_are_not_scanned(self):
        note, left = self.sweep('A11a.SLDASM', b'\x00\\ray\\ binary', expected={'A11a.sldasm'})
        self.assertEqual(note, '')
        self.assertTrue(left)

    def test_an_export_with_a_name_fails_the_row_and_leaves_no_file(self):
        self.env(**RAY)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            pdf = Path(folder) / 'D05a.pdf'
            pdf.write_bytes(b'%PDF /Author (ray)')
            with self.assertRaises(RuntimeError) as caught:
                self.scope['export_guard'](pdf)
            self.assertEqual(str(caught.exception), 'privacy: pdf carried a personal name')
            self.assertFalse(pdf.exists())
            dxf = Path(folder) / 'D05a.dxf'
            dxf.write_text('1\nC:\\Users\\bob\\x\n')
            self.scope['export_guard'](dxf)
            self.assertNotIn('bob', dxf.read_text())
            part = Path(folder) / 'P01a.sldprt'
            part.write_bytes(b'\\ray\\')
            self.scope['export_guard'](part)             # compressed: never scanned
            self.assertTrue(part.exists())

    def test_the_vba_guards_every_save_and_matches_these_rules(self):
        save = vba_body(self.builder, 'Sub SaveFile')
        self.assertLess(save.index('ExportGuard path'), save.index('RecordReadback'))
        guard = vba_body(self.builder, 'Sub ExportGuard')
        for text in ('If ext <> "dxf" And ext <> "pdf" Then Exit Sub', 'PrivacyScrub(text)', 'StrayHasNeedle(path)', '"privacy: " & ext & " " & problem', 'problem = "carried a personal name"'):
            self.assertIn(text, guard)
        stray = vba_body(self.builder, 'Sub SweepStray')
        self.assertIn('InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf"', stray)
        self.assertIn('|dxf|', vba_body(self.builder, 'Sub SweepFile'))


class EmptiedFiles(Review):
    """Finding 9: a text file the sweep had to empty or delete is named in the finish message, so the volunteer knows the zip is incomplete."""

    def test_the_finish_message_names_the_emptied_files(self):
        self.env(**RAY)
        rows = [{'status': 'ok'}]
        plain = self.scope['finish_message'](rows, 'C:\\z.zip')
        self.assertNotIn('emptied', plain)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            folder = Path(folder)
            for name in ('locked.log', 'stuck.json'):
                (folder / name).write_text('x')
            original = self.scope['sweep_read']
            def read(path):
                if Path(path).name in ('locked.log', 'stuck.json'):
                    raise PermissionError('locked')
                return original(path)
            with patch.dict(self.scope, {'sweep_read': read}):
                self.scope['privacy_sweep'](folder)
        text = self.scope['finish_message'](rows, 'C:\\z.zip')
        self.assertIn('\n2 file(s) could not be cleaned and were emptied: locked.log, stuck.json', text)
        self.assertTrue(text.endswith('C:\\z.zip'))

    def test_a_stray_removed_for_a_name_is_not_an_emptied_file(self):
        self.env(**RAY)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            (Path(folder) / 'x.bin').write_bytes(b'\\ray\\')
            self.scope['privacy_sweep'](Path(folder))
        self.assertEqual(self.scope['finish_message']([{'status': 'ok'}], 'z').count('emptied'), 0)

    def test_the_vba_counts_and_names_them(self):
        sweep = vba_body(self.builder, 'Sub SweepFile')
        self.assertIn('sweepEmptied = sweepEmptied & fileName', sweep)
        line = vba_body(self.builder, 'Function EmptiedLine')
        self.assertIn('" file(s) could not be cleaned and were emptied: " & sweepEmptied', line)
        self.assertIn('EmptiedLine()', vba_body(self.builder, 'Function FinishMessage'))
