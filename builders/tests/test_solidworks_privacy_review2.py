"""Fixes from the fixtures lead's privacy review of PR #437 (builder 2026.11.25.3), in the builder, the launcher and FixtureDrawings.bas, in both
twins: a full drive path is required, a folder that cannot be listed is never zipped, the crash scan sweeps only this run, a sweep after an error
in the zip step, a file over the cap is "too large to check", names the ANSI codepage cannot hold, a //server/share scrub."""
import os
import stat
import tempfile
from pathlib import Path
from unittest.mock import patch

from builders.gen import emit_solidworks as builder_emitter
from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS, BAS, OUT_NAME, RUN_NAME, PackageBase
from builders.tests.test_solidworks_privacy import ENV
from builders.tests.test_solidworks_round21_sm2021 import vba_body
from builders.tests.test_solidworks_round4 import Round4Base

DRIVE_WHY = 'the folder must be a full path starting with a drive letter'
RELATIVE = ['FixtureOut', '..\\x', '%USERPROFILE%\\x', 'C:foo', '.\\out', '']
FULL = ['C:\\FixtureBuilder', 'c:/fixtures', 'D:\\', '  E:\\Fixtures  ']
CYR = dict(USERPROFILE='C:\\Users\\Иван', USERNAME='Иван', PUBLIC='C:\\Users\\Public')


class Base(Round4Base):
    def setUp(self):
        super().setUp()
        self.builder = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.drawings = (Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureDrawings.bas').read_text(encoding='utf-8')
        self.launcher = (Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureLauncher.bas').read_text(encoding='utf-8')
        patcher = patch.dict(self.scope, {'environment_value': sw.Environment(**ENV)})
        patcher.start()
        self.addCleanup(patcher.stop)

    def start(self, ids=('P01a',)):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        app = sw.Application('26.5.0')
        sw.prepare_topology(self.scope, app)
        return app


class DriveRooted(Base):
    """Finding 1: a relative folder resolves against SolidWorks' current folder, which may be under the profile."""

    def setUp(self):
        super().setUp()
        # The twin is for Windows; here the rule is forced on (the other tests run real runs in this machine's POSIX temp folders).
        patcher = patch.dict(self.scope, {'drive_path_required': lambda: True})
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_builder_twin_refuses_every_relative_form_before_anything_is_built(self):
        for folder in RELATIVE[:-1]:
            with self.subTest(folder=folder):
                self.assertIn(DRIVE_WHY, self.scope['personal_path_reason'](folder))
                app = self.start()
                with self.assertRaises(self.scope['PersonalPathError']) as caught:
                    self.scope['run'](app, folder)
                self.assertIn(DRIVE_WHY, str(caught.exception))
                self.assertEqual(app.calls, [])

    def test_a_full_drive_path_passes_and_the_default_root_is_one(self):
        for folder in FULL:
            with self.subTest(folder=folder):
                self.assertEqual(self.scope['personal_path_reason'](folder), '')
        self.assertEqual(self.scope['personal_path_reason'](self.scope['default_output_root']()), '')

    def test_the_rule_is_the_last_one_so_a_personal_path_still_names_its_own_rule(self):
        self.assertIn('inside your user profile folder', self.scope['personal_path_reason']('C:\\Users\\jdoe\\x'))
        self.assertIn('network share', self.scope['personal_path_reason']('\\\\srv\\share'))

    def test_the_vba_has_the_same_rule_text_for_the_builder_the_launcher_and_the_package(self):
        for text in (self.builder, self.launcher, self.drawings):
            self.assertIn('Private Function DriveRooted(', text)
            self.assertIn('why = "' + DRIVE_WHY + '"', text)
        body = vba_body(self.builder, 'Function DriveRooted')
        self.assertIn('Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":"', body)
        self.assertIn('Trim$(path)', body)
        self.assertIn('If Not DriveRooted(path) Then', vba_body(self.builder, 'Function PersonalWhy'))

    def test_the_launcher_refuses_a_relative_output_root(self):
        self.assertIn('PersonalPathReason(', self.launcher)
        self.assertIn('Function DriveRooted', self.launcher)


class PackageDriveRooted(PackageBase):
    def test_the_package_refuses_a_relative_output_root_and_a_relative_run_folder(self):
        scope = self.twin()
        scope['drive_path_required'] = lambda: True
        for folder in RELATIVE[:-1]:
            with self.subTest(folder=folder):
                app = sw.Application('26.5.0')
                with self.assertRaises(scope['PersonalPathError']) as caught:
                    scope['run'](app, Path('C:\\Users\\Public\\Documents\\FixtureBuilder') / RUN_NAME, output=folder)
                self.assertIn(DRIVE_WHY, str(caught.exception))
                self.assertEqual(app.calls, [])
                with self.assertRaises(scope['PersonalPathError']) as caught:
                    scope['run'](app, Path(folder), output='C:\\Users\\Public\\Documents\\FixtureBuilder')
                self.assertIn(DRIVE_WHY, str(caught.exception))
                self.assertIn('run folder', str(caught.exception))
                self.assertEqual(app.calls, [])

    def test_the_package_macro_checks_the_run_folder_for_a_drive_letter_first(self):
        body = self.emitted()[BAS].split('Private Function PackageRunFolderReason', 1)[1].split('End Function', 1)[0]
        self.assertIn('If Not DriveRooted(runFolder) Then', body)
        self.assertIn('the folder must be a full path starting with a drive letter', body)


class ListingFails(Base):
    """Finding 2: any error listing a folder is noted, nothing is zipped, and the finish message says so."""

    def leftover(self):
        original = self.scope['new_output_folder']
        def made(parent):
            folder = original(parent)
            (folder / 'notes.txt').write_text('made in "C:\\Users\\bob\\Documents"')
            return folder
        return patch.dict(self.scope, {'new_output_folder': made})

    def run_failing(self, failing):
        app = self.start()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output, self.leftover(), patch.dict(self.scope, {'sweep_list': failing}):
            self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            zips = [p.name for p in Path(output).glob('*.zip')]
            log = (folder / 'FixtureBuilder.log').read_text(encoding='utf-8')
        return zips, log

    def test_an_enumeration_error_means_a_note_no_zip_and_a_message(self):
        def failing(folder, failures):
            raise PermissionError(13, 'access denied', str(Path(folder) / 'C:\\Users\\bob\\sub'))
        zips, log = self.run_failing(failing)
        self.assertEqual(zips, [])
        self.assertIn('privacy sweep: could not list', log)
        self.assertNotIn('bob', log)
        self.assertIn('The zip was not made because the output folder could not be checked; nothing was sent.', self.scope['LAST_FINISH'][0])
        self.assertEqual(self.scope['LAST_ZIP'], [])

    def test_one_folder_that_cannot_be_listed_is_noted_and_the_rest_is_still_swept(self):
        folder = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR']))
        self.addCleanup(lambda: [os.chmod(p, 0o700) for p in folder.rglob('*') if p.is_dir()] and None)
        (folder / 'a.txt').write_text('C:\\Users\\bob\\x')
        locked = folder / 'locked'
        locked.mkdir()
        (locked / 'b.txt').write_text('x')
        os.chmod(locked, 0)
        try:
            if os.access(locked, os.R_OK):
                self.skipTest('running with rights that ignore directory modes')
            notes = self.scope['privacy_sweep'](folder)
        finally:
            os.chmod(locked, stat.S_IRWXU)
        self.assertEqual(notes, ['privacy sweep: could not list locked'])
        self.assertEqual(self.scope['sweep_failed'], [True])
        self.assertNotIn('bob', (folder / 'a.txt').read_text())

    def test_a_clean_listing_makes_the_zip_as_before(self):
        zips, log = self.run_failing(lambda folder, failures: sorted(p for p in Path(folder).rglob('*') if p.is_file()))
        self.assertEqual(len(zips), 1)
        self.assertNotIn('could not list', log)

    def test_the_vba_fails_closed_in_the_builder_and_the_package(self):
        for text in (self.builder, self.drawings):
            main = text.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
            # The package also never zips while a private file is stuck in the folder (privateStuck).
            self.assertIn('If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)' if text is self.drawings else 'If Not sweepListFailed Then zipMade = MakeZip(folder)', main)
            self.assertIn('Private Sub SweepListFailure(', text)
            fm = text.split('Private Function FinishMessage', 1)[1].split('End Function', 1)[0]
            self.assertIn('If sweepListFailed Then', fm)
            self.assertIn('The zip was not made because the output folder could not be checked; nothing was sent.', fm)
            folder_body = text.split('Private Sub SweepFolder(', 1)[1].split('End Sub', 1)[0]
            self.assertEqual(folder_body.count('SweepListFailure dirPath, notes'), 2)
            self.assertIn('could not list " & PrivacyScrub(', text.split('Private Sub SweepListFailure(', 1)[1].split('End Sub', 1)[0])


class PackageListingFails(PackageBase):
    def test_the_package_makes_no_zip_when_the_folder_cannot_be_listed(self):
        scope = self.twin()
        base = Path(self.temp.name) / 'root'
        run = base / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        def failing(folder, failures):
            raise PermissionError(13, 'access denied', str(folder))
        scope['sweep_list'] = failing
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        scope['run'](app, run, output=base)
        self.assertFalse((base / (OUT_NAME + '.zip')).exists())
        self.assertIn('could not list', (base / OUT_NAME / 'FixtureDrawings.log').read_text())
        self.assertIn('The zip was not made because the output folder could not be checked; nothing was sent.', scope['LAST_FINISH'][0])


class CrashScanAndLateErrors(Base):
    def test_the_crash_scan_reads_a_sibling_but_never_sweeps_or_rewrites_it(self):
        app = self.start()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            sibling = Path(output) / ('FixtureBuilder-SolidWorks-' + builder_emitter.BUILDER_VERSION + '-old')
            sibling.mkdir()
            (sibling / 'notes.txt').write_text('made in "C:\\Users\\bob\\Documents"')
            (sibling / 'inprogress.txt').write_text('P01a\t-\tstep\t2018\t5-0\n')
            self.scope['run'](app, output)
            self.assertEqual((sibling / 'notes.txt').read_text(), 'made in "C:\\Users\\bob\\Documents"')
            self.assertTrue((sibling / 'crashed.txt').exists())
            mine = next(p for p in Path(output).iterdir() if p.is_dir() and p != sibling)
            self.assertNotIn('bob', (mine / 'FixtureBuilder.log').read_text())

    def test_the_vba_scrubs_the_identity_and_the_step_of_every_log_line(self):
        body = vba_body(self.builder, 'Sub AppendLog')
        self.assertIn('" recipe=" & PrivacyScrub(identity)', body)
        self.assertIn('" step=" & PrivacyScrub(failedStep)', body)
        self.assertNotIn('ProcessSweep', body)

    def test_an_error_in_the_zip_step_is_swept_again_on_the_way_out(self):
        app = self.start()
        calls = []
        original = self.scope['privacy_sweep']
        def spy(folder, expected=None):
            calls.append(folder)
            return original(folder, expected)
        def zip_then_fail(app_, folder, results, archive):
            (folder / 'late.txt').write_text('left by the zip step in "C:\\Users\\bob\\Documents"')
            raise RuntimeError('simulated error in the zip step')
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output, patch.dict(self.scope, {'privacy_sweep': spy, 'make_zip': zip_then_fail}):
            with self.assertRaises(RuntimeError):
                self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            late = (folder / 'late.txt').read_text()
        self.assertEqual(len(calls), 2)
        self.assertNotIn('bob', late)

    def test_the_vba_fatal_handler_clears_the_swept_flag(self):
        for text in (self.builder, self.drawings):
            main = text.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
            fatal = main.split('Fatal:', 1)[1].split('Cleanup:', 1)[0]
            self.assertIn('swept = False', fatal)
            self.assertIn('If Len(folder) > 0 And Not swept Then', main.split('Cleanup:', 1)[1])


class TooLarge(Base):
    """Finding 5: a file over the 4 MB cap is "too large to check", not "carried a personal name"."""

    def test_a_big_dxf_and_a_big_pdf_fail_the_row_with_the_cap_text(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder, patch.dict(self.scope, {'SWEEP_CAP': 10}):
            for name in ('D05a.dxf', 'D05a.pdf'):
                path = Path(folder) / name
                path.write_bytes(b'x' * 50)
                with self.assertRaises(RuntimeError) as caught:
                    self.scope['export_guard'](path)
                self.assertEqual(str(caught.exception), 'privacy: %s too large to check (over 4 MB)' % name[-3:])
                self.assertFalse(path.exists())

    def test_a_pdf_with_a_name_still_says_so(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            path = Path(folder) / 'D05a.pdf'
            path.write_bytes(b'/Author (jdoe)')
            with self.assertRaises(RuntimeError) as caught:
                self.scope['export_guard'](path)
            self.assertEqual(str(caught.exception), 'privacy: pdf carried a personal name')

    def test_the_sweep_notes_say_too_large_for_text_and_strays(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder, patch.dict(self.scope, {'SWEEP_CAP': 10}):
            (Path(folder) / 'big.dxf').write_bytes(b'x' * 50)
            (Path(folder) / 'big.bin').write_bytes(b'y' * 50)
            notes = self.scope['privacy_sweep'](Path(folder))
        self.assertEqual(sorted(notes), ['privacy sweep: big.bin removed (stray file, too large to check (over 4 MB))',
                                         'privacy sweep: big.dxf truncated (too large to check (over 4 MB))'])

    def test_the_vba_says_the_same(self):
        guard = vba_body(self.builder, 'Sub ExportGuard')
        self.assertIn('too large to check (over 4 MB)', guard)
        self.assertIn('could not be checked', guard)
        self.assertIn('"privacy: " & ext & " " & problem', guard)
        sweep = vba_body(self.builder, 'Sub SweepFile')
        self.assertIn('reason = "too large to check (over 4 MB)"', sweep)
        self.assertIn('truncated (" & reason & ")"', sweep)
        self.assertIn('stray file, too large to check (over 4 MB)', vba_body(self.builder, 'Sub SweepStray'))


class AnsiAndUnc(Base):
    def test_a_name_the_ansi_codepage_cannot_hold_still_searches_utf8_and_utf16_and_says_so(self):
        patch.dict(self.scope, {'environment_value': sw.Environment(**CYR)}).start()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            (Path(folder) / 'a.bin').write_bytes('x \\Иван\\ y'.encode('utf-8'))
            (Path(folder) / 'b.bin').write_bytes('x \\Иван\\ y'.encode('utf-16-le'))
            (Path(folder) / 'c.bin').write_bytes(b'nothing')
            notes = self.scope['privacy_sweep'](Path(folder))
            left = sorted(p.name for p in Path(folder).iterdir())
        self.assertEqual(left, ['c.bin'])
        self.assertIn('privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched', notes)

    def test_a_latin_name_is_searched_in_the_ansi_form_and_says_nothing(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            (Path(folder) / 'a.bin').write_bytes(b'x \\jdoe\\ y')
            notes = self.scope['privacy_sweep'](Path(folder))
        self.assertEqual([n for n in notes if 'ansi form' in n], [])

    def test_the_vba_flags_the_skipped_form_and_notes_it_once(self):
        stray = vba_body(self.builder, 'Function StrayHasNeedle')
        self.assertIn('sweepAnsiSkipped = True', stray)
        sweep = vba_body(self.builder, 'Function PrivacySweep')
        self.assertIn('ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched', sweep)

    def test_a_forward_slash_unc_path_is_scrubbed_and_a_url_is_not(self):
        text = 'open //srv/share/Jane Smith/a.sldprt "q" and https://example.com/x//y and a//b'
        out = self.scope['scrub_text'](text)
        self.assertNotIn('srv', out)
        self.assertNotIn('Jane', out)
        self.assertIn('https://example.com/x//y', out)
        self.assertIn('a//b', out)
        self.assertIn(r'(?:\\\\|//){1,2}', vba_body(self.builder, 'Function PrivacyScrub'))

    def test_the_one_drive_consumer_folder_is_scrubbed_in_both_twins(self):
        patch.dict(self.scope, {'environment_value': sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public',
                                                                   OneDriveConsumer='D:\\Cloud\\fam')}).start()
        for form in ('D:\\Cloud\\fam\\a.sldprt', 'D:/Cloud/fam/a.sldprt', 'D:\\\\Cloud\\\\fam\\\\a.sldprt'):
            out = self.scope['scrub_text']('saved ' + form + ' ok')
            self.assertNotIn('Cloud', out, form)
            self.assertNotIn('a.sldprt', out, form)
        scrub = vba_body(self.builder, 'Function PrivacyScrub')
        self.assertIn('roots(4) = EnvText("OneDriveConsumer")', scrub)
        self.assertIn('For k = 0 To 4', scrub)

    def test_the_package_guards_the_edge_on_message_cut(self):
        body = self.drawings.split('Private Sub PackageDimension', 1)[1].split('End Sub', 1)[0]
        self.assertIn('stopAt As Long', self.drawings.split('Private Sub PackageDimension', 1)[1].split('\n', 3)[1] + self.drawings.split('Private Sub PackageDimension', 1)[1].split('\n', 3)[2])
        self.assertIn('stopAt > found + 9', body)
        self.assertNotIn('InStr(found, failure, " mm, not", vbTextCompare) - found - 9', body)
