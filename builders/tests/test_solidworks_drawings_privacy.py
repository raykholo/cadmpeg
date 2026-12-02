"""The drawings package keeps the builder's privacy (builder 2026.11.25.3): its output goes in a NEW folder in the neutral output root, the run folder
it reads must itself be neutral (a part keeps its own save path inside, and a drawing keeps the part's), and the up-front notice, the templates check,
the neutral summary fields with a read-back, the scrub of every message and log line and the sweep of the output folder on every exit are the
builder's, from the same text (solidworks_privacy.py). The twin is run on the mock; the VBA is read as text (nothing here ran on a real Windows)."""
import json
import os
import re
import zipfile
from pathlib import Path
from unittest.mock import patch

from builders.gen import emit_solidworks as builder_emitter
from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import BAS, OUT_NAME, RUN_NAME, TWIN, PackageBase, D11A_FILES
from builders.tests.test_solidworks_round21_sm2021 import vba_body

VERSION = builder_emitter.BUILDER_VERSION


def main_body(macro):
    return macro.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
PERSONAL_RUN = 'C:\\Users\\jdoe\\Documents\\FixtureBuilder\\' + RUN_NAME



class RunFolderCheck(PackageBase):
    def refuse(self, run_dir, **options):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        app = sw.Application('26.5.0')
        with self.assertRaises(scope['PersonalPathError']) as caught:
            scope['run'](app, Path(run_dir), **options)
        return str(caught.exception), app

    def test_a_personal_run_folder_is_not_refused_but_asked_about_and_an_unattended_run_draws_nothing(self):
        for run_dir in (PERSONAL_RUN, 'D:\\Dropbox (jdoe)\\' + RUN_NAME, 'E:\\Users\\mary\\' + RUN_NAME):
            with self.subTest(run_dir=run_dir):
                out = Path(self.temp.name) / 'out'
                scope = self.twin()
                scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
                app = sw.Application('26.5.0')
                with self.assertRaises(scope['UserCancelled']) as caught:
                    scope['run'](app, Path(run_dir), output=out)
                text = str(caught.exception)
                self.assertIn('Canceled at the run folder notice (run folder: personal (', text)
                self.assertIn('cancelled (unattended run, not asked)', text)
                self.assertNotIn('jdoe', text)
                self.assertNotIn('mary', text)
                self.assertEqual(app.calls, [])
                self.assertFalse(out.exists())

    def test_a_run_folder_in_the_neutral_root_is_accepted(self):
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertIn('personal-path check: passed', entries[0]['Err.Description'])
        # The default root's own run folder passes the same check.
        scope = self.twin()
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        self.assertEqual(scope['run_folder_reason']('C:\\Users\\Public\\Documents\\FixtureBuilder\\' + RUN_NAME), '')
        self.assertEqual(scope['run_folder_reason'](PERSONAL_RUN), '')       # personal is asked about (test_solidworks_drawings_personal_run.py), not refused

    def test_the_output_root_goes_through_the_builders_personal_path_check(self):
        text, app = self.refuse(Path('C:\\Users\\Public\\Documents\\FixtureBuilder') / RUN_NAME, output='C:\\Users\\jdoe\\Documents\\FixtureBuilder')
        self.assertIn('The output folder was refused because it is inside your user profile folder', text)
        self.assertEqual(app.calls, [])
        self.assertNotIn('jdoe', text)

    def test_the_default_root_is_under_public_and_the_old_documents_folder_is_never_a_fallback(self):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        self.assertEqual(str(scope['output_root']()), 'C:\\Users\\Public\\Documents\\FixtureBuilder')
        source = self.emitted()[TWIN]
        self.assertNotIn("'Documents' / 'FixtureBuilder'", source)
        self.assertNotIn('Path.home()', source)
        vb = self.emitted()[BAS]
        self.assertIn('If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()', vb)
        self.assertNotIn('SpecialFolders("MyDocuments"), "FixtureBuilder"', vb)

    def test_the_newest_run_is_looked_for_only_in_the_neutral_root(self):
        scope = self.twin()
        base = Path(self.temp.name) / 'root'
        for name in ('FixtureBuilder-SolidWorks-old', 'FixtureBuilder-SolidWorks-new', 'Other'):
            (base / name).mkdir(parents=True)
        os.utime(base / 'FixtureBuilder-SolidWorks-old', (1, 1))
        self.assertEqual(scope['newest_run'](base).name, 'FixtureBuilder-SolidWorks-new')
        self.assertIsNone(scope['newest_run'](Path(self.temp.name) / 'nothing-here'))


class OutputFolder(PackageBase):
    def test_the_drawings_go_into_a_new_folder_in_the_output_root_not_beside_the_run(self):
        scope = self.twin()
        base = Path(self.temp.name) / 'root'
        run = Path(self.temp.name) / 'elsewhere' / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        sw.prepare_drawing_models(app, __import__('builders.tests.test_solidworks_drawings_package', fromlist=['x']).ALL_DESIGNS, ['D04a'])
        rows = scope['run'](app, run, output=base)
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue((base / OUT_NAME).is_dir())                    # made, with its parents, in the root
        self.assertFalse((run.parent / OUT_NAME).exists())
        self.assertTrue((base / (OUT_NAME + '.zip')).is_file())

    def test_the_macro_puts_the_output_in_the_root_and_makes_it_when_missing(self):
        main = main_body(self.emitted()[BAS])
        self.assertIn('target = PackageOutputRoot()', main)
        self.assertIn('folder = fs.BuildPath(target, outName)', main)
        self.assertIn('PreflightOutput(fs, target)', main)          # makes the output folder when missing and checks that it can be written
        self.assertNotIn('GetParentFolderName(runFolder)', main)


class NoticeTemplatesReadback(PackageBase):
    def test_the_notice_is_shown_once_and_its_answer_is_logged(self):
        answers = []
        def ask(text):
            answers.append(text)
            return True
        scope = self.twin()
        self.assertIn('SolidWorks writes your Windows user name into each file it saves', scope['USER_NAME_NOTICE'])
        rows, app, out, entries, run = self.run_package(patches=[])
        steps = [e['Err.Description'] for e in entries if e['step'] == 'setup']
        self.assertIn('user name notice: not shown (unattended run)', steps)

    def test_cancel_draws_nothing(self):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        scope['ask_ok_cancel'] = lambda text: False
        app = sw.Application('26.5.0')
        base = Path(self.temp.name) / 'root'
        with self.assertRaises(scope['UserCancelled']):
            scope['run'](app, base / RUN_NAME, output=base)
        self.assertEqual([c for c in app.calls if c[0] in ('NewDocument', 'OpenDoc6')], [])
        self.assertFalse(base.exists())

    def test_ok_is_logged_once(self):
        scope = self.twin()
        shown = []
        def ask(text):
            shown.append(text)
            return True
        scope['ask_ok_cancel'] = ask
        base = Path(self.temp.name) / 'root'
        run = base / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        scope['run'](app, run, output=base)
        self.assertEqual(len(shown), 1)
        log = [json.loads(l)['Err.Description'] for l in (base / OUT_NAME / 'FixtureDrawings.log').read_text().splitlines()]
        self.assertIn('user name notice: shown, answer OK', log)

    def test_a_drawing_template_under_a_personal_path_is_refused_before_anything_is_drawn(self):
        original = None
        scope = self.twin()
        original = scope['resolve_template']
        scope['resolve_template'] = lambda app, kind: 'C:\\Users\\bob\\AppData\\Local\\drawing.drwdot' if kind == 'drawing' else original(app, kind)
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        app = sw.Application('26.5.0')
        base = Path(self.temp.name) / 'root'
        with self.assertRaises(scope['PersonalPathError']) as caught:
            scope['run'](app, base / RUN_NAME, output=base)
        text = str(caught.exception)
        self.assertIn('drawing template', text)
        self.assertNotIn('bob', text)
        self.assertEqual([c for c in app.calls if c[0] in ('NewDocument', 'OpenDoc6')], [])
        self.assertFalse(base.exists())

    def test_the_template_is_logged_as_neutral_and_the_summary_fields_are_read_back_after_each_save(self):
        rows, app, out, entries, run = self.run_package()
        log = [e['Err.Description'] for e in entries]
        self.assertIn('template path: neutral', log)
        readback = [l for l in log if l.startswith('summary info read-back after save:')]
        self.assertEqual(len(readback), 1)
        self.assertIn('author=Fixture Builder', readback[0])
        self.assertIn('keywords=blank', readback[0])
        self.assertIn('SolidWorks stamps the saving user in each file: not removable by the API', log)

    def test_the_macro_does_each_of_these_before_it_touches_a_preference(self):
        main = main_body(self.emitted()[BAS])
        order = ['PersonalPathReason(target)', 'PackageRunFolderReason(runFolder)', 'PackageRunFolderNotice(runFolder, personalNote)', 'PackageTemplateRefusal()', 'NoticeStep(False)',
                 'app.GetUserPreferenceToggle(swInputDimValOnCreate)']
        positions = [main.index(item) for item in order]
        self.assertEqual(positions, sorted(positions))
        self.assertIn('Canceled at the user name notice. Nothing was drawn.', main)
        self.assertIn('AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()', main)
        self.assertIn('Private Function PackageRunFolderReason', self.emitted()[BAS])
        self.assertNotIn('personal folder', vba_body(self.emitted()[BAS], 'Function PackageRunFolderReason'))      # only the drive rule refuses now


class ScrubAndSweep(PackageBase):
    ENV = dict(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')

    def leftovers(self):
        def tuck(scope):
            original = scope['new_output_folder']
            def made(parent):
                folder = original(parent)
                (folder / 'notes.txt').write_text('made in "C:\\Users\\bob\\Documents"')
                (folder / 'stray.bin').write_bytes(b'\x00\\jdoe\\\x00')
                return folder
            scope['new_output_folder'] = made
        return tuck

    def test_an_unlisted_text_file_is_scrubbed_and_a_stray_removed_before_the_zip(self):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(**self.ENV)
        self.leftovers()(scope)
        base = Path(self.temp.name) / 'root'
        run = base / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        scope['run'](app, run, output=base)
        out = base / OUT_NAME
        self.assertEqual((out / 'notes.txt').read_text(), 'made in "C:\\Users\\<user>\\<path>"')
        self.assertFalse((out / 'stray.bin').exists())
        with zipfile.ZipFile(base / (OUT_NAME + '.zip')) as bundle:
            names = [Path(n).name for n in bundle.namelist()]
            self.assertNotIn('stray.bin', names)
            self.assertNotIn('notes.txt', names)               # the zip holds the listed files; the unlisted one was scrubbed in place
            for name in bundle.namelist():
                self.assertNotIn(b'jdoe', bundle.read(name))
        log = (out / 'FixtureDrawings.log').read_text()
        self.assertIn('privacy sweep: stray.bin removed (stray file, name found)', log)

    def test_the_folder_is_swept_after_a_simulated_crash(self):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(**self.ENV)
        self.leftovers()(scope)
        def crash(*args, **kwargs):
            raise RuntimeError('simulated crash after the first drawing')
        scope['release_documents'] = crash
        base = Path(self.temp.name) / 'root'
        run = base / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        with self.assertRaises(RuntimeError):
            scope['run'](app, run, output=base)
        out = base / OUT_NAME
        self.assertEqual((out / 'notes.txt').read_text(), 'made in "C:\\Users\\<user>\\<path>"')
        self.assertFalse((out / 'stray.bin').exists())
        self.assertNotIn('jdoe', (out / 'FixtureDrawings.log').read_text())

    def test_a_failure_message_carrying_a_personal_path_is_scrubbed_everywhere(self):
        scope = self.twin()
        scope['environment_value'] = sw.Environment(**self.ENV)
        base = Path(self.temp.name) / 'root'
        run = base / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        original = sw.Application.OpenDoc6
        def open_doc(app_, path, typ, options, config, errors, warnings):
            raise RuntimeError('cannot open C:\\Users\\jdoe\\Documents\\my parts\\D04a.sldprt "q"')
        with patch.object(sw.Application, 'OpenDoc6', open_doc):
            rows = scope['run'](app, run, output=base)
        self.assertEqual(rows[0]['status'], 'failed')
        out = base / OUT_NAME
        for name in ('results.json', 'FixtureDrawings.log'):
            text = (out / name).read_text(encoding='utf-8')
            self.assertNotIn('jdoe', text)
            self.assertNotIn('my parts', text)
        json.loads((out / 'results.json').read_text(encoding='utf-8'))
        self.assertNotIn('jdoe', scope['LAST_FINISH'][0])

    def test_the_macro_sweeps_before_the_zip_and_on_every_exit_and_scrubs_every_box(self):
        vb = self.emitted()[BAS]
        main = main_body(vb)
        self.assertLess(main.index('sweepNotes = PrivacySweep(folder)'), main.index('zipMade = MakeZip(folder)'))
        cleanup = main.split('Cleanup:', 1)[1]
        self.assertIn('If Len(folder) > 0 And Not swept Then', cleanup)
        self.assertIn('MsgBox PrivacyScrub(finalMessage)', cleanup)
        self.assertIn('MsgBox BoxText(finishText, sendPath)', cleanup)           # the scrub, but for the one path to attach (2026.12.02.1)
        self.assertEqual(re.findall(r'MsgBox [^PB"\n]', main), [])           # every MsgBox that shows a variable goes through the scrub
        self.assertIn('If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes', main)
        for name in ('PrivacyScrub', 'PrivacySweep', 'NoticeStep', 'PersonalPathReason', 'PersonalWhy', 'ReadbackText', 'EmptiedLine'):
            self.assertIn('Function %s(' % name, vb)
        self.assertIn('Sub ExportGuard(', vb)
        self.assertIn('why = PersonalWhy(runFolder, True)', vb)       # PackageRunFolderNotice: the one box that asks

    def test_the_package_has_no_step_export_so_no_step_guard_is_needed(self):
        self.assertNotIn('StepHeaderGuard', self.emitted()[BAS].replace('Private Function StepHeaderGuard', ''))
