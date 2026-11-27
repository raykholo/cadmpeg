"""A personal run folder is asked about, not refused: one OK/Cancel box names the rule that fired (never the path); OK draws and the output stays in
the neutral root; Cancel (or an unattended run) draws nothing. A run folder that is not a full path with a drive letter is still refused, with no box."""
import json
from pathlib import Path
import re

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS, BAS, OUT_NAME, RUN_NAME, PackageBase, drawings
from builders.tests.test_solidworks_round21_sm2021 import vba_body

WHY = 'a folder in its path contains your Windows user name'
BOX = ("The run folder looks personal: %s. Drawings store their part's full path, so these drawings would carry it. "
       'If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.' % WHY)


class PersonalRun(PackageBase):
    def go(self, answer, **flags):
        """Run on a run folder whose path holds the user name 'jdoe'. Returns (rows or the exception, boxes shown, app, base, log lines)."""
        scope = self.twin()
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\other', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        boxes = []

        def ask(text):
            boxes.append(text)
            return True if text.startswith('SolidWorks writes') else answer
        scope['ask_ok_cancel'] = ask
        base = Path(self.temp.name) / ('out%d' % len(getattr(self, 'ran', [])))
        self.ran = getattr(self, 'ran', []) + [1]
        run = Path(self.temp.name) / ('r%d' % len(self.ran)) / 'jdoe' / RUN_NAME
        run.mkdir(parents=True)
        (run / 'D04a.sldprt').write_text('part')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_drawing_models(app, ALL_DESIGNS, ['D04a'])
        self.scope = scope
        try:
            result = scope['run'](app, run, output=base)
        except scope['UserCancelled'] as exc:
            result = exc
        log = []
        if (base / OUT_NAME / 'FixtureDrawings.log').exists():
            log = [json.loads(line)['Err.Description'] for line in (base / OUT_NAME / 'FixtureDrawings.log').read_text().splitlines()]
        return result, boxes, app, base, log

    def test_ok_draws_everything_names_the_rule_and_logs_it(self):
        rows, boxes, app, base, log = self.go(True)
        self.assertEqual([(r['id'], r['status']) for r in rows], [('D11a', 'ok')])
        personal = [b for b in boxes if b.startswith('The run folder looks personal')]
        self.assertEqual(personal, [BOX])
        self.assertIn('run folder: personal (%s); drawing anyway on OK' % WHY, log)
        self.assertIn('output folder; the run folder is personal, see its option line', log[0])
        self.assertTrue((base / OUT_NAME / 'D11a.slddrw').is_file())          # the output is in the neutral output root, not beside the run

    def test_cancel_draws_nothing_and_says_why(self):
        exc, boxes, app, base, log = self.go(False)
        self.assertEqual(str(exc), 'Canceled at the run folder notice (run folder: personal (%s); cancelled). Nothing was drawn.' % WHY)
        self.assertEqual([b for b in boxes if b.startswith('The run folder looks personal')], [BOX])
        self.assertEqual([c for c in app.calls if c[0] in ('NewDocument', 'OpenDoc6')], [])
        self.assertFalse(base.exists())
        self.assertFalse([b for b in boxes if b.startswith('SolidWorks writes')])      # the user name notice is not reached

    def test_the_box_names_no_path(self):
        _, boxes, _, base, log = self.go(True)
        for text in [b for b in boxes if b.startswith('The run folder looks personal')] + [t for t in log if t.startswith('run folder: personal')]:
            self.assertNotIn('\\', text)
            self.assertNotIn('/', text)
            self.assertNotIn('jdoe', text)
            self.assertNotIn(self.temp.name, text)
            self.assertIsNone(re.search(r'\b[A-Za-z]:', text), text)

    def test_a_neutral_run_folder_shows_no_box_and_the_setup_line_is_unchanged(self):
        rows, app, out, entries, run = self.run_package()
        self.assertTrue(entries[0]['Err.Description'].endswith('personal-path check: passed (output folder and run folder)'))
        self.assertFalse([e for e in entries if e['Err.Description'].startswith('run folder: personal')])

    def test_a_run_folder_without_a_drive_letter_is_still_refused_with_no_box(self):
        scope = self.twin()
        scope['drive_path_required'] = lambda: True
        boxes = []
        scope['ask_ok_cancel'] = lambda text: boxes.append(text) or True
        app = sw.Application('26.5.0')
        with self.assertRaises(scope['PersonalPathError']) as caught:
            scope['run'](app, Path('FixtureBuilder\\' + RUN_NAME), output='C:\\Users\\Public\\Documents\\FixtureBuilder')
        self.assertIn('the folder must be a full path starting with a drive letter', str(caught.exception))
        self.assertEqual(boxes, [])
        self.assertEqual(app.calls, [])


class PrivateDrawings(PersonalRun):
    """After OK at the box, a PDF that carries the run folder's personal name is kept and marked private; with a run folder that is not personal the
    scan stays as strict as before."""

    def test_ok_keeps_the_pdf_and_marks_the_row_private(self):
        rows, boxes, app, base, log = self.go(True, pdf_extra=' /Author (jdoe)')
        self.assertEqual([(r['id'], r['status'], r.get('private')) for r in rows], [('D11a', 'ok', True)])
        self.assertEqual(rows[0]['files'], ['D11a.slddrw', 'D11a.pdf', 'D11a.dxf'])
        out = base / OUT_NAME
        self.assertIn('jdoe', (out / 'D11a.pdf').read_text())           # kept, not truncated by the final sweep either
        self.assertIn("kept private: carries the run folder's personal path, as agreed", log)
        self.assertTrue(json.loads((out / 'results.json').read_text())[0]['private'])
        finish = self.scope['LAST_FINISH'][0]
        self.assertIn('1 drawing is private: the run folder is a personal folder', finish)
        self.assertIn('keep them private (they are not published)', finish)
        self.assertNotIn('jdoe', finish)

    def test_ok_without_a_name_in_the_files_is_not_marked_private(self):
        rows, boxes, app, base, log = self.go(True)
        self.assertNotIn('private', rows[0])
        self.assertNotIn('is private', self.scope['LAST_FINISH'][0])

    def test_a_run_folder_that_is_not_personal_stays_strict(self):
        rows, app, out, entries, run = self.run_package(pdf_extra=' /Author (jdoe)')
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('privacy: pdf carried a personal name', rows[0]['error'])
        self.assertNotIn('private', rows[0])
        self.assertEqual(sorted(p.name for p in out.iterdir() if p.suffix in ('.pdf', '.slddrw', '.dxf')), [])

    def test_the_finish_text_says_the_package_reads_the_builder_run_folder(self):
        rows, app, out, entries, run = self.run_package()
        self.assertIn('The drawings package reads the builder run folder, so keep that folder.', self.finish)
        self.assertEqual(self.finish.splitlines()[0][:10], '1 drawing:')


class PersonalRunMacro(PackageBase):
    def test_the_macro_asks_once_with_the_same_text_and_refuses_only_the_drive_rule(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        body = vba_body(vb, 'Function PackageRunFolderNotice')
        self.assertIn('why = PersonalWhy(runFolder, True)', body)
        self.assertIn('MsgBox("The run folder looks personal: " & why & ". Drawings store their part\'s full path, so these drawings would carry it. '
                      'If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK', body)
        self.assertIn('note = "run folder: personal (" & why & "); drawing anyway on OK"', body)
        self.assertIn('note = "run folder: personal (" & why & "); cancelled"', body)
        self.assertNotIn('runFolder &', body.replace('PackageRunFolderNotice', ''))
        self.assertNotIn('personal folder', vba_body(vb, 'Function PackageRunFolderReason'))
        self.assertIn('If Not DriveRooted(runFolder) Then', vba_body(vb, 'Function PackageRunFolderReason'))
        main = vb.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
        self.assertEqual(main.count('PackageRunFolderNotice('), 1)
        self.assertIn('If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote', main)
        self.assertLess(main.index('PackageDescend('), main.index('PackageRunFolderNotice('))        # asked about the folder drawn from

    def test_the_macro_keeps_a_personal_pdf_after_ok_and_says_so(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        guard = vba_body(vb, 'Sub ExportGuard')
        self.assertIn('If privateRun And ext = "pdf" And problem = "carried a personal name" Then', guard)
        self.assertLess(guard.index('privateKept = True'), guard.index('Err.Raise 5, , "privacy: "'))
        self.assertIn('privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)', vb)
        self.assertIn('If ext = "pdf" And InStr(privateKeptNames, "|" & LCase$(fileName) & "|") > 0 Then Exit Sub', vb)
        self.assertIn('AppendLog folder, identity, "option", 0, 0, "kept private: carries the run folder\'s personal path, as agreed"', vb)
        self.assertIn('",""private"":true"', vb)
        finish = vba_body(vb, 'Function FinishMessage')
        self.assertIn('private: the run folder is a personal folder, so the drawings carry its personal path, as you agreed; keep ', finish)
        self.assertIn('The drawings package reads the builder run folder, so keep that folder.', finish)
