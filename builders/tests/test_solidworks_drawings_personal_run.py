"""A personal run folder is asked about, not refused: one OK/Cancel box names the rule that fired (never the path); OK draws and the output stays in
the neutral root; Cancel (or an unattended run) draws nothing. A run folder that is not a full path with a drive letter is still refused, with no box."""
import json
from pathlib import Path
import re
import zipfile
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS, BAS, OUT_NAME, RUN_NAME, PackageBase, drawings
from builders.tests.test_solidworks_round21_sm2021 import vba_body

WHY = 'a folder in its path contains your Windows user name'
SHARED = 'in the shared Public Documents folder, which other users of this computer can read'
BOX = ("The run folder looks personal: %s. Drawings store their part's full path, so these drawings would carry it. "
       'If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.' % WHY)


class PersonalRun(PackageBase):
    def go(self, answer, leaf='jdoe', nested=False, steps=None, parts=('D04a',), why=None, **flags):
        """Run on a run folder whose path holds the user name 'jdoe'. Returns (rows or the exception, boxes shown, app, base, log lines)."""
        scope = self.twin(steps)
        if why is not None:
            real = scope['personal_why']
            scope['personal_why'] = lambda path, identity=True: why if 'uncshare' in str(path) else real(path, identity)
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\zed', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        boxes = []

        def ask(text):
            boxes.append(text)
            return True if text.startswith('SolidWorks writes') else answer
        scope['ask_ok_cancel'] = ask
        base = Path(self.temp.name) / ('out%d' % len(getattr(self, 'ran', [])))
        self.ran = getattr(self, 'ran', []) + [1]
        run = Path(self.temp.name) / ('r%d' % len(self.ran)) / leaf / RUN_NAME
        chosen = run
        if nested:                      # the volunteer picks the outer folder, whose own name is the personal leaf
            chosen = run.parent
        run.mkdir(parents=True)
        for part in parts:
            (run / (part + ('.sldasm' if part == 'F10a' else '.sldprt'))).write_text('part')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_drawing_models(app, ALL_DESIGNS, list(parts))
        self.scope = scope
        try:
            result = scope['run'](app, chosen, output=base)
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
        self.assertTrue((base / (OUT_NAME + '-private') / 'D11a.slddrw').is_file())          # the output is in the neutral output root, not beside the run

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

    def zip_names(self, base):
        with zipfile.ZipFile(base / (OUT_NAME + '.zip')) as bundle:
            return sorted(bundle.namelist())

    def test_ok_keeps_the_pdf_marks_the_row_private_and_keeps_every_private_file_out_of_the_zip(self):
        rows, boxes, app, base, log = self.go(True, pdf_extra=' /Author (jdoe)')
        self.assertEqual([(r['id'], r['status'], r.get('private')) for r in rows], [('D11a', 'ok', True)])
        private = OUT_NAME + '-private'
        note = ' (kept in %s, %s; not in the zip and not published)' % (private, SHARED)
        self.assertEqual(rows[0]['files'], ['D11a.slddrw' + note, 'D11a.pdf' + note, 'D11a.dxf' + note])
        out = base / OUT_NAME
        self.assertEqual(sorted(p.name for p in (base / private).iterdir()), ['D11a.dxf', 'D11a.pdf', 'D11a.slddrw'])
        self.assertIn('jdoe', (base / private / 'D11a.pdf').read_text())
        self.assertEqual(sorted(p.name for p in out.iterdir()), ['FixtureDrawings.log', 'results.json'])
        self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))
        with zipfile.ZipFile(base / (OUT_NAME + '.zip')) as bundle:
            for name in bundle.namelist():
                self.assertNotIn(b'jdoe', bundle.read(name))
        self.assertIn('kept private: the run folder is personal, as agreed; moved to %s-private, %s; not in the zip and not published' % (OUT_NAME, SHARED), log)
        row = json.loads((out / 'results.json').read_text())[0]
        self.assertTrue(row['private'])
        self.assertEqual(row['files'], rows[0]['files'])
        finish = self.scope['LAST_FINISH'][0]
        self.assertIn('1 drawing (D11a) is in the folder %s, %s; it is not in the zip and not published. It carries a personal name or path (the run folder is personal, as you agreed).' % (private, SHARED), finish)
        self.assertNotIn('post this zip', finish)          # nothing publishable is left
        self.assertIn('Nothing else needs posting: the zip holds only results.json and the log, which hold no path', finish)
        self.assertNotIn('jdoe', finish)

    def test_a_needle_free_pdf_on_a_personal_run_is_private_and_moved_too(self):
        rows, boxes, app, base, log = self.go(True)          # nothing in the PDF names the user: the rule is the run folder, not the scan
        self.assertEqual([(r['id'], r['status'], r.get('private')) for r in rows], [('D11a', 'ok', True)])
        self.assertEqual(sorted(p.name for p in (base / (OUT_NAME + '-private')).iterdir()), ['D11a.dxf', 'D11a.pdf', 'D11a.slddrw'])
        self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))
        self.assertIn('is in the folder %s-private' % OUT_NAME, self.scope['LAST_FINISH'][0])

    def test_rules_that_name_nobody_make_everything_private_too(self):
        cases = (('a OneDrive folder', 'OneDrive - Acme', None), ('another user\'s Users folder', 'Users/mary', None),
                 ('a UNC share', 'uncshare', 'it is on a network share (a \\\\server\\share path)'))
        for label, leaf, why in cases:
            with self.subTest(rule=label):
                rows, boxes, app, base, log = self.go(True, leaf=leaf, why=why)
                self.assertEqual([(r['id'], r['status'], r.get('private')) for r in rows], [('D11a', 'ok', True)], rows)
                self.assertEqual(sorted(p.name for p in (base / (OUT_NAME + '-private')).iterdir()), ['D11a.dxf', 'D11a.pdf', 'D11a.slddrw'])
                self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))

    def test_a_mixed_run_zips_only_the_results_and_the_log(self):
        rows, boxes, app, base, log = self.go(True, steps='spec', parts=('D04a', 'P03a', 'F04a'))
        made = [r for r in rows if r['status'] == 'ok']
        self.assertGreaterEqual(len(made), 2)
        self.assertTrue(all(r.get('private') for r in made))
        self.assertTrue(any(r['status'] == 'skipped' for r in rows))          # a row that made no files is not private and has none
        self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))
        self.assertEqual(sorted(p.name for p in (base / OUT_NAME).iterdir()), ['FixtureDrawings.log', 'results.json'])
        self.assertEqual(len(list((base / (OUT_NAME + '-private')).iterdir())), 3 * len(made))

    def test_a_failed_move_fails_the_row_and_leaves_no_file_to_zip(self):
        original = Path.replace

        def replace(path, target):
            if Path(target).parent.name.endswith('-private'):
                raise PermissionError('Permission denied')
            return original(path, target)
        with patch.object(Path, 'replace', replace):
            rows, boxes, app, base, log = self.go(True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertNotIn('private', rows[0])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))
        self.assertEqual(sorted(p.name for p in (base / OUT_NAME).iterdir()), ['FixtureDrawings.log', 'results.json'])

    def test_a_removal_that_fails_after_a_failed_move_blocks_the_zip(self):
        original, unlink = Path.replace, Path.unlink

        def replace(path, target):
            if Path(target).parent.name.endswith('-private'):
                raise PermissionError('Permission denied')
            return original(path, target)

        def locked(path, missing_ok=False):
            if path.suffix == '.pdf':
                raise PermissionError('Permission denied')
            return unlink(path, missing_ok=missing_ok)
        with patch.object(Path, 'replace', replace), patch.object(Path, 'unlink', locked):
            rows, boxes, app, base, log = self.go(True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('removing the files failed: Permission denied (D11a.pdf)', rows[0]['error'])
        self.assertFalse((base / (OUT_NAME + '.zip')).exists())              # a private file is still in the folder: no zip
        finish = self.scope['LAST_FINISH'][0]
        self.assertIn('The zip was not made because these private files could not be moved out of the output folder or removed: D11a.pdf; nothing was sent.', finish)
        self.assertNotIn('post this zip', finish)

    def test_the_log_never_names_a_personal_run_folder(self):
        leaf = 'OneDrive - Acme'
        for nested in (False, True):
            with self.subTest(nested=nested):
                run_leaf = leaf if nested else leaf
                rows, boxes, app, base, log = self.go(True, leaf=run_leaf, nested=nested)
                self.assertTrue(rows)
                text = '\n'.join(log) + (base / OUT_NAME / 'results.json').read_text() + self.scope['LAST_FINISH'][0]
                self.assertNotIn('Acme', text)
                self.assertNotIn('OneDrive -', text)
                if nested:
                    self.assertIn('run folder: (personal, name not logged) holds no part files but one folder, (personal, name not logged), that does', text)
                self.assertTrue(log[0].startswith('SolidWorks revision 26.5.0; run folder (personal, name not logged); output folder'))
        # A neutral run still names its folder.
        rows, app, out, entries, run = self.run_package()
        self.assertIn('run folder %s;' % RUN_NAME, entries[0]['Err.Description'])

    def test_a_private_row_beside_a_publishable_one_still_offers_the_zip(self):
        scope = self.twin()
        message = scope['finish_message']([dict(id='D11a', status='ok', files=['x'], private=True), dict(id='D12a', status='ok', files=['D12a.pdf'])],
                                          Path('C:/out') / (OUT_NAME + '.zip'))
        self.assertIn('Next: post this zip', message)
        self.assertIn('1 drawing (D11a) is in the folder %s-private' % OUT_NAME, message)

    def test_a_dxf_failure_leaves_no_file_anywhere_and_no_private_row(self):
        rows, boxes, app, base, log = self.go(True, pdf_extra=' /Author (jdoe)', dxf_missing=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertNotIn('private', rows[0])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(sorted(p.name for p in (base / OUT_NAME).iterdir()), ['FixtureDrawings.log', 'results.json'])
        self.assertFalse((base / (OUT_NAME + '-private')).exists())
        self.assertEqual(self.zip_names(base), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))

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

    def test_the_macro_keeps_a_personal_pdf_after_ok_moves_it_out_of_the_zip_and_says_so(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        guard = vba_body(vb, 'Sub ExportGuard')
        self.assertIn('If privateRun And ext = "pdf" And problem = "carried a personal name" Then', guard)
        self.assertLess(guard.index('privateKept = True'), guard.index('Err.Raise 5, , "privacy: "'))
        self.assertIn('privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)', vb)
        self.assertNotIn('privateKeptNames', vb)          # a kept file is moved out of the zipped folder at once, so the sweep never needs an exemption
        run = vba_body(vb, 'Sub RunPackage')
        self.assertLess(run.index('AttemptPackage index, folder'), run.index('files = PackageMovePrivate(folder, identity)'))
        self.assertIn('moved to " & fs.GetFileName(folder) & "-private, in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published"', run)
        move = vba_body(vb, 'Function PackageMovePrivate')
        self.assertIn('target = folder & "-private"', move)
        self.assertIn('fs.MoveFile fs.BuildPath(folder, identity & CStr(extension)), fs.BuildPath(target, identity & CStr(extension))', move)
        self.assertIn('" (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"', move)
        self.assertIn('",""private"":true"', vb)
        finish = vba_body(vb, 'Function FinishMessage')
        self.assertIn('-private, in the shared Public Documents folder, which other users of this computer can read; ', finish)
        self.assertIn('not in the zip and not published. ', finish)
        self.assertIn('If Len(privateStuck) > 0 Then', finish)
        self.assertIn('could not be moved out of the output folder or removed: " & privateStuck', finish)
        self.assertIn('a personal name or path (the run folder is personal, as you agreed).', finish)
        self.assertIn('ElseIf zipMade And privateCount > 0 And made = privateCount Then', finish)
        self.assertIn('Nothing else needs posting: the zip holds only results.json and the log, which hold no path', finish)
        self.assertIn('The drawings package reads the builder run folder, so keep that folder.', finish)
        # EVERY row that made files is private on a personal run, whatever the PDF scan says; a stuck file blocks the zip.
        self.assertIn('If privateRun Then', run[run.index('AttemptPackage index, folder'):])
        self.assertNotIn('If privateKept Then', run)
        self.assertIn('If privateRun Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed', run)
        main = vb.split('Public Sub main()', 1)[1].split('\nEnd Sub', 1)[0]
        self.assertIn('If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)', main)
        self.assertIn('IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder))', main)
        self.assertIn('hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)', main)
        self.assertIn('runFolder = PackageDescend(chosenFolder, descendNote, hideNames)', main)
        self.assertIn('shownOwn = "(personal, name not logged)"', vba_body(vb, 'Function PackageDescend'))
        # On a personal run the folder must hold exactly results.json and the log before ANY zip route runs: both Compress-Archive tries and the
        # Shell.Application fallback zip the whole folder (fixtures lead re-review of 6e352c4: ZipWithShell had no guard).
        make = vba_body(vb, 'Function MakeZip')
        guard = make.index('extra = PrivateRunExtra(folder)')
        self.assertLess(guard, make.index('If ZipPowerShell(folder, errorFile)'))
        self.assertLess(guard, make.index('If ZipWithShell(folder)'))
        self.assertIn('If privateRun Then', make[:guard])
        self.assertIn('MakeZip = False', make[guard:make.index('If ZipPowerShell(folder, errorFile)')])
        extra = vba_body(vb, 'Function PrivateRunExtra')
        for text in ('If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then', 'fs.GetFolder(folder).SubFolders', 'On Error GoTo unreadable',
                     'PrivateRunExtra = "a folder that could not be listed"'):
            self.assertIn(text, extra)
        self.assertNotIn('privateRun', vba_body(vb, 'Function ZipPowerShell'))        # the whole folder, so the zip layout is <folder>/ as in the twin
        self.assertEqual(vb.count("sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)"), 2)

    def test_a_close_failure_is_added_after_the_original_error_in_the_macro(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        run = vba_body(vb, 'Sub RunPackage')
        tail = run[run.index('CleanupFailed:'):]
        self.assertIn('If Len(message) > 0 Then', tail)
        self.assertIn('message = message & "; then closing failed: " & failureStep', tail)
