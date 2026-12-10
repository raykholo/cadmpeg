"""2026.12.01.2: the zip is copied to the Desktop and selected in Explorer ("Attach this file in the DM:"), the builder can run in parts (a part builds
about 20 recipes in its own folder), and a recipe that runs over 120 s is stopped at its next step and remembered.

The Python twin runs against the mock (a MockDesktop: a folder, an empty SpecialFolders, a Desktop that cannot be written); the macros are checked
by their text, as the other VBA tests are. Run with TMPDIR set; no CAD or pywin32 needed.
"""
import json
import os
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import ALL_DESIGNS, OUT_NAME, PackageBase
from builders.tests.test_solidworks_drawings_personal_run import PersonalRun
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

DIST = Path(__file__).resolve().parents[1] / 'dist' / 'solidworks'
NO_TEMPLATES = {6: '', 8: '', 9: '', 10: ''}
ATTACH = 'Attach this file in the DM:'
REVISION = '34.4.0'          # SolidWorks 2026, build '4-0'
BUILD = '4-0'


def vba(text, header):
    """The body of a VBA procedure (from its header line to End Sub / End Function), line numbers and all."""
    start = text.index(header)
    end = min(i for i in (text.find('\nEnd Sub', start), text.find('\nEnd Function', start)) if i >= 0)
    return text[start:end]


class Base(Round4Base):
    """A builder run into temp folders with a mock Desktop."""

    def setUp(self):
        super().setUp()
        self.scope['COPY_ZIP_TO_DESKTOP'] = True
        self.parent = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR']))
        self.desktop = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR']))
        sw.desktop.folder = self.desktop
        self.addCleanup(lambda: __import__('shutil').rmtree(self.parent, ignore_errors=True))
        self.addCleanup(lambda: __import__('shutil').rmtree(self.desktop, ignore_errors=True))

    def go(self, ids=None, designs=None, mode='left', part=None, previous=None, **flags):
        chosen = designs if designs is not None else [d for d in self.designs if d['id'] in ids]
        self.scope['DESIGNS'] = chosen
        app = sw.Application(REVISION)
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        self.last_app = app
        rows = self.scope['run'](app, str(self.parent), mode, previous, part)
        folders = sorted(p for p in self.parent.iterdir() if p.is_dir())
        self.folder = folders[-1]
        self.log = [json.loads(line) for line in (self.folder / 'FixtureBuilder.log').read_text().splitlines()]
        self.text = [e['Err.Description'] for e in self.log]
        return rows

    def zip_of(self, folder=None):
        folder = folder or self.folder
        return self.parent / (folder.name + '.zip')


class DesktopCopy(Base):
    def test_a_checked_zip_is_copied_and_only_the_zip(self):
        self.go(['P01a'])
        archive = self.zip_of()
        copy = self.desktop / archive.name
        self.assertTrue(copy.is_file())
        self.assertEqual(copy.read_bytes(), archive.read_bytes())
        self.assertEqual([p.name for p in self.desktop.iterdir()], [archive.name])          # no folder, no files, nothing else
        self.assertEqual(self.scope['LAST_ZIP'], [archive])
        self.assertEqual(self.scope['LAST_SEND'], [copy])
        self.assertEqual(sw.desktop.asked, ['WScript.Shell.SpecialFolders(Desktop)'] * 2 + ['FileSystemObject.CopyFile'])          # the preflight asks once, the copy once
        self.assertEqual(sw.desktop.copies, [(str(archive), str(copy))])

    def test_the_box_text_names_the_file_to_attach_on_its_own_line(self):
        self.go(['P01a'])
        finish = self.scope['LAST_FINISH'][0]
        self.assertEqual(finish.splitlines()[-2:], [ATTACH, str(self.scope['LAST_SEND'][0])])
        self.assertEqual(finish.splitlines()[0], '1 recipe: 1 built, 0 failed, 0 not scripted (details in FixtureBuilder.log).')
        self.assertNotIn('Next: send this zip', finish)

    def test_the_log_says_copied_without_a_path_and_the_finish_line_has_no_desktop_path(self):
        self.go(['P01a'])
        self.assertIn('copied to the Desktop', self.text)
        everything = (self.folder / 'FixtureBuilder.log').read_text() + (self.folder / 'results.json').read_text()
        self.assertNotIn(str(self.desktop), everything)
        finish = next(t for t in self.text if t.startswith('1 recipe: '))
        self.assertIn(ATTACH + '\n<Desktop>\\' + self.zip_of().name, finish)
        self.assertNotIn(str(self.desktop), finish)

    def test_the_copy_is_what_the_zip_holds(self):
        self.go(['P01a'])
        with zipfile.ZipFile(self.desktop / self.zip_of().name) as bundle:
            names = sorted(bundle.namelist())
        self.assertEqual(names, sorted(self.folder.name + '/' + n for n in ('FixtureBuilder.log', 'P01a.sldprt', 'P01a.step', 'results.json')))

    def test_an_empty_special_folders_falls_back_to_the_shell_namespace(self):
        sw.desktop.special_folders_empty = True
        self.go(['P01a'])
        self.assertEqual(sw.desktop.asked[-3:], ['WScript.Shell.SpecialFolders(Desktop)', 'Shell.Application.Namespace(0)', 'FileSystemObject.CopyFile'])
        self.assertTrue((self.desktop / self.zip_of().name).is_file())

    def test_the_namespace_is_not_asked_when_special_folders_answers(self):
        self.go(['P01a'])
        self.assertNotIn('Shell.Application.Namespace(0)', sw.desktop.asked)

    def test_a_desktop_that_cannot_be_written_leaves_the_zip_where_it_is_and_says_why(self):
        sw.desktop.writable = False
        self.go(['P01a'])
        self.assertEqual(list(self.desktop.iterdir()), [])
        self.assertTrue(self.zip_of().is_file())
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])
        self.assertTrue(any(t.startswith('Desktop copy: not made (') and 'Permission denied' in t and t.endswith('the zip stays in the output folder') for t in self.text), self.text)
        self.assertNotIn('copied to the Desktop', self.text)
        finish = self.scope['LAST_FINISH'][0]
        self.assertEqual(finish.splitlines()[-2:], [ATTACH, str(self.zip_of())])
        self.assertNotIn('<Desktop>', finish)

    def test_no_desktop_at_all_keeps_the_zip_where_it_is(self):
        sw.desktop.folder = None
        self.go(['P01a'])
        self.assertTrue(any('Windows names no Desktop folder' in t for t in self.text), self.text)
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])
        self.assertEqual(sw.desktop.copies, [])

    def test_a_desktop_folder_that_is_missing_keeps_the_zip_where_it_is(self):
        sw.desktop.folder = self.desktop / 'gone'
        self.go(['P01a'])
        self.assertTrue(any('the Desktop folder is missing' in t for t in self.text), self.text)
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])
        self.assertFalse((self.desktop / 'gone').exists())

    def test_a_partial_copy_is_removed_and_the_zip_is_the_file(self):
        sw.desktop.partial_copy = True
        self.go(['P01a'])
        self.assertEqual(list(self.desktop.iterdir()), [])
        self.assertTrue(any('the copy is not the same size' in t for t in self.text), self.text)
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])

    def test_the_desktop_is_never_built_from_the_profile(self):
        # A computer whose Windows answers nothing gets nothing: no USERPROFILE\\Desktop guess.
        sw.desktop.folder = None
        home = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR']))
        self.addCleanup(lambda: __import__('shutil').rmtree(home, ignore_errors=True))
        (home / 'Desktop').mkdir()
        self.scope['environment_value'] = sw.Environment(USERPROFILE=str(home), USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        self.go(['P01a'])
        self.assertEqual(list((home / 'Desktop').iterdir()), [])
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])

    def test_a_zip_that_could_not_be_made_is_not_copied_and_the_folder_is_the_next_step(self):
        with patch.dict(self.scope, {'make_zip': lambda *args: False}):
            self.go(['P01a'])
        self.assertEqual(sw.desktop.copies, [])
        self.assertNotIn('FileSystemObject.CopyFile', sw.desktop.asked)
        self.assertEqual(self.scope['LAST_SEND'], [])
        self.assertEqual(self.scope['LAST_ZIP'], [])
        self.assertIn('Send to > Compressed (zipped) folder', self.scope['LAST_FINISH'][0])
        self.assertNotIn(ATTACH, self.scope['LAST_FINISH'][0])

    def test_a_folder_the_sweep_could_not_list_is_never_copied(self):
        def failing(folder, failures):
            raise PermissionError(13, 'access denied')
        with patch.dict(self.scope, {'sweep_list': failing}):
            self.go(['P01a'])
        self.assertEqual(sw.desktop.copies, [])
        self.assertNotIn('FileSystemObject.CopyFile', sw.desktop.asked)
        self.assertEqual(list(self.desktop.iterdir()), [])
        self.assertEqual(self.scope['LAST_SEND'], [])

    def test_a_private_file_kept_in_place_means_no_zip_and_no_copy(self):
        self.scope['private_stuck'].append('x.pdf')
        archive = self.parent / 'a.zip'
        archive.write_bytes(b'x' * 100)
        folder = self.parent / 'a'
        folder.mkdir()
        self.assertIsNone(self.scope['copy_to_desktop'](folder, archive))
        self.assertEqual(sw.desktop.copies, [])
        self.assertNotIn('FileSystemObject.CopyFile', sw.desktop.asked)

    def test_only_a_zip_that_holds_something_is_copied(self):
        folder = self.parent / 'a'
        folder.mkdir()
        for name, data in (('empty.zip', b'x' * 22), ('missing.zip', None), ('plain.txt', b'x' * 100)):
            archive = self.parent / name
            if data is not None:
                archive.write_bytes(data)
            self.assertIsNone(self.scope['copy_to_desktop'](folder, archive), name)
        self.assertEqual(sw.desktop.copies, [])
        self.assertNotIn('FileSystemObject.CopyFile', sw.desktop.asked)
        self.assertEqual(list(self.desktop.iterdir()), [])

    def test_a_skipped_only_run_still_has_a_zip_and_a_copy(self):
        previous = self.parent / 'FixtureBuilder-SolidWorks-0.0.1'
        previous.mkdir()
        (previous / 'results.json').write_text(json.dumps([dict(id='P01a', status='ok', error='', files=[], app='SolidWorks', version='2026', build=BUILD)]))
        rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'skipped_built')
        self.assertTrue((self.desktop / self.zip_of().name).is_file())


class FinishText(Base):
    def test_the_texts(self):
        finish = self.scope['finish_message']
        rows = [{'status': 'ok'}] * 2
        head = '2 recipes: 2 built, 0 failed, 0 not scripted (details in FixtureBuilder.log).'
        self.assertEqual(finish(rows, 'C:/d/a.zip'), head + '\n' + ATTACH + '\nC:/d/a.zip')
        self.assertEqual(finish(rows, 'C:/d/a.zip', True, 'C:/o/a', [3, 9]),
                         head + '\nPart 3 of 9 done. ' + ATTACH + '\nC:/d/a.zip\nThen run the macro again for part 4.')
        self.assertEqual(finish(rows, 'C:/d/a.zip', True, 'C:/o/a', [9, 9]), head + '\nPart 9 of 9 done. ' + ATTACH + '\nC:/d/a.zip\nThat was the last part.')
        self.assertIn('Send to > Compressed (zipped) folder', finish(rows, 'C:/d/a.zip', False, 'C:/o/a', [3, 9]))


class Parts(Base):
    def test_the_recipe_list_is_cut_into_chunks_of_about_twenty(self):
        count, chunks = self.scope['part_plan']()
        total = len(self.scope['DESIGNS'])
        self.assertEqual(count, -(-total // self.scope['PART_SIZE']))
        self.assertEqual(sum(len(c) for c in chunks), total)
        self.assertLessEqual(max(map(len, chunks)) - min(map(len, chunks)), 1)
        self.assertEqual([d['id'] for c in chunks for d in c], [d['id'] for d in self.scope['DESIGNS']])           # the list's own order
        self.assertTrue(all(17 <= len(c) <= 20 for c in chunks), [len(c) for c in chunks])
        self.assertEqual(self.scope['part_plan'](self.scope['DESIGNS'][:1])[0], 1)
        self.assertEqual(self.scope['part_plan'](self.scope['DESIGNS'][:21])[0], 2)

    def small(self, count=45):
        return self.designs[:count]

    def test_a_part_builds_only_its_recipes_in_its_own_folder_and_marks_the_rows(self):
        designs = self.small()
        count, chunks = self.scope['part_plan'](designs)
        self.assertEqual(count, 3)
        rows = self.go(designs=designs, part=2)
        wanted = [d['id'] for d in chunks[1]]
        self.assertEqual([r['id'] for r in rows], wanted)
        self.assertTrue(all(r['part'] == 2 and r['parts'] == 3 for r in rows))
        self.assertEqual(self.folder.name, 'FixtureBuilder-SolidWorks-%s-part2of3' % self.scope['BUILDER_VERSION'])
        self.assertEqual(json.loads((self.folder / 'results.json').read_text()), rows)
        self.assertEqual(self.scope['LAST_PART'], [2, 3])
        # the first lines say which part and which recipes; the summary has a part line too
        self.assertEqual(self.text[1], 'part 2 of 3, recipes %s..%s' % (wanted[0], wanted[-1]))
        self.assertIn('part 2 of 3, recipes %s..%s' % (wanted[0], wanted[-1]), [t for e, t in zip(self.log, self.text) if e['step'] == 'summary'])
        # the zip is this part's folder
        with zipfile.ZipFile(self.zip_of()) as bundle:
            self.assertTrue(all(n.startswith(self.folder.name + '/') for n in bundle.namelist()))
            self.assertEqual(json.loads(bundle.read(self.folder.name + '/results.json')), json.loads(json.dumps(rows)))
        self.assertTrue((self.desktop / self.zip_of().name).is_file())

    def test_the_box_says_which_part_and_what_comes_next(self):
        designs = self.small()
        self.go(designs=designs, part=1)
        finish = self.scope['LAST_FINISH'][0]
        self.assertIn('Part 1 of 3 done. ' + ATTACH + '\n' + str(self.desktop / self.zip_of().name) + '\nThen run the macro again for part 2.', finish)
        self.go(designs=designs, part=3)
        self.assertTrue(self.scope['LAST_FINISH'][0].endswith('\nThat was the last part.'))

    def test_a_run_of_everything_has_no_part_keys_and_the_plain_folder_name(self):
        rows = self.go(['P01a'])
        self.assertTrue(all('part' not in r and 'parts' not in r for r in rows))
        self.assertEqual(self.folder.name, 'FixtureBuilder-SolidWorks-' + self.scope['BUILDER_VERSION'])
        self.assertEqual(self.scope['LAST_PART'], [])

    def test_a_part_out_of_range_is_refused_before_anything_is_made(self):
        self.scope['DESIGNS'] = self.small()
        app = sw.Application(REVISION)
        for part in (0, 4):
            with self.assertRaises(ValueError):
                self.scope['run'](app, str(self.parent), 'left', None, part)
        self.assertEqual(list(self.parent.iterdir()), [])

    def test_a_recipe_another_chunk_holds_is_built_again_in_the_part_that_needs_it(self):
        assembly = next(d for d in self.designs if d['scripted'] and any(o['kind'] == 'assembly' and 'recipe' in o.get('insert', {}) for o in d['ops']))
        needs = [o['insert']['recipe'] for o in assembly['ops'] if o['kind'] == 'assembly' and 'insert' in o]
        by_id = {d['id']: d for d in self.designs}
        fillers = [d for d in self.designs if d['scripted'] and d['id'] not in needs and d['id'] != assembly['id'] and
                   not any(o['kind'] in ('assembly', 'drawing') for o in d['ops'])][:40]
        designs = [by_id[n] for n in needs] + fillers + [assembly]
        count, _ = self.scope['part_plan'](designs)
        todo, (first, last), added = self.scope['part_designs'](count, designs)
        self.assertEqual(last, assembly['id'])
        self.assertEqual(added, list(dict.fromkeys(needs)))
        ids = [d['id'] for d in todo]
        self.assertLess(max(ids.index(n) for n in needs), ids.index(assembly['id']))
        rows = self.go(designs=designs, part=count)
        by_row = {r['id']: r for r in rows}
        self.assertEqual(by_row[assembly['id']]['status'], 'ok', by_row[assembly['id']])
        for need in needs:
            self.assertEqual(by_row[need]['status'], 'ok')
            self.assertEqual(by_row[need]['part'], count)
        self.assertTrue(any(t.startswith('part %d of %d, recipes %s..%s; plus %d needed from other parts: ' % (count, count, first, last, len(added))) for t in self.text), self.text[:3])

    def test_only_what_has_not_built_yet_still_works_inside_a_part(self):
        designs = self.small()
        _, chunks = self.scope['part_plan'](designs)
        inside, outside = chunks[0][0]['id'], chunks[1][0]['id']
        earlier = self.parent / 'FixtureBuilder-SolidWorks-0.0.1-part1of3'
        earlier.mkdir()
        row = lambda i: dict(id=i, status='ok', error='', files=[], app='SolidWorks', version='2026', build=BUILD)
        (earlier / 'results.json').write_text(json.dumps([row(inside), row(outside)]))
        rows = self.go(designs=designs, part=1)
        by_row = {r['id']: r for r in rows}
        self.assertEqual(by_row[inside]['status'], 'skipped_built')
        self.assertEqual(by_row[inside]['part'], 1)
        self.assertNotIn(outside, by_row)                              # another part's recipe is neither built nor listed
        full = self.go(designs=designs, part=1, mode='full')
        self.assertEqual({r['status'] for r in full if r['id'] == inside}, {'ok'})

    def test_rows_stay_readable_by_the_portal(self):
        # The portal's ResultRow ignores keys it does not know: the old keys are all still there.
        rows = self.go(designs=self.small(), part=1)
        for row in rows:
            for key in ('id', 'status', 'error', 'files', 'app', 'version', 'build', 'mitigations', 'seconds'):
                self.assertIn(key, row)
            self.assertIsInstance(row['part'], int)
            self.assertIsInstance(row['parts'], int)


class Budget(Base):
    SLOW = 'P02a'
    NEXT = 'P03a'

    def clocked(self, slow=(), seconds=130):
        clock = sw.Clock()
        original = sw.Application.NewDocument

        def new_document(app, *args):
            if self.scope['current_identity'] in slow:
                clock.now += seconds
            return original(app, *args)
        self.scope['time'] = clock
        return patch.object(sw.Application, 'NewDocument', new_document)

    def test_a_slow_recipe_is_stopped_at_its_next_step_and_the_next_one_runs(self):
        with self.clocked([self.SLOW]):
            rows = self.go([self.SLOW, self.NEXT], mode='left')
        by_row = {r['id']: r for r in rows}
        self.assertEqual(by_row[self.SLOW]['status'], 'failed')
        self.assertRegex(by_row[self.SLOW]['error'], r'^time budget: over 120 s at P02a: ')
        self.assertEqual(by_row[self.SLOW]['files'], [])
        self.assertEqual(by_row[self.NEXT]['status'], 'ok')
        self.assertFalse(list(self.folder.glob(self.SLOW + '.*')))                            # its partial files are cleaned as for any failure
        self.assertTrue((self.folder / (self.NEXT + '.step')).is_file())
        self.assertTrue(any(t.startswith('stopped P02a: time budget: over 120 s at ') for t in self.text), self.text)

    def test_a_recipe_under_its_budget_is_not_touched(self):
        with self.clocked([self.SLOW], seconds=100):
            rows = self.go([self.SLOW])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertFalse((self.folder / 'overbudget.txt').exists())

    def test_the_stop_is_remembered_and_a_later_run_skips_the_recipe(self):
        with self.clocked([self.SLOW]):
            self.go([self.SLOW, self.NEXT])
        first = self.folder
        line = (first / 'overbudget.txt').read_text().rstrip('\n').split('\t')
        self.assertEqual(line, [self.SLOW, '-', 'time budget', '2026', BUILD])
        rows = self.go([self.SLOW, self.NEXT], mode='left')
        by_row = {r['id']: r for r in rows}
        self.assertEqual(by_row[self.SLOW]['status'], 'failed')
        self.assertEqual(by_row[self.SLOW]['error'], 'went over the 120 s time budget in %s on this SolidWorks version and build; skipped (run mode full tries it again)' % first.name)
        self.assertEqual([c for c in self.log if c['step'] == 'time budget' and 'known over time budget' in c['Err.Description']][0]['Err.Description'],
                         'known over time budget (overbudget.txt): %s (in %s)' % (self.SLOW, first.name))
        self.assertEqual(by_row[self.NEXT]['status'], 'skipped_built')             # (it built in the first run)
        self.assertFalse((self.folder / 'overbudget.txt').exists())                 # a skip is not a new stop

    def test_run_mode_full_tries_it_again(self):
        with self.clocked([self.SLOW]):
            self.go([self.SLOW])
        rows = self.go([self.SLOW], mode='full')
        self.assertEqual(rows[0]['status'], 'ok')

    def test_another_solidworks_build_is_not_skipped(self):
        with self.clocked([self.SLOW]):
            self.go([self.SLOW])
        old = self.folder
        (old / 'overbudget.txt').write_text('\t'.join((self.SLOW, '-', 'time budget', '2025', BUILD)) + '\n')
        rows = self.go([self.SLOW])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue(any('recorded on SolidWorks 2025 build 4-0, not this one, so not skipped' in t for t in self.text), self.text)

    def test_a_probe_recipe_goes_no_further_than_its_first_candidate(self):
        with self.clocked(['P04d']):
            rows = self.go(['P04d', self.NEXT])
        by_row = {r['id']: r for r in rows}
        row = by_row['P04d']
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^time budget: over 120 s at ')
        self.assertEqual(len(row['probes']), 1)                                      # no further candidates
        self.assertIsNone(row['probe_kept'])
        self.assertEqual(by_row[self.NEXT]['status'], 'ok')
        self.assertTrue((self.folder / 'overbudget.txt').exists())

    def test_a_ladder_that_swallows_the_stop_is_stopped_at_its_next_step(self):
        scope = self.scope
        scope['budget_begin']()
        scope['time'] = sw.Clock()
        scope['budget']['start'] = scope['time'].now - 130
        try:
            for _ in range(3):
                with self.assertRaises(scope['BudgetExceeded']) as caught:
                    scope['set_step']('SaveAs')
                self.assertIn('time budget: over 120 s at ', str(caught.exception))
        finally:
            scope['budget_end']()
        scope['set_step']('SaveAs')                         # the clean-up after the stop runs freely


class Macros(Base):
    @classmethod
    def setUpClass(cls):
        cls.bas = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        cls.drawings = (DIST / 'FixtureDrawings.bas').read_text(encoding='utf-8')
        cls.launcher = (DIST / 'FixtureLauncher.bas').read_text(encoding='utf-8')

    def test_the_desktop_is_asked_of_windows_and_never_built_from_the_profile(self):
        for name, text in (('builder', self.bas), ('drawings', self.drawings)):
            body = vba(text, 'Private Function DesktopFolder(')
            self.assertIn('CreateObject("WScript.Shell").SpecialFolders("Desktop")', body, name)
            self.assertIn('CreateObject("Shell.Application").Namespace(0).Self.Path', body, name)
            self.assertLess(body.index('SpecialFolders'), body.index('Namespace(0)'), name)
            code = '\n'.join(l for l in body.splitlines() if not re.match(r"^\d*\s*'", l))
            self.assertNotRegex(code, r'USERPROFILE|Environ|EnvText|\\Desktop', name)

    def test_only_the_checked_zip_is_copied(self):
        for name, text in (('builder', self.bas), ('drawings', self.drawings)):
            body = vba(text, 'Private Function CopyToDesktop(')
            self.assertEqual(len(re.findall(r'\.CopyFile ', body)), 1, name)
            self.assertIn('fs.CopyFile zipPath, target, True', body, name)
            self.assertNotIn('CopyFolder', body, name)
            for guard in ('sweepListFailed', 'Len(privateStuck) > 0', '".zip"', 'ZipReady(zipPath)'):
                self.assertIn(guard, body, name)
            self.assertNotIn('CopyFile', text.replace(body, ''), name)          # nowhere else

    def test_main_copies_after_the_zip_and_logs_without_the_path(self):
        for name, text, log in (('builder', self.bas, 'FixtureBuilder'), ('drawings', self.drawings, 'FixtureDrawings')):
            main = vba(text, 'Public Sub main()')
            self.assertLess(main.index('MakeZip(folder)'), main.index('PlaceOnDesktop(folder)'), name)
            self.assertIn('If zipMade Then', main[main.index('PlaceOnDesktop(folder)') - 80:main.index('PlaceOnDesktop(folder)')], name)
            self.assertIn('AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")', main, name)
            self.assertNotRegex(main, r'AppendLog folder, "setup", "finish", 0, 0, finishText', name)
            self.assertIn('MsgBox BoxText(finishText, sendPath)', main, name)
            self.assertNotIn('MsgBox PrivacyScrub(finishText)', main, name)
            self.assertIn('explorer.exe /select,""" & sendPath & """"', main, name)
            self.assertIn('explorer.exe """ & folder & """"', main, name)               # the folder when no zip was made
        place = vba(self.bas, 'Private Function PlaceOnDesktop(')
        self.assertIn('"copied to the Desktop"', place)
        self.assertIn('"Desktop copy: not made ("', place)
        log_text = vba(self.bas, 'Private Function FinishLogText(')
        self.assertIn('"<Desktop>\\"', log_text)

    def test_the_box_keeps_one_path_and_scrubs_the_rest(self):
        for name, text in (('builder', self.bas), ('drawings', self.drawings), ('launcher', self.launcher)):
            body = vba(text, 'Private Function BoxText(')
            self.assertIn('PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))', body, name)

    def test_the_finish_texts_in_the_macros(self):
        body = vba(self.bas, 'Private Function FinishMessage(')
        for piece in ('"Attach this file in the DM:"', '" done. Attach this file in the DM:"', '"Then run the macro again for part "', '"That was the last part."'):
            self.assertIn(piece, body)
        self.assertIn('"Attach this file in the DM:"', vba(self.drawings, 'Private Function FinishMessage('))

    def test_the_launcher_shows_the_same_text_and_selection(self):
        finish = vba(self.launcher, 'Private Sub FinishRun(')
        self.assertIn('"LastSend"', finish)
        self.assertIn('RevealZip sendPath', finish)
        self.assertIn('MsgBox BoxText(finishText, sendPath), vbInformation', finish)
        self.assertIn('RevealFolder GetSetting(SETTINGS_APP, SETTINGS_SECTION, "LastFolder", "")', finish)
        main = vba(self.launcher, 'Public Sub main()')
        for key in ('LastSend', 'LastFolder'):
            self.assertIn('"%s", ""' % key, main)
        self.assertIn('PartPlan', vba(self.launcher, 'Public Sub settings()'))
        self.assertIn('SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastSend", sendPath', vba(self.bas, 'Public Sub main()'))

    def test_the_drawings_macro_copies_its_zip_and_never_a_private_file(self):
        main = vba(self.drawings, 'Public Sub main()')
        self.assertIn('If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)', main)
        self.assertEqual(self.drawings.count('PlaceOnDesktop('), 2)           # its definition and the one call
        self.assertEqual(self.drawings.count('.CopyFile '), 1)

    def test_part_questions(self):
        choose = vba(self.bas, 'Private Sub ChoosePart(')
        self.assertIn('Run in parts? Yes = part " & CStr(suggested) & " of " & CStr(total) & " (about 5 minutes each), No = everything at once"', choose)
        self.assertIn('InputBox("Which part, 1 to "', choose)
        self.assertIn('If plan = "all" Or IsUnattended() Then Exit Sub', choose)
        self.assertIn('GetSetting("DutchmanFixtures", "SolidWorksBuilder", "PartPlan", "")', choose)
        self.assertIn('OfferedPart(total)', choose)
        main = vba(self.bas, 'Public Sub main()')
        self.assertLess(main.index('NoticeStep(launched)'), main.index('ChoosePart'))
        self.assertLess(main.index('ChoosePart'), main.index('fs.CreateFolder folder'))
        self.assertIn('"FixtureBuilder-SolidWorks-" & BUILDER_VERSION & PartSuffix()', main)
        self.assertIn('Private Const PART_SIZE As Long = 20', self.bas)
        self.assertIn('"-part" & CStr(partIndex) & "of" & CStr(partCount)', vba(self.bas, 'Private Function PartSuffix('))
        # N is computed from the recipe list, not written in
        total = vba(self.bas, 'Private Function PartTotal(')
        self.assertIn('(%d + PART_SIZE - 1) \\ PART_SIZE' % len(self.scope['DESIGNS']), total)
        self.assertNotIn('9', re.findall(r'\b\d+\b', total))
        done = vba(self.bas, 'Private Sub MarkPartDone(')
        self.assertIn('"PartsDone"', done)
        self.assertIn('If zipMade And partIndex > 0 Then MarkPartDone', main)

    def test_the_rows_carry_the_part(self):
        persist = vba(self.bas, 'Private Sub RunDesign(')
        self.assertIn('If partIndex > 0 Then resultRow = resultRow & ",""part"":" & CStr(partIndex) & ",""parts"":" & CStr(partCount)', persist)
        self.assertIn('If partIndex > 0 Then row = row & ",""part"":" & CStr(partIndex) & ",""parts"":" & CStr(partCount)', vba(self.bas, 'Private Sub RecordSkipped('))
        main = vba(self.bas, 'Public Sub main()')
        self.assertIn('"part " & CStr(partIndex) & " of " & CStr(partCount) & ", recipes " & partRange', main)
        self.assertIn('If RunsHere(i) Then', main)
        self.assertIn('PruneSkips', main)

    def test_the_part_chunks_match_the_twin(self):
        # PartBounds is the twin's part_plan in VBA: model it and compare for the real list and some others.
        def bounds(count, part):
            total = max(1, (count + 20 - 1) // 20)
            size, extra = divmod(count, total)
            first = (part - 1) * size + min(part - 1, extra)
            return first, first + size - 1 + (1 if part <= extra else 0)
        for count in (1, 20, 21, 45, 170):
            _, chunks = self.scope['part_plan'](self.designs[:1] * count)
            at = 0
            for number, chunk in enumerate(chunks, 1):
                self.assertEqual(bounds(count, number), (at, at + len(chunk) - 1), (count, number))
                at += len(chunk)
        body = vba(self.bas, 'Private Sub PartBounds(')
        self.assertIn('size = %d \\ total' % len(self.scope['DESIGNS']), body)
        self.assertIn('If part <= extra Then last = last + 1', body)

    def test_the_time_budget_in_the_macro(self):
        self.assertIn('Private Const BUDGET_SECONDS As Long = 120', self.bas)
        check = vba(self.bas, 'Private Sub BudgetCheck(')
        self.assertIn('If BudgetElapsed() <= BUDGET_SECONDS Then Exit Sub', check)
        self.assertIn('"time budget: over " & CStr(BUDGET_SECONDS) & " s at " & stepLabel', check)
        self.assertIn('Err.Raise vbObjectError + 513, , budgetTripped', check)
        self.assertIn('If seconds < 0 Then seconds = seconds + 86400#', vba(self.bas, 'Private Function BudgetElapsed('))      # midnight-safe
        # after every step label
        lines = [l.strip() for l in self.bas.splitlines()]
        labels = [i for i, l in enumerate(lines) if re.match(r'stepLabel = currentIdentity & ": \w+ \w+"', l)]
        self.assertGreater(len(labels), 1000)
        self.assertTrue(all(lines[i + 1] == 'BudgetCheck' for i in labels))
        run = vba(self.bas, 'Private Sub RunDesign(')
        self.assertIn('BudgetBegin', run)
        self.assertIn('If Len(budgetTripped) > 0 Then', run)
        self.assertIn('message = budgetTripped', run)
        self.assertIn('RecordOverBudget folder, identity', run)
        self.assertLess(run.index('Finished:'), run.index('BudgetEnd', run.index('Finished:')) )
        self.assertLess(run.index('BudgetEnd', run.index('Finished:')), run.index('EndEntity'))        # clean-up is never stopped
        self.assertIn('If overBudgetUnits.Exists(identity) Then', run)
        self.assertIn('If Len(budgetTripped) > 0 And Not kept Then Exit For', vba(self.bas, 'Private Sub RunProbes('))
        self.assertIn('If Len(budgetTripped) > 0 Then TryAttempt = budgetTripped', vba(self.bas, 'Private Function TryAttempt('))
        record = vba(self.bas, 'Private Sub RecordOverBudget(')
        self.assertIn('"\\overbudget.txt" For Append', record)
        main = vba(self.bas, 'Public Sub main()')
        self.assertLess(main.index('"run mode: full"'), main.index('ScanOverBudget target, root, folder, version, build'))      # only when not full
        # the drawings macro carries the check too, but never starts a budget
        self.assertIn('Private Sub BudgetCheck(', self.drawings)
        self.assertNotIn('BudgetBegin', self.drawings)

    def test_the_lint_is_clean(self):
        for name, text in (('builder', self.bas), ('drawings', self.drawings), ('launcher', self.launcher)):
            self.assertEqual(bare_references(text), [], name)


class Templates(Base):
    """2026-12-01 field: a fresh SolidWorks 2026 had Default Templates empty and no .prtdot anywhere. The builder makes its own (or needs none)."""
    EXACT = 'SolidWorks has no %s template installed: run the SolidWorks installer > Modify and add templates'

    def setUp(self):
        super().setUp()
        self.app = sw.Application(REVISION)
        self.app.string_preferences = {6: '', 8: '', 9: '', 10: ''}
        self.app.install_path = str(self.parent / 'SolidWorks' / 'sldworks.exe')
        self.env = {}
        self.scope['environment_value'] = lambda name: self.env.get(name, '')
        self.scope['template_cache'].clear()
        self.scope['run_folder'][:] = []
        self.scope['template_pending'].clear()
        self.scope['template_root'][:] = [str(self.parent)]

    def resolve(self, kind):
        return self.scope['resolve_template'](self.app, kind)

    def notes(self):
        return list(self.scope['template_pending'])

    def test_nothing_on_disk_and_new_part_works(self):
        self.assertEqual(self.resolve('part'), '<NewPart>')
        self.assertEqual(self.resolve('assembly'), '<NewAssembly>')
        self.assertEqual(self.resolve('drawing'), '<EmptyDrawing>')
        names = [c[0] for c in self.app.calls]
        self.assertEqual(names.count('NewPart'), 1)
        self.assertIn(('NewDocument', '', 12, 0.2794, 0.4318), self.app.calls)
        self.assertEqual(self.app.open_docs, [])                                # each test document was closed again
        self.assertTrue(any(n.startswith('part template: none found (looked in: ') for n in self.notes()), self.notes())
        self.assertTrue(any("SolidWorks' own <NewPart> made one test document" in n for n in self.notes()), self.notes())

    def test_it_is_looked_for_once_per_run_per_kind(self):
        self.resolve('part')
        self.app.calls.clear()
        self.assertEqual(self.resolve('part'), '<NewPart>')
        self.assertEqual(self.app.calls, [])

    def test_a_document_is_made_from_the_stand_in(self):
        doc = self.scope['new_document'](self.app, self.resolve('part'))
        self.assertIsNotNone(doc)
        drawing = self.scope['new_document'](self.app, self.resolve('drawing'))
        self.assertEqual(type(drawing).__name__, 'DrawingDocument')

    def test_new_part_failing_falls_back_to_an_empty_template_then_gives_up(self):
        self.app.new_part_raises = True
        self.assertEqual(self.resolve('part'), '<Empty>')
        self.scope['template_cache'].clear()
        self.app.no_builtin_documents = True
        with self.assertRaises(self.scope['TemplateError']) as caught:
            self.resolve('part')
        self.assertEqual(str(caught.exception), self.EXACT % 'part')
        for kind in ('assembly', 'drawing'):
            with self.assertRaises(self.scope['TemplateError']) as caught:
                self.resolve(kind)
            self.assertEqual(str(caught.exception), self.EXACT % kind)

    def test_get_document_template_is_asked_after_the_default(self):
        template = self.parent / 'asked.prtdot'
        template.write_text('t')
        self.app.document_template = {1: str(template)}
        self.assertEqual(self.resolve('part'), str(template))
        self.assertIn(('GetDocumentTemplate', 1, '', 0, 0.0, 0.0), self.app.calls)
        self.assertNotIn('NewPart', [c[0] for c in self.app.calls])

    def test_a_deep_search_finds_the_template_and_prefers_the_standard_name(self):
        data = self.parent / 'ProgramData'
        deep = data / 'SOLIDWORKS 2026' / 'aa' / 'b' / 'c'
        deep.mkdir(parents=True)
        (deep / 'Other.PRTDOT').write_text('t')                                  # found first (a folder that sorts first) ...
        standard = data / 'SOLIDWORKS 2026' / 'zz' / 'Part.PrtDot'
        standard.parent.mkdir(parents=True)
        standard.write_text('t')                                                 # ... but the standard name wins, in any case
        self.env['PROGRAMDATA'] = str(data)
        self.assertEqual(Path(self.resolve('part')).name, 'Part.PrtDot')
        self.assertNotIn('NewPart', [c[0] for c in self.app.calls])
        self.scope['template_cache'].clear()
        standard.unlink()
        self.assertEqual(Path(self.resolve('part')).name, 'Other.PRTDOT')

    def test_the_search_is_bounded_in_depth_and_entries(self):
        data = self.parent / 'ProgramData'
        too_deep = data / 'SOLIDWORKS' / '/'.join('d%d' % i for i in range(10))
        too_deep.mkdir(parents=True)
        (too_deep / 'part.prtdot').write_text('t')
        self.env['PROGRAMDATA'] = str(data)
        self.assertEqual(self.resolve('part'), '<NewPart>')                      # nine levels down is past the depth of 8
        self.scope['template_cache'].clear()
        found = self.scope['find_by_ext'](str(data), 'prtdot', 'part.prtdot', 0, [3], [])
        self.assertEqual(found, '')                                              # a budget of 3 entries stops before the file

    def test_the_search_roots(self):
        self.env.update(PROGRAMDATA=str(self.parent / 'PD'), PROGRAMFILES=str(self.parent / 'PF'), PUBLIC=str(self.parent / 'Pub'))
        (self.parent / 'PD' / 'SOLIDWORKS Data').mkdir(parents=True)
        (self.parent / 'PD' / 'Other').mkdir()
        self.app.string_preferences[6] = str(self.parent / 'locations')
        roots = self.scope['search_roots'](self.app)
        self.assertEqual(roots, [str(self.parent / 'locations'), str(self.parent / 'PD' / 'SOLIDWORKS Data'), str(self.parent / 'PF' / 'SOLIDWORKS Corp'),
                                 str(self.parent / 'Pub')])

    def shipped(self, **flags):
        files = self.parent / 'PF' / 'SOLIDWORKS Corp' / 'SOLIDWORKS' / 'samples'
        files.mkdir(parents=True)
        (files / 'sample.sldprt').write_text('p')
        self.env['PROGRAMFILES'] = str(self.parent / 'PF')
        self.app.no_builtin_documents = True
        self.app.shipped_part_names = {'sample.sldprt'}
        for name, value in flags.items():
            setattr(self.app, name, value)

    def test_a_part_template_is_made_from_a_part_that_ships_with_solidworks(self):
        self.shipped()
        made = self.resolve('part')
        self.assertEqual(Path(made), self.parent / 'template' / 'FixtureBuilder-Part.prtdot')          # under the neutral output root, never the user's folder
        self.assertTrue(Path(made).is_file())
        opened = [c for c in self.app.calls if c[0] == 'OpenDoc6']
        self.assertEqual(opened, [('OpenDoc6', 'sample.sldprt', 1, 3, '')])                              # read-only (options 3)
        self.assertIn(('DeleteSelection2', 3), self.app.calls)
        self.assertEqual(self.app.file_docs, [])
        self.assertTrue(any(n.startswith('part template: made FixtureBuilder-Part.prtdot from sample.sldprt') for n in self.notes()), self.notes())
        # a made template is a file: it is used (and refused if personal) like any other
        self.assertEqual(self.scope['template_cache']['part'], made)

    def test_the_made_template_falls_back_to_edit_delete_and_never_keeps_a_body(self):
        self.shipped(delete_selection_fails=True)
        self.assertTrue(self.resolve('part').endswith('FixtureBuilder-Part.prtdot'))
        self.assertIn(('EditDelete',), self.app.calls)
        self.scope['template_cache'].clear()
        self.app.calls.clear()
        self.app.shipped_part_keeps_body = True
        (self.parent / 'template' / 'FixtureBuilder-Part.prtdot').unlink()
        with self.assertRaises(self.scope['TemplateError']) as caught:
            self.resolve('part')
        self.assertEqual(str(caught.exception), self.EXACT % 'part')
        self.assertTrue(any('still has a body after its features were deleted; not used' in n for n in self.notes()), self.notes())
        self.assertFalse((self.parent / 'template' / 'FixtureBuilder-Part.prtdot').exists())

    def test_only_a_part_is_made_into_a_template(self):
        self.shipped()
        with self.assertRaises(self.scope['TemplateError']):
            self.resolve('assembly')
        self.assertNotIn('OpenDoc6', [c[0] for c in self.app.calls])

    def test_a_run_with_no_templates_builds_with_the_built_in_documents(self):
        rows = self.go(['P01a'], string_preferences=dict(NO_TEMPLATES))
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue(any(t.startswith('part template: none found') for t in self.text), self.text[:6])
        self.assertTrue(any("SolidWorks' own <NewPart>" in t for t in self.text), self.text[:6])
        self.assertIn('NewPart', [c[0] for c in sw_calls(self)])

    def test_a_run_with_nothing_that_works_stops_at_once_with_the_exact_message(self):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        app = sw.Application(REVISION)
        app.string_preferences = dict(NO_TEMPLATES)
        app.no_builtin_documents = True
        with self.assertRaises(self.scope['TemplateError']) as caught:
            self.scope['run'](app, str(self.parent), 'left', None, None)
        self.assertEqual(str(caught.exception), self.EXACT % 'part')
        self.assertEqual(list(self.parent.iterdir()), [])                       # nothing was made
        self.assertFalse([c for c in app.calls if c[0] == 'NewDocument' and c[1]])

    def test_a_kind_the_run_does_not_need_does_not_stop_it(self):
        # Parts only: no assembly or drawing template is asked for, so their absence stops nothing (the built-in part works).
        rows = self.go(['P01a'], string_preferences=dict(NO_TEMPLATES))
        self.assertEqual(rows[0]['status'], 'ok')

    def test_a_personal_template_path_is_still_refused(self):
        template = self.parent / 'jdoe' / 'my.prtdot'
        template.parent.mkdir()
        template.write_text('t')
        self.scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        self.scope['TEMPLATE_PART'] = str(template)
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        with self.assertRaises(self.scope['PersonalPathError']):
            self.scope['check_templates'](self.app, self.scope['DESIGNS'])


def sw_calls(test):
    return test.last_app.calls


class MacroTemplates(Base):
    @classmethod
    def setUpClass(cls):
        cls.bas = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        cls.drawings = (DIST / 'FixtureDrawings.bas').read_text(encoding='utf-8')

    def test_resolve_template_in_the_macro(self):
        for name, text in (('builder', self.bas), ('drawings', self.drawings)):
            find = vba(text, 'Private Function FindTemplate(')
            self.assertLess(find.index('GetUserPreferenceStringValue(preference)'), find.index('app.GetDocumentTemplate(mode, "", 0, 0#, 0#)'), name)
            self.assertLess(find.index('GetDocumentTemplate'), find.index('FindByExt(fs, CStr(folder)'), name)
            self.assertLess(find.index('FindByExt(fs, CStr(folder)'), find.index('BuiltInDocument(kind)'), name)
            self.assertIn('Err.Raise 5, , "SolidWorks has no " & kind & " template installed: run the SolidWorks installer > Modify and add templates"', find, name)
            self.assertIn('Private Const TEMPLATE_SEARCH_BUDGET As Long = 20000', text, name)
            self.assertIn('If depth > 8 Or budget <= 0 Then Exit Function', vba(text, 'Private Function FindByExt('), name)
            roots = vba(text, 'Private Function ProgramRoots(')
            self.assertIn('"SOLIDWORKS"', roots, name)
            self.assertIn('\\SOLIDWORKS Corp', roots, name)
            built = vba(text, 'Private Function BuiltInDocument(')
            self.assertIn('Array("<NewPart>", "<Empty>")', built, name)
            self.assertIn('Array("<NewAssembly>", "<Empty>")', built, name)
            self.assertIn('Array("<EmptyDrawing>")', built, name)
            new = vba(text, 'Private Function NewFromTemplate(')
            self.assertIn('app.NewDocument("", 12, 0.2794, 0.4318)', new, name)
            self.assertNotIn('app.NewDocument(ResolveTemplate', text, name)
        made = vba(self.bas, 'Private Function MadePartTemplate(')
        for piece in ('app.OpenDoc6(source, swDocPART, 3, "", e, w)', 'DeleteSelection2(3)', 'part.EditDelete', 'part.GetBodies2(0, False)', 'OriginProfileFeature',
                      'FixtureBuilder-Part.prtdot', 'templateRoot & "\\template"', 'PersonalWhy(outFolder, True)'):
            self.assertIn(piece, made)
        main = vba(self.bas, 'Public Sub main()')
        self.assertLess(main.index('ChoosePart'), main.index('TemplateMissing()'))
        self.assertIn('TemplateFlush folder', main)
        self.assertIn('templateRoot = target', main)
        self.assertIn('Left$(path, 1) <> "<"', vba(self.bas, 'Private Function TemplateRefusal('))        # a stand-in is not a path to refuse
        self.assertIn('PackageTemplateMissing()', vba(self.drawings, 'Public Sub main()'))


def code_of(line):
    """A VBA line without its comment (an apostrophe outside a string starts one) and without a string literal's text."""
    out, inside = [], False
    for ch in line:
        if ch == '"':
            inside = not inside
            out.append(ch)
        elif ch == "'" and not inside:
            break
        else:
            out.append(ch)
    return ''.join(out)


class MacroOnly(unittest.TestCase):
    """2026.12.01.2: volunteers' VMs often block PowerShell and terminals: nothing in a macro starts one."""
    FILES = ('FixtureBuilder.bas', 'FixtureDrawings.bas', 'FixtureLauncher.bas')

    def test_no_powershell_cmd_or_compress_archive_outside_a_comment(self):
        for name in self.FILES:
            for number, line in enumerate((DIST / name).read_text(encoding='utf-8').splitlines(), 1):
                code = code_of(line).lower()
                for word in ('powershell', 'compress-archive', 'cmd.exe', 'cmd /c', 'comspec', '.ps1', 'start-process', 'invoke-webrequest', 'get-filehash', 'curl.exe'):
                    self.assertNotIn(word, code, '%s line %d: %s' % (name, number, line.strip()))
                if re.search(r'\.run[ (]|\.exec\(', re.sub(r'"(?:[^"]|"")*"', '""', code).replace('host.run builder_module', '')):          # host.Run is SolidWorks' Application.Run, not a program
                    self.assertIn('explorer.exe', code, '%s line %d starts something that is not Explorer: %s' % (name, number, line.strip()))

    def test_the_helper_file_names_are_gone(self):
        for name in self.FILES[:2]:
            text = (DIST / name).read_text(encoding='utf-8')
            for gone in ('scan.ps1', 'launch.ps1', 'Start-Process', 'Out-File', 'DeflateStream'):
                self.assertNotIn(gone, text, name)

    def test_the_twin_does_not_start_a_shell_either(self):
        for name in ('build_solidworks.py', 'build_solidworks_drawings.py'):
            text = (DIST / name).read_text(encoding='utf-8').lower()
            self.assertNotIn('powershell', text, name)
            self.assertNotIn('compress-archive', text, name)


class Preflight(Base):
    """The short check before recipe 1: one `preflight` line each; a broken precondition that would fail every recipe stops the run once."""

    def lines(self):
        return [e['Err.Description'] for e in self.log if e['step'] == 'preflight']

    def test_every_check_says_ok(self):
        rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertEqual(self.lines(), ['preflight: part template: ok (a template file)', 'preflight: throw-away part: ok', 'preflight: STEP AP214: ok',
                                        'preflight: output folder: ok', 'preflight: Desktop: ok'])
        first_recipe = next(i for i, t in enumerate(self.text) if t.startswith('start P01a'))
        self.assertLess(max(i for i, t in enumerate(self.text) if t.startswith('preflight: ')), first_recipe)           # all before recipe 1
        self.assertEqual(self.log[[i for i, t in enumerate(self.text) if t.startswith('preflight: ')][0]]['recipe'], 'preflight')

    def test_the_throw_away_part_is_made_closed_and_never_saved(self):
        self.go(['P01a'])
        names = [c[0] for c in self.last_app.preflight_calls]
        self.assertIn('NewDocument', names)
        self.assertIn('CloseDoc', names)
        self.assertNotIn('SaveAs', names)
        self.assertEqual(self.last_app.calls[[c[0] for c in self.last_app.calls].index('NewDocument')][0], 'NewDocument')      # the recipe's own calls stay its own
        self.assertEqual(len([c for c in self.last_app.calls if c[0] == 'NewDocument']), 1)

    def test_every_kind_that_is_needed_is_checked(self):
        assembly = next(d['id'] for d in self.designs if d['scripted'] and any(o['kind'] == 'assembly' for o in d['ops']) and not any(o['kind'] == 'drawing' for o in d['ops']))
        deps = [o['insert']['recipe'] for d in self.designs if d['id'] == assembly for o in d['ops'] if o['kind'] == 'assembly' and 'insert' in o]
        self.go(list(dict.fromkeys(deps + [assembly])))
        self.assertIn('preflight: part template: ok (a template file)', self.lines())
        self.assertIn('preflight: assembly template: ok (a template file)', self.lines())
        self.assertNotIn('drawing template', ' '.join(self.lines()))

    def test_no_template_at_all_stops_the_run_once_before_anything_is_made(self):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        app = sw.Application(REVISION)
        app.string_preferences = dict(NO_TEMPLATES)
        app.no_builtin_documents = True
        with self.assertRaises(self.scope['TemplateError']):
            self.scope['run'](app, str(self.parent), 'left', None, None)
        self.assertEqual(list(self.parent.iterdir()), [])

    def test_an_output_folder_that_cannot_be_written_stops_the_run_once_with_the_fix(self):
        locked = self.parent / 'locked'
        locked.mkdir()
        # Not chmod: CI runs as root in a container, where a read-only folder is still writable. A directory where the
        # probe file goes makes the write fail for every user.
        (locked / '.fixture-write-test').mkdir()
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P01a']
        app = sw.Application(REVISION)
        sw.prepare_topology(self.scope, app)
        with self.assertRaises(self.scope['PreflightStop']) as caught:
            self.scope['run'](app, str(locked), 'left', None, None)
        message = str(caught.exception)
        self.assertIn('The output folder cannot be written (', message)
        self.assertIn('Fix: choose a folder this Windows account can write to', message)
        self.assertIn('Nothing was built.', message)
        self.assertEqual(list(locked.iterdir()), [locked / '.fixture-write-test'])
        self.assertEqual([c for c in app.calls if c[0] == 'NewDocument'], [])

    def test_a_throw_away_part_that_cannot_be_made_is_logged_and_the_recipes_still_run(self):
        original = sw.Application.NewDocument
        scope = self.scope

        def failing(app, *args):
            if scope['current_identity'] == 'preflight':
                return None
            return original(app, *args)
        with patch.object(sw.Application, 'NewDocument', failing):
            rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'ok')
        line = next(l for l in self.lines() if l.startswith('preflight: throw-away part: error '))
        self.assertRegex(line, r'^preflight: throw-away part: error 0x[0-9A-F]+ ')

    def test_step_ap214_not_set_is_logged_with_its_number_and_the_recipes_still_run(self):
        original = sw.Application.GetUserPreferenceIntegerValue
        scope = self.scope

        def reads(app, key):
            return 203 if key == 78 and scope['current_identity'] == 'preflight' else original(app, key)
        with patch.object(sw.Application, 'GetUserPreferenceIntegerValue', reads):
            rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'ok')
        # since 2026.12.10.2 the line also names the value SolidWorks reports (AP203 on SolidWorks 2026 in the field)
        self.assertIn('preflight: STEP AP214: error 0x0 STEP AP214 is not set (SolidWorks reports 203)', self.lines())

    def test_a_desktop_that_cannot_be_written_is_logged_and_the_zip_stays(self):
        # Root-proof (CI runs as root): the probe file's place is a directory, and the mock refuses the Desktop copy.
        (self.desktop / '.fixture-write-test').mkdir()
        sw.desktop.writable = False
        rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue(any(l.startswith('preflight: Desktop: error 0x') for l in self.lines()), self.lines())
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])

    def test_no_desktop_is_logged(self):
        sw.desktop.folder = None
        rows = self.go(['P01a'])
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue(any(l.startswith('preflight: Desktop: error ') and 'no Desktop folder' in l for l in self.lines()), self.lines())

    def test_the_output_folder_check_is_logged_ok_and_leaves_no_probe_file(self):
        self.go(['P01a'])
        self.assertFalse((self.folder / '.fixture-write-test').exists())
        self.assertFalse((self.parent / '.fixture-write-test').exists())
        self.assertFalse((self.desktop / '.fixture-write-test').exists())

    def test_the_macros_have_the_same_check(self):
        bas = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        drawings = (DIST / 'FixtureDrawings.bas').read_text(encoding='utf-8')
        run = vba(bas, 'Private Sub PreflightRun(')
        for piece in ('PreflightSay folder, CStr(kind) & " template", failure', 'PreflightSay folder, "throw-away part", failure', 'app.CloseDoc test.GetTitle()',
                      'stepActual <> 214 And stepActual <> 242', 'PreflightSay folder, "output folder", PreflightWritable(fs, folder)', '"Desktop"'):
            self.assertIn(piece, run)
        self.assertNotIn('SaveAs', run)
        self.assertIn('Hex$(Err.Number)', run)
        main = vba(bas, 'Public Sub main()')
        self.assertLess(main.index('PreflightOutput(fs, target)'), main.index('fs.CreateFolder folder'))
        # since 2026.12.10.2 ConfigureStep sets AP214 (or AP242 when 214 does not read back) before the preflight
        self.assertLess(main.index('ConfigureStep folder'), main.index('PreflightRun folder, needKinds'))
        self.assertLess(main.index('PreflightRun folder, needKinds'), main.index('RunDesign i, folder'))
        out = vba(bas, 'Private Function PreflightOutput(')
        self.assertIn('Fix: choose a folder this Windows account can write to', out)
        self.assertIn('Nothing was built.', out)
        d_main = vba(drawings, 'Public Sub main()')
        self.assertLess(d_main.index('PreflightOutput(fs, target)'), d_main.index('fs.CreateFolder folder'))
        self.assertIn('PreflightRun folder, "drawing"', d_main)
        self.assertIn('If InStr(kinds, "part") > 0 Or InStr(kinds, "assembly") > 0 Then', vba(drawings, 'Private Sub PreflightRun('))      # the drawings package sets no AP214


class DrawingsPreflight(PackageBase):
    def test_the_drawings_package_checks_its_template_and_output_before_the_first_drawing(self):
        rows, app, out, entries, run = self.run_package()
        lines = [e['Err.Description'] for e in entries if e['step'] == 'preflight']
        self.assertEqual(lines[0], 'preflight: drawing template: ok (a template file)')
        self.assertIn('preflight: output folder: ok', lines)
        self.assertNotIn('STEP', ' '.join(lines))
        first = next(i for i, e in enumerate(entries) if e['step'] == 'preflight')
        self.assertLess(first, next(i for i, e in enumerate(entries) if e['recipe'] == 'D04a' or e['recipe'] == 'D11a'))


class NameClashTests(unittest.TestCase):
    """Field run 2026-12-01 (the CAM builder): a local variable errText shadowed the function ErrText (VBA ignores case), so ErrText(...) was read as
    indexing a String: "Compile error: Expected array". In no emitted macro may a local, Static or parameter share a name with a procedure that the same
    procedure calls with parentheses."""

    def problems(self, name):
        lines = [re.sub(r'^\d+\s+', '', re.sub(r'"(?:[^"]|"")*"', '""', l).split("'")[0]) for l in (DIST / name).read_text(encoding='utf-8').splitlines()]
        procs = set()
        for l in lines:
            m = re.match(r'\s*(?:Private |Public )?(?:Function|Sub) (\w+)\(', l)
            if m:
                procs.add(m.group(1).lower())
        body, names, found, current = [], set(), [], ''
        for l in lines + ['Private Sub __end__()']:
            m = re.match(r'\s*(?:Private |Public )?(?:Function|Sub) (\w+)\((.*)\)', l)
            if m:
                for n in names:
                    if any(re.search(r'(?<![.\w])' + n + r'\s*\(', b, re.I) for b in body):
                        found.append((current, n))
                body, names, current = [], set(), m.group(1)
                for part in m.group(2).split(','):
                    w = [x for x in re.findall(r'\w+', part) if x not in ('ByVal', 'ByRef', 'Optional', 'ParamArray')]
                    if w and w[0].lower() in procs:
                        names.add(w[0])
                continue
            d = re.match(r'\s*(?:Dim|Static) (.*)', l)
            if d:
                for part in d.group(1).split(','):
                    n = re.match(r'\s*(\w+)\s*(\()?', part)
                    if n and n.group(1).lower() in procs and not n.group(2):
                        names.add(n.group(1))
                continue
            body.append(l)
        return found

    def test_no_variable_shadows_a_procedure_it_calls(self):
        for name in ('FixtureBuilder.bas', 'FixtureDrawings.bas', 'FixtureLauncher.bas'):
            self.assertEqual(self.problems(name), [], name)

    def test_the_check_finds_the_field_bug(self):
        import shutil
        folder = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR']))
        self.addCleanup(lambda: shutil.rmtree(folder, ignore_errors=True))
        original = DIST
        broken = ('Private Function ErrText(ByVal n As Long) As String\n    ErrText = "x"\nEnd Function\n'
                  'Private Sub Run()\n    Dim errText As String\n    errText = ErrText(5)\nEnd Sub\n')
        (folder / 'Broken.bas').write_text(broken)
        globals()['DIST'] = folder
        try:
            self.assertEqual(self.problems('Broken.bas'), [('Run', 'errText')])
        finally:
            globals()['DIST'] = original


def s32(value):
    value &= 0xFFFFFFFF
    return value - (1 << 32) if value >= 1 << 31 else value


def vba_crc_table():
    table = []
    for i in range(256):
        c = i
        for _ in range(8):
            if c & 1:
                c = s32((((c & -2) // 2) & 2147483647) ^ -306674912)
            else:
                c = ((c & -2) // 2) & 2147483647
        table.append(c)
    return table


def vba_crc32(data):
    """Crc32 of FixtureBuilder.bas, statement by statement, in VBA's signed 32-bit Longs."""
    table, c = vba_crc_table(), -1
    for byte in data:
        c = s32(table[(c ^ byte) & 255] ^ (((c & -256) // 256) & 16777215))
    return s32(~c)


def vba_dos_time(stamp):
    v = stamp.hour * 2048 + stamp.minute * 32 + stamp.second // 2
    return v - 65536 if v > 32767 else v


def vba_dos_date(stamp):
    v = (stamp.year - 1980) * 512 + stamp.month * 32 + stamp.day
    return v - 65536 if v > 32767 else v


def vba_write_zip(folder):
    """WriteZip of FixtureBuilder.bas: stored entries, the folder's own name as the top folder, files first then subfolders, CRC-32 by table."""
    import datetime
    import struct
    folder = Path(folder)
    entries = []

    def collect(path, prefix):
        entries.extend((prefix + '/' + item.name, item) for item in sorted(path.iterdir()) if item.is_file())
        for item in sorted(path.iterdir()):
            if item.is_dir():
                collect(item, prefix + '/' + item.name)
    collect(folder, folder.name)
    out, records = bytearray(), []

    def put_l(value):
        out.extend(struct.pack('<i', s32(value)))

    def put_i(value):
        out.extend(struct.pack('<h', value - 65536 if value > 32767 else value))
    for name, path in entries:
        data = path.read_bytes()
        stamp = datetime.datetime.fromtimestamp(path.stat().st_mtime)
        crc, times, dates, offset = vba_crc32(data), vba_dos_time(stamp), vba_dos_date(stamp), len(out)
        raw = name.encode('ascii')
        put_l(67324752)
        put_i(20); put_i(0); put_i(0)
        put_i(times); put_i(dates)
        put_l(crc); put_l(len(data)); put_l(len(data))
        put_i(len(raw)); put_i(0)
        out.extend(raw)
        out.extend(data)
        records.append((raw, crc, len(data), times, dates, offset))
    start = len(out)
    for raw, crc, size, times, dates, offset in records:
        put_l(33639248)
        put_i(20); put_i(20); put_i(0); put_i(0)
        put_i(times); put_i(dates)
        put_l(crc); put_l(size); put_l(size)
        put_i(len(raw)); put_i(0); put_i(0)
        put_i(0); put_i(0); put_l(0)
        put_l(offset)
        out.extend(raw)
    size = len(out) - start
    put_l(101010256)
    put_i(0); put_i(0); put_i(len(records)); put_i(len(records))
    put_l(size); put_l(start); put_i(0)
    return bytes(out)


class ZipWriter(unittest.TestCase):
    """The macro writes its own zip (CRC-32, stored entries). The model above is WriteZip statement by statement; Python's zipfile reads what it
    writes, as Windows' own unzip read the macro's output byte for byte in the CAM draft that this code comes from."""

    def folder(self, files):
        import shutil
        root = Path(tempfile.mkdtemp(dir=os.environ['TMPDIR'])) / 'FixtureBuilder-SolidWorks-2026.12.01.2'
        root.mkdir()
        self.addCleanup(lambda: shutil.rmtree(root.parent, ignore_errors=True))
        for name, data in files.items():
            path = root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
        return root

    def test_crc32_matches_zlib(self):
        import zlib
        for data in (b'', b'a', b'123456789', bytes(range(256)) * 40, os.urandom(5000)):
            self.assertEqual(vba_crc32(data) & 0xFFFFFFFF, zlib.crc32(data), len(data))
        self.assertEqual(vba_crc32(b'123456789') & 0xFFFFFFFF, 0xCBF43926)

    def test_the_zip_reads_back_byte_for_byte(self):
        import io
        files = {'results.json': b'[{"id": "P01a"}]', 'FixtureBuilder.log': b'x' * 100000, 'P01a.sldprt': os.urandom(70000), 'empty.txt': b'',
                 'P01a.step': b'ISO-10303-21;\r\n' * 50}
        folder = self.folder(files)
        with zipfile.ZipFile(io.BytesIO(vba_write_zip(folder))) as bundle:
            self.assertIsNone(bundle.testzip())
            self.assertEqual(sorted(bundle.namelist()), sorted(folder.name + '/' + n for n in files))
            for name, data in files.items():
                self.assertEqual(bundle.read(folder.name + '/' + name), data)
            self.assertTrue(all(i.compress_type == zipfile.ZIP_STORED and i.flag_bits == 0 and i.create_version == 20 for i in bundle.infolist()))

    def test_a_subfolder_is_zipped_below_its_name(self):
        import io
        folder = self.folder({'a.txt': b'1', 'sub/b.txt': b'22', 'sub/deeper/c.txt': b'333'})
        with zipfile.ZipFile(io.BytesIO(vba_write_zip(folder))) as bundle:
            self.assertEqual(sorted(bundle.namelist()), sorted(folder.name + '/' + n for n in ('a.txt', 'sub/b.txt', 'sub/deeper/c.txt')))
            self.assertEqual(bundle.read(folder.name + '/sub/deeper/c.txt'), b'333')

    def test_the_macro_has_the_same_statements(self):
        for name in ('FixtureBuilder.bas', 'FixtureDrawings.bas'):
            text = (DIST / name).read_text(encoding='utf-8')
            body = vba(text, 'Private Function WriteZip(')
            for piece in ('PutL zf, 67324752', 'PutL zf, 33639248', 'PutL zf, 101010256', 'offsets(i) = Seek(zf) - 1', 'cdStart = Seek(zf) - 1',
                          'PutI zf, 20: PutI zf, 0: PutI zf, 0', 'PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0', 'Put #zf, , nameBytes',
                          'PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0', 'Open targetZip For Binary Access Write As #zf'):
                self.assertIn(piece, body, name)
            self.assertIn('-306674912', vba(text, 'Private Function Crc32('))
            self.assertIn('Hour(d) * 2048& + Minute(d) * 32& + Second(d) \\ 2', vba(text, 'Private Function DosTime('))
            self.assertIn('(Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)', vba(text, 'Private Function DosDate('))
            self.assertIn('If value > 32767 Then value = value - 65536', vba(text, 'Private Sub PutI('))

    def test_the_checks_before_the_zip_still_come_first(self):
        text = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        make = vba(text, 'Private Function MakeZip(')
        order = [make.index(x) for x in ('ScanTempInFolder(folder)', 'Len(privateStuck) > 0', 'PrivateRunExtra(folder)', 'ZipInMacro(folder, errorFile)',
                                         'app.CloseAllDocuments True', 'ZipWithShell(folder)')]
        self.assertEqual(order, sorted(order))                                   # Shell.Application CopyHere stays only as the last fallback


class ZlibModel(unittest.TestCase):
    """The PDF decode step is VBA now: ZlibInflate is puff.c in VBA. This is the same code in Python, run on real zlib streams."""

    def inflate(self, stream):
        state = dict(pos=2, end=len(stream) - 5, buf=0, cnt=0, out=bytearray())

        def bits(need):
            value = state['buf']
            while state['cnt'] < need:
                if state['pos'] > state['end']:
                    raise ValueError('out of input')
                value |= stream[state['pos']] * (2 ** state['cnt'])
                state['pos'] += 1
                state['cnt'] += 8
            state['buf'] = value // (2 ** need)
            state['cnt'] -= need
            return value & (2 ** need - 1)

        def build(lens):
            count = [0] * 16
            for length in lens:
                count[length] += 1
            slack = 1
            for i in range(1, 16):
                slack = slack * 2 - count[i]
                if slack < 0:
                    raise ValueError('over-subscribed')
            offs = [0] * 16
            for i in range(1, 15):
                offs[i + 1] = offs[i] + count[i]
            symbol = [0] * len(lens)
            for i, length in enumerate(lens):
                if length:
                    symbol[offs[length]] = i
                    offs[length] += 1
            return count, symbol, slack

        def decode(code_table):
            count, symbol = code_table[0], code_table[1]
            code = first = idx = 0
            for length in range(1, 16):
                code |= bits(1)
                cnt = count[length]
                if code - cnt < first:
                    return symbol[idx + (code - first)]
                idx += cnt
                first = (first + cnt) * 2
                code *= 2
            raise ValueError('bad code')

        lbase = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258]
        lext = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0]
        dbase = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577]
        dext = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13]

        def codes(lit, dist):
            while True:
                sym = decode(lit)
                if sym < 256:
                    state['out'].append(sym)
                elif sym == 256:
                    return
                else:
                    sym -= 257
                    if sym >= 29:
                        raise ValueError('bad length symbol')
                    length = lbase[sym] + bits(lext[sym])
                    sym = decode(dist)
                    if sym >= 30:
                        raise ValueError('bad distance symbol')
                    back = dbase[sym] + bits(dext[sym])
                    if back > len(state['out']):
                        raise ValueError('too far back')
                    for _ in range(length):
                        state['out'].append(state['out'][-back])

        while True:
            final, kind = bits(1), bits(2)
            if kind == 0:
                state['buf'] = state['cnt'] = 0
                n = stream[state['pos']] + stream[state['pos'] + 1] * 256
                if n ^ (stream[state['pos'] + 2] + stream[state['pos'] + 3] * 256) != 65535:
                    raise ValueError('stored length')
                state['pos'] += 4
                state['out'].extend(stream[state['pos']:state['pos'] + n])
                state['pos'] += n
            elif kind == 1:
                lit, _unused = build([8] * 144 + [9] * 112 + [7] * 24 + [8] * 8)[:2], None
                codes(lit, build([5] * 30)[:2])
            elif kind == 2:
                nlen, ndist, ncode = bits(5) + 257, bits(5) + 1, bits(4) + 4
                order = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]
                lens = [0] * 19
                for i in range(ncode):
                    lens[order[i]] = bits(3)
                header = build(lens)
                if header[2]:
                    raise ValueError('incomplete')
                lengths = []
                while len(lengths) < nlen + ndist:
                    sym = decode(header)
                    if sym < 16:
                        lengths.append(sym)
                    else:
                        prev = lengths[-1] if sym == 16 else 0
                        rep = 3 + bits(2) if sym == 16 else 3 + bits(3) if sym == 17 else 11 + bits(7)
                        lengths.extend([prev] * rep)
                lit, dist = build(lengths[:nlen]), build(lengths[nlen:nlen + ndist])
                codes(lit, dist)
            else:
                raise ValueError('block type')
            if final:
                break
        return bytes(state['out'])

    def test_it_inflates_what_zlib_deflates(self):
        import zlib
        samples = [b'q', b'/Producer (SolidWorks) ' * 400, bytes(range(256)) * 30, os.urandom(3000), (b'BT /F1 12 Tf (hello) Tj ET\n' * 900)]
        for data in samples:
            for level in (0, 1, 6, 9):
                self.assertEqual(self.inflate(zlib.compress(data, level)), data, (len(data), level))
        fixed = zlib.compressobj(9, zlib.DEFLATED, 15, 9, zlib.Z_FIXED)
        data = b'fixed huffman block ' * 30
        self.assertEqual(self.inflate(fixed.compress(data) + fixed.flush()), data)

    def test_adler_32_is_checked_in_the_macro(self):
        import zlib
        data = b'abc' * 100
        stream = zlib.compress(data)
        a, b = 1, 0
        for byte in data:
            a = (a + byte) % 65521
            b = (b + a) % 65521
        self.assertEqual((b << 16) | a, zlib.adler32(data))
        self.assertEqual(stream[-4:], bytes([b >> 8, b & 255, a >> 8, a & 255]))          # the byte order ZlibAdlerMatches reads
        text = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        self.assertIn('ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))',
                      vba(text, 'Private Function ZlibAdlerMatches('))

    def test_the_decode_step_fails_closed_in_the_macro(self):
        text = (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8')
        body = vba(text, 'Private Function PdfDecode(')
        for piece in ('If Right$(prefix, 2) <> ">>" Then GoTo Held', 'If Not rxFlate.Test(dict) Then GoTo Held', 'If CLng(found(0).SubMatches(0)) >= 2 Then GoTo Held',
                      'If size < 8 Then GoTo Held', 'If Not ZlibAdlerMatches(start + size - 4) Then GoTo Held', 'If total > 4194304 Then GoTo Held',
                      'Print #channel, "held:unreadable"', 'ZlibInflate start + 2, start + size - 5, 4194304', 'If rxMeta.Test(dict) Then Set target = metaSink'):
            self.assertIn(piece, body)
        streams = vba(text, 'Private Function PdfStreams(')
        self.assertIn('If Not PdfDecode(path, scanFile) Then', streams)
        self.assertLess(streams.index('PdfDecode(path, scanFile)'), streams.index('.status'))


class DesktopPackageBase(PackageBase):
    def twin(self, steps=None):
        scope = super().twin(steps)
        scope["COPY_ZIP_TO_DESKTOP"] = True
        return scope


class DrawingsDesktop(DesktopPackageBase):
    @staticmethod
    def scope_finish_lines(entries):
        return [e['Err.Description'] for e in entries if e['Err.Description'].startswith('1 drawing')][0].splitlines()

    def test_the_drawings_zip_goes_to_the_desktop(self):
        desktop = Path(self.temp.name) / 'desktop'
        desktop.mkdir()
        sw.desktop.folder = desktop
        rows, app, out, entries, run = self.run_package()
        archive = out.parent / (OUT_NAME + '.zip')
        self.assertEqual([p.name for p in desktop.iterdir()], [archive.name])
        self.assertEqual((desktop / archive.name).read_bytes(), archive.read_bytes())
        scope_finish = [e['Err.Description'] for e in entries if e['Err.Description'].startswith('1 drawing')][0]
        self.assertIn(ATTACH + '\n<Desktop>\\' + archive.name, scope_finish)
        self.assertNotIn(str(desktop), (out / 'FixtureDrawings.log').read_text())
        self.assertIn('copied to the Desktop', [e['Err.Description'] for e in entries])

    def test_without_a_desktop_the_zip_stays_and_is_the_file(self):
        rows, app, out, entries, run = self.run_package()
        archive = out.parent / (OUT_NAME + '.zip')
        self.assertTrue(archive.is_file())
        self.assertTrue(any(e['Err.Description'].startswith('Desktop copy: not made (') for e in entries))
        self.assertEqual(self.scope_finish_lines(entries)[-2:], [ATTACH, '<path>'])          # the log scrubs a drive path (as it always did); the file itself is the zip


class PersonalRunDesktop(DesktopPackageBase):
    go = PersonalRun.go

    def test_a_personal_run_copies_only_its_zip_never_a_private_file(self):
        desktop = Path(self.temp.name) / 'desktop'
        desktop.mkdir()
        sw.desktop.folder = desktop
        rows, boxes, app, base, log = self.go(True)
        self.assertTrue((base / (OUT_NAME + '-private') / 'D11a.slddrw').is_file())
        self.assertEqual([p.name for p in desktop.iterdir()], [OUT_NAME + '.zip'])
        with zipfile.ZipFile(desktop / (OUT_NAME + '.zip')) as bundle:
            self.assertEqual(sorted(bundle.namelist()), sorted(OUT_NAME + '/' + n for n in ('FixtureDrawings.log', 'results.json')))
        finish = self.scope['LAST_FINISH'][0]
        self.assertIn('Nothing else needs posting', finish)
        self.assertEqual(finish.splitlines()[-2:], [ATTACH, str(desktop / (OUT_NAME + '.zip'))])
        self.assertNotIn('jdoe', '\n'.join(log))

    def test_a_private_file_stuck_in_place_means_no_zip_and_no_copy(self):
        desktop = Path(self.temp.name) / 'desktop'
        desktop.mkdir()
        sw.desktop.folder = desktop
        original = Path.replace

        def replace(path, target):
            if '-private' in str(target):
                raise PermissionError('Permission denied')
            return original(path, target)
        with patch.object(Path, 'replace', replace):
            self.go(True)
        self.assertEqual(list(desktop.iterdir()), [])
        self.assertEqual(sw.desktop.copies, [])
        self.assertNotIn('FileSystemObject.CopyFile', sw.desktop.asked)


class DesktopDefault(Base):
    def test_default_macro_setting_and_guard(self):
        for text in (DIST.joinpath('FixtureBuilder.bas').read_text(),
                     DIST.joinpath('FixtureDrawings.bas').read_text()):
            self.assertIn('Private Const COPY_ZIP_TO_DESKTOP As Boolean = False', text)
            place = vba(text, 'Private Function PlaceOnDesktop(')
            self.assertLess(place.index('If Not COPY_ZIP_TO_DESKTOP Then'), place.index('If CopyToDesktop('))
            self.assertIn('Desktop copy: off by setting', place)

    def test_disabled_keeps_zip_and_finish_in_output(self):
        self.scope['COPY_ZIP_TO_DESKTOP'] = False
        self.go(['P01a'])
        self.assertEqual(list(self.desktop.iterdir()), [])
        self.assertEqual(self.scope['LAST_SEND'], [self.zip_of()])
        self.assertIn(str(self.zip_of()), self.scope['LAST_FINISH'][0])
        self.assertTrue(any('Desktop copy: off by setting' in t for t in self.text))


class DrawingsDefault(PackageBase):
    def test_default_keeps_zip_in_output(self):
        self.assertFalse(self.twin()['COPY_ZIP_TO_DESKTOP'])
        rows, app, out, entries, run = self.run_package()
        self.assertEqual(self.scope['LAST_SEND'], [out.parent / (OUT_NAME + '.zip')])
        self.assertEqual(sw.desktop.copies, [])
        self.assertTrue(any('Desktop copy: off by setting' in e['Err.Description'] for e in entries))


if __name__ == '__main__':
    unittest.main()
