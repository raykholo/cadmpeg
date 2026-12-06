"""The volunteer-builder lessons of 2026-12-01 in the Python builders (Fusion, NX, FreeCAD): the zip, the Desktop hand-off,
run in parts, the per-recipe time budget, the preflight, the template chain, and a run path with no PowerShell or command prompt.
No CAD program is needed: the shared block is executed on its own, and each builder runs against its recording double."""
import contextlib
import io
import json
import os
import re
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path
from unittest import mock as umock

HERE = Path(__file__).resolve().parent
BUILDERS = HERE.parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(BUILDERS / 'gen'))
sys.path.insert(0, str(BUILDERS / 'mock'))

import core  # noqa: E402
import emit_freecad  # noqa: E402
import emit_nx  # noqa: E402
import nx_api  # noqa: E402
import test_freecad as fc_base  # noqa: E402
import test_fusion as fusion_base  # noqa: E402

TMP = os.environ.get('TMPDIR')
OUTSIDE_HOME = tempfile.gettempdir()
if Path(OUTSIDE_HOME).is_relative_to(Path.home()):
    OUTSIDE_HOME = '/var/tmp' if Path('/var/tmp').is_dir() else None
SHARED = BUILDERS / 'gen' / 'handoff_runtime.py'


def shared():
    scope = {'__name__': 'handoff'}
    exec('import json, os, re, sys, time, shutil, zipfile\nfrom pathlib import Path\n' + SHARED.read_text(encoding='utf-8'), scope)
    return scope


class SharedBlock(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ho = shared()

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=TMP)
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    # -- the zip: written in-process, every member's CRC-32 right, checked with zipfile's own test
    def test_zip_is_written_in_process_with_a_good_crc_for_every_member(self):
        members = []
        for name, data in (('a.step', b'ISO-10303-21;\n' * 50), ('results.json', b'[]\n'), ('empty.txt', b'')):
            (self.dir / name).write_bytes(data)
            members.append(self.dir / name)
        zip_path = self.ho['ho_write_zip'](self.dir / 'x.zip', members, 'Folder-1')
        with zipfile.ZipFile(zip_path) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(sorted(z.namelist()), ['Folder-1/a.step', 'Folder-1/empty.txt', 'Folder-1/results.json'])
            for info in z.infolist():
                self.assertEqual(info.CRC, zlib.crc32(z.read(info)) & 0xffffffff)
        self.assertEqual(self.ho['ho_verify_zip'](zip_path), '')
        with self.assertRaises(FileExistsError):
            self.ho['ho_write_zip'](zip_path, members, 'Folder-1')   # never overwrites

    def test_a_damaged_zip_is_not_handed_over(self):
        (self.dir / 'a.txt').write_bytes(b'x' * 4000)
        zip_path = self.ho['ho_write_zip'](self.dir / 'x.zip', [self.dir / 'a.txt'], 'F')
        raw = bytearray(zip_path.read_bytes())
        raw[60] ^= 0xFF                                    # flip a byte inside the stored data
        zip_path.write_bytes(bytes(raw))
        self.assertNotEqual(self.ho['ho_verify_zip'](zip_path), '')
        desktop = self.dir / 'Desk'
        desktop.mkdir()
        final, why = self.ho['ho_copy_to_desktop'](zip_path, desktop)
        self.assertIsNone(final)
        self.assertTrue(why)
        self.assertEqual(list(desktop.iterdir()), [])
        self.assertNotEqual(self.ho['ho_verify_zip'](self.dir / 'missing.zip'), '')

    # -- the Desktop
    def test_desktop_comes_from_the_system_resolver_never_from_the_environment(self):
        desk = self.dir / 'Desktop'
        desk.mkdir()
        ho = self.ho
        self.assertEqual(ho['ho_desktop']('win32', windows=lambda: str(desk)), desk)
        self.assertEqual(ho['ho_desktop']('darwin', mac=lambda: str(desk)), desk)
        self.assertEqual(ho['ho_desktop']('linux', linux=lambda: str(desk)), desk)
        self.assertIsNone(ho['ho_desktop']('win32', windows=lambda: str(self.dir / 'gone')))
        self.assertIsNone(ho['ho_desktop']('win32', windows=lambda: None))
        self.assertIsNone(ho['ho_desktop']('linux', linux=lambda: (_ for _ in ()).throw(OSError())))
        text = SHARED.read_text(encoding='utf-8')
        for forbidden in ('USERPROFILE', 'expanduser', 'Path.home', "'HOME'", 'HOMEPATH', 'HOMEDRIVE'):
            self.assertNotIn(forbidden, text)
        self.assertIn('SHGetKnownFolderPath', text)

    def test_only_the_checked_zip_reaches_the_desktop_and_nothing_is_overwritten(self):
        (self.dir / 'a.txt').write_text('hello')
        zip_path = self.ho['ho_write_zip'](self.dir / 'P-1.zip', [self.dir / 'a.txt'], 'F')
        desktop = self.dir / 'Desk'
        desktop.mkdir()
        shown = []
        first, note = self.ho['ho_hand_off'](zip_path, lambda: desktop, shown.append)
        second, _ = self.ho['ho_hand_off'](zip_path, lambda: desktop, shown.append)
        self.assertEqual((first, note), (desktop / 'P-1.zip', ''))
        self.assertEqual(second, desktop / 'P-1-2.zip')
        self.assertEqual(shown, [first, second])
        self.assertEqual(sorted(p.name for p in desktop.iterdir()), ['P-1-2.zip', 'P-1.zip'])
        self.assertTrue(zip_path.exists())                  # the original stays in the run folder

    def test_no_desktop_keeps_the_zip_where_it_is_and_says_so(self):
        (self.dir / 'a.txt').write_text('hello')
        zip_path = self.ho['ho_write_zip'](self.dir / 'P-1.zip', [self.dir / 'a.txt'], 'F')
        final, note = self.ho['ho_hand_off'](zip_path, lambda: None, lambda p: self.fail('nothing to show'))
        self.assertEqual(final, zip_path)
        self.assertIn('Desktop', note)
        text = self.ho['ho_finish_message']([{'id': 'P1', 'status': 'ok'}], final, 0, 1, note)
        self.assertIn('stayed in the run folder', text)
        self.assertTrue(text.endswith('Attach this file in the DM:\n' + str(zip_path)))

    def test_finish_message_ends_with_the_attach_line_and_names_the_next_part(self):
        rows = [{'id': 'P1', 'status': 'ok'}, {'id': 'P2', 'status': 'failed', 'skipped': True}, {'id': 'P3', 'status': 'not_scripted'}]
        text = self.ho['ho_finish_message'](rows, Path('/d/z.zip'), 2, 5)
        lines = text.splitlines()
        self.assertTrue(lines[0].startswith('Part 2 of 5: 3 recipes: 1 built, 1 failed, 1 not scripted'))
        self.assertIn('Skipped, over the 120 s budget: P2.', text)
        self.assertEqual(lines[-3:-1], ['Attach this file in the DM:', '/d/z.zip'])
        self.assertIn('part 3 of 5', lines[-1])
        self.assertIn('last part', self.ho['ho_finish_message'](rows, Path('/d/z.zip'), 5, 5))

    # -- run in parts
    def test_split_makes_parts_of_about_twenty_and_keeps_order(self):
        ho = self.ho
        items = ['R%02d' % i for i in range(45)]
        parts = ho['ho_split'](items)
        self.assertEqual([len(p) for p in parts], [20, 20, 5])
        self.assertEqual(sum(parts, []), items)
        self.assertEqual(ho['ho_split']([]), [[]])
        # recipes that do no work ride along in part 1 and do not count towards the 20
        mixed = [{'id': i, 'work': i % 3 != 0} for i in range(30)]
        parts = ho['ho_split'](mixed, 5, lambda r: r['work'])
        self.assertEqual(sum(1 for r in sum(parts, []) if r['work']), 20)
        self.assertEqual([sum(1 for r in p if r['work']) for p in parts], [5, 5, 5, 5])
        self.assertTrue(all(r['work'] for p in parts[1:] for r in p))
        self.assertEqual(sorted(r['id'] for r in sum(parts, [])), list(range(30)))

    def test_select_part_and_the_label_in_a_row(self):
        ho = self.ho
        items = list(range(45))
        self.assertEqual(ho['ho_select_part'](items, None), (items, 0, 1))
        chosen, number, count = ho['ho_select_part'](items, 3)
        self.assertEqual((chosen, number, count), (list(range(40, 45)), 3, 3))
        row = ho['ho_stamp_row']({'id': 'P1'}, number, count)
        self.assertEqual((row['part'], row['part_number'], row['part_count']), ('part 3 of 3', 3, 3))
        self.assertEqual(ho['ho_stamp_row']({'id': 'P1'}, 0, 1), {'id': 'P1'})   # a whole run adds nothing
        with self.assertRaisesRegex(ho['PreflightStop'], 'has 3 parts, so part 4 does not exist'):
            ho['ho_select_part'](items, 4)
        self.assertEqual(ho['ho_part_suffix'](2, 5), '-part-2-of-5')
        self.assertEqual(ho['ho_part_suffix'](0, 1), '')

    def test_part_request_order_and_bad_values(self):
        ho = self.ho
        script = self.dir / 'FixtureBuilder.py'
        script.write_text('')
        ask = lambda **kw: ho['ho_part_request'](str(script), env=kw.pop('env', {}), **kw)
        self.assertIsNone(ask())
        self.assertIsNone(ask(constant='all'))
        self.assertEqual(ask(constant=3), 3)
        (self.dir / 'part.txt').write_text('2  # the second part\n')
        self.assertEqual(ask(constant=3), 2)
        self.assertEqual(ask(env={'FIXTURE_PART': '4'}), 4)
        self.assertEqual(ask(env={'FIXTURE_PART': '4'}, injected=5), 5)
        (self.dir / 'part.txt').write_text('all\n')
        self.assertIsNone(ask())
        (self.dir / 'part.txt').write_text('two\n')
        with self.assertRaisesRegex(ho['PreflightStop'], 'must be a number'):
            ask()
        with self.assertRaises(ho['PreflightStop']):
            ho['ho_part_size'](env={'FIXTURE_PART_SIZE': '0'})
        self.assertEqual(ho['ho_part_size'](env={}), 20)
        self.assertEqual(ho['ho_part_size'](env={'FIXTURE_PART_SIZE': '7'}), 7)

    # -- the time budget
    def test_budget_checks_between_steps_with_a_clock_we_control(self):
        ho = self.ho
        now = [100.0]
        budget = ho['HoBudget'](120, lambda: now[0])
        budget.check('start')
        now[0] = 220.0
        budget.check('exactly at the limit is still fine')
        now[0] = 220.5
        with self.assertRaises(ho['BudgetExceeded']) as caught:
            budget.check('export')
        row = ho['budget_row']({'id': 'P1', 'status': 'ok', 'error': ''}, caught.exception)
        self.assertEqual((row['status'], row['skipped']), ('failed', True))
        self.assertIn('over the 120 s time budget (at step: export)', row['error'])
        ho['budget_step']('nothing running')                # outside a recipe it is a no-op

    # -- preflight
    def test_preflight_stops_once_with_the_first_problem_only(self):
        ho = self.ho
        calls = []
        checks = [lambda: calls.append('a') or '', lambda: calls.append('b') or 'Turn on X in menu Y.', lambda: calls.append('c') or 'other']
        with self.assertRaisesRegex(ho['PreflightStop'], '^Turn on X in menu Y.$'):
            ho['ho_preflight'](checks)
        self.assertEqual(calls, ['a', 'b'])
        ho['ho_preflight']([lambda: ''])
        self.assertEqual(ho['ho_output_probe'](self.dir), '')
        self.assertEqual(list(self.dir.iterdir()), [])
        self.assertIn('cannot be written', ho['ho_output_probe'](self.dir / 'no' / 'such'))

    # -- the template chain
    def test_chain_is_tried_in_order_and_a_raising_step_counts_as_not_found(self):
        ho = self.ho
        seen = []

        def step(name, value):
            def run():
                seen.append(name)
                if value == 'boom':
                    raise OSError('x')
                return value
            return name, run
        found, name = ho['ho_resolve_chain']([step('override', None), step('default', 'boom'), step('search', '/t/a'), step('picker', '/t/b')])
        self.assertEqual((found, name, seen), ('/t/a', 'search', ['override', 'default', 'search']))
        self.assertEqual(ho['ho_resolve_chain']([step('x', None)]), (None, ''))

    def test_bounded_search_is_case_insensitive_and_bounded(self):
        ho = self.ho
        deep = self.dir / 'a' / 'b' / 'c'
        deep.mkdir(parents=True)
        (deep / 'Template.SVG').write_text('x')
        self.assertEqual(ho['ho_bounded_find']([self.dir], 'template.svg'), deep / 'Template.SVG')
        self.assertIsNone(ho['ho_bounded_find']([self.dir], 'template.svg', max_depth=1))
        self.assertIsNone(ho['ho_bounded_find']([self.dir], 'template.svg', max_entries=2))
        self.assertIsNone(ho['ho_bounded_find']([self.dir / 'missing', None], 'template.svg'))


class VolunteerRunPath(unittest.TestCase):
    PATTERN = re.compile(r'(?i)powershell|\.ps1\b|\bcmd\.exe|\bcmd\s+/[ck]\b|\[.cmd.\s*,|compress-archive|\bwscript|\bcscript|os\.system|shell\s*=\s*True')
    FILES = ('fusion/FixtureBuilder/FixtureBuilder.py', 'fusion/fixture_job.py', 'nx/FixtureBuilderNX.py', 'freecad/build_freecad.py',
             'fusion/README.md', 'nx/README.md', 'freecad/README.md')

    def test_no_powershell_command_prompt_or_separate_script_in_what_a_volunteer_runs(self):
        for name in self.FILES:
            text = (BUILDERS / 'dist' / name).read_text(encoding='utf-8')
            self.assertIsNone(self.PATTERN.search(text), (name, self.PATTERN.search(text) and self.PATTERN.search(text).group(0)))
        for folder in ('fusion', 'nx', 'freecad'):
            self.assertEqual([p.name for p in (BUILDERS / 'dist' / folder).rglob('*.ps1')], [])

    def test_the_fusion_zip_holds_exactly_the_current_add_in_files(self):
        with zipfile.ZipFile(BUILDERS / 'dist/fusion/FixtureBuilder.zip') as z:
            self.assertIsNone(z.testzip())
            for name in ('FixtureBuilder.py', 'FixtureBuilder.manifest'):
                self.assertEqual(z.read('FixtureBuilder/' + name), (BUILDERS / 'dist/fusion/FixtureBuilder' / name).read_bytes())
            self.assertIn(b'Attach this file in the DM:', z.read('FixtureBuilder/FixtureBuilder.py'))

    def test_each_readme_documents_the_new_steps(self):
        for name in ('fusion', 'nx', 'freecad'):
            text = (BUILDERS / 'dist' / name / 'README.md').read_text(encoding='utf-8')
            for word in ('Attach this file in the DM:', 'Desktop', 'in parts', '120', 'API members to verify'):
                self.assertIn(word, text, (name, word))
        self.assertIn('Macro > Execute macro', (BUILDERS / 'dist/freecad/README.md').read_text(encoding='utf-8'))
        self.assertIn('File > Execute > NX Open', (BUILDERS / 'dist/nx/README.md').read_text(encoding='utf-8'))
        self.assertIn('Scripts and Add-Ins', (BUILDERS / 'dist/fusion/README.md').read_text(encoding='utf-8'))

    def test_no_user_or_computer_name_is_built_into_the_new_code(self):
        text = SHARED.read_text(encoding='utf-8')
        for forbidden in ('getpass', 'gethostname', 'socket', 'platform.node', 'USERNAME', 'COMPUTERNAME', 'getuser'):
            self.assertNotIn(forbidden, text)


class NXParts(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.source = emit_nx.emit(core.load_spec('nx'))['builders/dist/nx/FixtureBuilderNX.py']
        cls.scripted = [d['id'] for d in emit_nx.designs(core.load_spec('nx')) if 'not_scripted' not in d]

    def run_nx(self, env, patch=None):
        scope = {'__name__': 'nx_test', '__file__': 'FixtureBuilderNX.py'}
        exec(compile(self.source, scope['__file__'], 'exec'), scope)
        if patch:
            patch(scope)
        modules, session = nx_api.install()
        folder = tempfile.TemporaryDirectory(dir=OUTSIDE_HOME)   # NX refuses an output parent under the home folder
        self.addCleanup(folder.cleanup)
        with umock.patch.dict(sys.modules, modules), umock.patch.dict(os.environ, dict(env, FIXTURE_UNATTENDED='1', FIXTURE_OUTPUT=folder.name)):
            out, rows = scope['main']()
        return scope, out, rows, Path(folder.name)

    def test_a_part_has_its_own_folder_zip_and_part_k_of_n_in_every_row(self):
        scope, out, rows, parent = self.run_nx({'FIXTURE_PART': '2', 'FIXTURE_PART_SIZE': '10'})
        count = -(-len(self.scripted) // 10)   # parts of 10 scripted designs, rounded up
        self.assertGreater(count, 2)
        self.assertTrue(out.name.endswith('-part-2-of-%d' % count))
        self.assertEqual({r['part'] for r in rows}, {'part 2 of %d' % count})
        self.assertEqual({(r['part_number'], r['part_count']) for r in rows}, {(2, count)})
        self.assertEqual([r['id'] for r in rows], self.scripted[10:20])           # not-scripted designs ride along in part 1 only
        self.assertEqual({r['status'] for r in rows}, {'ok'})
        results = json.loads((out / 'results.json').read_text())
        self.assertEqual({r['part'] for r in results}, {'part 2 of %d' % count})
        zips = list(parent.glob('*.zip'))
        self.assertEqual(len(zips), 1)
        self.assertIn('-part-2-of-%d' % count, zips[0].name)
        with zipfile.ZipFile(zips[0]) as z:
            self.assertIsNone(z.testzip())
            self.assertIn('part 2 of %d' % count, z.read('FixtureBuilder.log').decode())
        _, _, first, _ = self.run_nx({'FIXTURE_PART': '1', 'FIXTURE_PART_SIZE': '10'})
        declined = len(emit_nx.designs(core.load_spec('nx'))) - len(self.scripted)
        self.assertEqual(len(first), 10 + declined)                                  # 10 built and every declined design
        self.assertEqual(sum(r['status'] == 'ok' for r in first), 10)

    def test_a_whole_run_adds_no_part_keys_and_a_part_past_the_end_stops(self):
        _, out, rows, _ = self.run_nx({})
        self.assertFalse(any('part' in r for r in rows))
        self.assertNotIn('-part-', out.name)
        with self.assertRaisesRegex(Exception, 'does not exist'):
            self.run_nx({'FIXTURE_PART': '9'})

    def test_a_recipe_over_its_budget_is_skipped_recorded_and_the_run_goes_on(self):
        def patch(scope):
            real = scope['budget_start']
            scope['budget_start'] = lambda seconds=None, clock=None: real(-1)   # every check is already over the budget
        _, out, rows, _ = self.run_nx({}, patch)
        built = [r for r in rows if r['id'] in self.scripted]
        self.assertEqual(len(built), len(self.scripted))
        self.assertTrue(all(r['status'] == 'failed' and r.get('skipped') for r in built))
        self.assertTrue(all('time budget' in r['error'] for r in built))
        self.assertEqual([r['status'] for r in rows if r['id'] not in self.scripted][:1], ['not_scripted'])
        self.assertEqual(len(list(out.parent.glob('*.zip'))), 1)

    def test_no_zip_leaves_for_the_desktop_in_an_unattended_run(self):
        scope, out, rows, parent = self.run_nx({})
        self.assertEqual(scope['LAST_RUN']['archive'], next(parent.glob('*.zip')))


class FusionRuns(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=TMP)
        self.addCleanup(self.tmp.cleanup)

    def run_fusion(self, extra=None, spec=None, prepare=None, dialog=False):
        spec = spec or json.loads(fusion_base.SAMPLE.read_text())
        outputs = fusion_base.emitter.emit(spec, common=False)
        key = 'builders/dist/fusion/FixtureBuilder/FixtureBuilder.py'
        api, app, design, log = fusion_base.mock.make_api()
        boxes = []
        app.userInterface.messageBox = boxes.append
        ns = {'__name__': 'test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': self.tmp.name, **(extra or {})}
        if dialog:
            ns['SHOW_RESULT_DIALOG'] = True
        exec(compile(outputs[key], key, 'exec'), ns)
        if prepare:
            prepare(app, ns)
        return ns, app, api, boxes

    def test_parts_split_the_recipes_and_each_part_has_its_own_folder_and_zip(self):
        ns, app, api, _ = self.run_fusion()
        ids = [r['id'] for r in ns['RECIPES'] if r.get('scripted', True)]
        self.assertGreaterEqual(len(ids), 5)
        ns, app, api, _ = self.run_fusion({'PART': 2, 'PART_SIZE': 2})
        rows = ns['main'](app, api)
        count = -(-len(ids) // 2)
        self.assertEqual([r['id'] for r in rows], ids[2:4])
        self.assertEqual({r['part'] for r in rows}, {'part 2 of %d' % count})
        folder = next(Path(self.tmp.name).iterdir())
        self.assertTrue(folder.name.endswith('-part-2-of-%d' % count), folder.name)
        zips = list(folder.glob('*.zip'))
        self.assertEqual(len(zips), 1)
        self.assertIn('-part-2-of-%d' % count, zips[0].name)
        with zipfile.ZipFile(zips[0]) as z:
            self.assertIsNone(z.testzip())
            self.assertIn('part 2 of %d' % count, z.read(next(n for n in z.namelist() if n.endswith('FixtureBuilder.log'))).decode())

    def test_part_txt_beside_the_script_picks_the_part(self):
        script = Path(self.tmp.name) / 'FixtureBuilder.py'
        (Path(self.tmp.name) / 'part.txt').write_text('1')
        ns, app, api, _ = self.run_fusion({'__file__': str(script), 'PART_SIZE': 2})
        rows = ns['main'](app, api)
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(r['part'].startswith('part 1 of ') for r in rows))

    def test_over_budget_recipe_is_skipped_and_recorded(self):
        ns, app, api, _ = self.run_fusion()
        real = ns['budget_start']
        ns['budget_start'] = lambda seconds=None, clock=None: real(-1)
        rows = ns['main'](app, api)
        scripted = [r for r in rows if r['status'] != 'not_scripted']
        self.assertTrue(scripted)
        self.assertTrue(all(r['status'] == 'failed' and r['skipped'] and 'time budget' in r['error'] for r in scripted))
        self.assertEqual(sum('skipped' in r for r in rows), len(scripted))

    def test_missing_manufacture_stops_once_before_any_folder_is_made(self):
        ns, app, api, boxes = self.run_fusion({'RECIPE_FILTER': ['M01a']}, spec=core.load_spec('fusion'), dialog=True,
                                              prepare=lambda app, ns: setattr(app.userInterface.workspaces, 'itemById', lambda identifier: None))
        self.assertTrue(any(r['id'] == 'M01a' and r.get('scripted', True) for r in ns['RECIPES']))
        with self.assertRaises(ns['PreflightStop']) as caught:
            ns['main'](app, api)
        self.assertIn('Manufacture workspace is not available', str(caught.exception))
        self.assertEqual(boxes, [str(caught.exception)])                       # one box
        self.assertEqual(list(Path(self.tmp.name).iterdir()), [])              # nothing was started

    def test_preflight_checks_are_empty_when_no_manufacture_recipe_is_selected(self):
        ns, app, api, _ = self.run_fusion()
        app.userInterface.workspaces.itemById = lambda identifier: None
        self.assertEqual([c() for c in ns['preflight_checks'](app, [{'id': 'P01a'}])], [''])

    def test_the_output_folder_is_probed_once_before_recipe_one(self):
        ns, app, api, boxes = self.run_fusion(dialog=True)
        ns['ho_output_probe'] = lambda folder, hint='': 'The output folder cannot be written to (PermissionError). Nothing was started.'
        with self.assertRaises(ns['PreflightStop']):
            ns['main'](app, api)
        self.assertEqual(len(boxes), 1)


class FreeCADRuns(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=TMP)
        self.addCleanup(self.tmp.cleanup)
        self.rt = fc_base.load_runtime()
        self.fake = fc_base.FakeFreeCAD()
        self.mods = {'FreeCAD': self.fake, 'Part': umock.MagicMock(), 'Sketcher': umock.MagicMock(), 'Import': umock.MagicMock()}

        def build_design(app, recipe, out, fc, part, sketcher, importer):
            (out / (recipe['id'] + '.FCStd')).write_text('n')
            (out / (recipe['id'] + '.step')).write_text('s')
            return recipe['id'] + '.FCStd', recipe['id'] + '.step', []
        self.rt['build_design'] = build_design
        self.rt['main'].__globals__['build_design'] = build_design
        self.rt['find_template'] = lambda *a: Path('stock-template.svg')

    def run_main(self, env, desktop=None):
        env = dict({'FIXTURE_OUTPUT': self.tmp.name}, **env)
        if desktop is not None:
            self.rt['ho_desktop'] = lambda: desktop
            self.rt['ho_reveal'] = lambda path: None
        out = io.StringIO()
        with umock.patch.dict(os.environ, env), umock.patch.dict(sys.modules, self.mods), contextlib.redirect_stdout(out):
            results = self.rt['main']()
        return results, out.getvalue()

    def test_parts_rows_folder_and_zip(self):
        results, _ = self.run_main({'FIXTURE_FILTER': 'P01a,P01b,P02a,P02b,P04a', 'FIXTURE_PART': '2', 'FIXTURE_PART_SIZE': '2',
                                    'FIXTURE_DESKTOP': 'off'})
        self.assertEqual([r['id'] for r in results], ['P02a', 'P02b'])
        self.assertEqual({r['part'] for r in results}, {'part 2 of 3'})
        folder = next(Path(self.tmp.name).iterdir())
        self.assertTrue(folder.name.endswith('-part-2-of-3'))
        zip_path = next(folder.glob('*.zip'))
        self.assertIn('-part-2-of-3', zip_path.name)
        self.assertEqual(self.rt['ho_verify_zip'](zip_path), '')
        rows = json.loads((folder / 'results.json').read_text())
        self.assertEqual({r['part'] for r in rows}, {'part 2 of 3'})
        self.assertIn('part 2 of 3', (folder / 'run.log').read_text())

    def test_a_person_gets_the_zip_on_the_desktop_and_the_attach_line(self):
        desktop = Path(self.tmp.name) / 'Desktop'
        desktop.mkdir()
        results, printed = self.run_main({'FIXTURE_FILTER': 'P01a,P01b'}, desktop)
        copied = list(desktop.glob('*.zip'))
        self.assertEqual(len(copied), 1)
        self.assertTrue(printed.rstrip().endswith('Attach this file in the DM:\n' + str(copied[0])))
        folder = next(p for p in Path(self.tmp.name).iterdir() if p != desktop)
        self.assertNotIn(str(desktop), (folder / 'run.log').read_text())      # the log never gets the Desktop path
        with zipfile.ZipFile(copied[0]) as z:
            self.assertIsNone(z.testzip())
            self.assertNotIn(str(desktop), b''.join(z.read(n) for n in z.namelist()).decode('utf-8', 'ignore'))

    def test_unattended_run_stays_in_the_run_folder(self):
        desktop = Path(self.tmp.name) / 'Desktop'
        desktop.mkdir()
        _, printed = self.run_main({'FIXTURE_FILTER': 'P01a', 'FIXTURE_UNATTENDED': '1'}, desktop)
        self.assertEqual(list(desktop.iterdir()), [])
        self.assertNotIn('Attach this file', printed)

    def test_over_budget_recipe_is_skipped_and_recorded(self):
        real = self.rt['budget_start']
        self.rt['budget_start'] = lambda seconds=None, clock=None: real(-1)

        def build_design(app, recipe, out, fc, part, sketcher, importer):
            self.rt['budget_step']('a step')
            return recipe['id'] + '.FCStd', recipe['id'] + '.step', []
        self.rt['build_design'] = build_design
        self.rt['main'].__globals__['build_design'] = build_design
        results, _ = self.run_main({'FIXTURE_FILTER': 'P01a,P01b', 'FIXTURE_DESKTOP': 'off'})
        self.assertTrue(all(r['status'] == 'failed' and r['skipped'] for r in results))

    def test_missing_template_stops_once_before_any_folder_is_made(self):
        self.rt['find_template'] = lambda *a: None
        with self.assertRaisesRegex(self.rt['PreflightStop'], 'no TechDraw page templates'):
            self.run_main({'FIXTURE_FILTER': 'P01a,D05a', 'FIXTURE_DESKTOP': 'off'})
        self.assertEqual(list(Path(self.tmp.name).iterdir()), [])

    def test_a_missing_module_stops_once(self):
        self.mods['Sketcher'] = None   # a None entry makes the import fail
        with self.assertRaisesRegex(self.rt['PreflightStop'], 'cannot load its Sketcher module'):
            self.run_main({'FIXTURE_FILTER': 'P01a', 'FIXTURE_DESKTOP': 'off'})

    def test_missing_sheetmetal_stops_only_when_nothing_else_is_selected(self):
        def missing(fc):
            raise self.rt['NotScripted']('no add-on')
        self.rt['load_sheetmetal'] = missing
        scripted_s = next(r['id'] for r in self.rt['RECIPES'] if r['id'][0] == 'S' and r.get('scripted', True))
        with self.assertRaisesRegex(self.rt['PreflightStop'], 'Addon manager'):
            self.run_main({'FIXTURE_FILTER': scripted_s, 'FIXTURE_DESKTOP': 'off'})
        results, _ = self.run_main({'FIXTURE_FILTER': scripted_s + ',P01a', 'FIXTURE_DESKTOP': 'off'})
        folder = next(Path(self.tmp.name).iterdir())
        self.assertIn('NOTE The SheetMetal add-on is not installed', (folder / 'run.log').read_text())
        self.assertEqual(len(results), 2)

    def test_template_chain_order_override_then_stock_then_search(self):
        rt = fc_base.load_runtime()
        root = Path(self.tmp.name)
        rel = Path('ISO/A4_Landscape_TD.svg')
        for place in ('override', 'resource/Mod/TechDraw/Templates', 'home/deep/er'):
            target = root / place / (rel if place != 'home/deep/er' else rel.name)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text('<svg/>')
        fake = umock.MagicMock()
        fake.getResourceDir.return_value = str(root / 'resource')
        fake.getHomePath.return_value = str(root / 'home')
        fake.getUserAppDataDir.return_value = str(root / 'nowhere')
        found = rt['find_template']
        with umock.patch.dict(os.environ, {'FIXTURE_TECHDRAW_TEMPLATES': str(root / 'override')}):
            self.assertEqual(found(fake, 'A4', 'landscape'), root / 'override' / rel)
        rt['TEMPLATE_FOUND'].clear()
        with umock.patch.dict(os.environ, {}, clear=False):
            os.environ.pop('FIXTURE_TECHDRAW_TEMPLATES', None)
            self.assertEqual(found(fake, 'A4', 'landscape'), root / 'resource/Mod/TechDraw/Templates' / rel)
            rt['TEMPLATE_FOUND'].clear()
            (root / 'resource/Mod/TechDraw/Templates' / rel).unlink()
            self.assertEqual(found(fake, 'A4', 'landscape'), root / 'home/deep/er' / rel.name)
            rt['TEMPLATE_FOUND'].clear()
            (root / 'home/deep/er' / rel.name).unlink()
            self.assertIsNone(found(fake, 'A4', 'landscape'))


if __name__ == '__main__':
    unittest.main()
