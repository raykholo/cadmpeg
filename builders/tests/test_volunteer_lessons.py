"""Lessons from volunteer runs on fresh, locked-down machines (2026-12-01), for the Inventor builder.

No CAD program is needed: the Inventor Python builder runs against the recording COM model, and the iLogic rule is
checked as text (their compile gate is builders/ci). Checked here: the zip is readable and every CRC passes, the run in parts and its
"part k of N", the preflight stop message, the order of the template chain (with fakes), the time budget, the Desktop hand-off, and that no
.ps1, powershell or cmd is in what a volunteer runs.
"""
import contextlib
import io
import os
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock as umock

import test_inventor as base
from test_inventor import LANE_TMP, ROOT, SAMPLE, generated, mock

DIST = ROOT / 'builders' / 'dist'


def designs(module, count):
    return [dict(id='R%02d' % number, scripted=True, ops=module.DESIGNS[0]['ops']) for number in range(1, count + 1)]


class Run:
    """One run of the generated Inventor builder with output captured."""
    def __init__(self, module, env=None, major=22, configure=None):
        self.module, self.env, self.major, self.configure = module, env or {}, major, configure

    def __call__(self, directory, items):
        app = mock.Application(items[0], major=self.major)
        if self.configure:
            self.configure(app)
        for item in items:
            mock.prepare_design(app, item, directory, self.module)
        out = io.StringIO()
        with contextlib.redirect_stdout(out), umock.patch.dict(os.environ, dict(self.env, FIXTURE_UNATTENDED='1')):
            try:
                rows = self.module.run(app, directory, items)
            except self.module.PreflightStop as stop:
                return app, None, out.getvalue(), stop
        return app, rows, out.getvalue(), None


class ZipWriter(unittest.TestCase):
    def test_the_zip_opens_with_the_standard_reader_and_every_crc_passes(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module)(directory, designs(module, 2))
            self.assertIsNone(stop)
            zip_path = next(Path(directory).rglob('*.zip'))
            with zipfile.ZipFile(zip_path) as archive:
                self.assertIsNone(archive.testzip())
                names = archive.namelist()
                self.assertTrue(all('\\' not in name for name in names))
                self.assertIn(next(n for n in names if n.endswith('results.json')), names)
                for info in archive.infolist():
                    self.assertEqual(zipfile.ZipFile.read(archive, info.filename).__len__(), info.file_size)
            module.check_zip(zip_path)
            damaged = Path(directory) / 'damaged.zip'
            data = bytearray(zip_path.read_bytes())
            data[40] ^= 0xFF   # inside the first member
            damaged.write_bytes(bytes(data))
            with self.assertRaises(Exception):
                module.check_zip(damaged)


class HandOff(unittest.TestCase):
    def test_only_the_finished_checked_zip_is_copied_to_the_desktop_and_never_overwritten(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module)(Path(directory) / 'out', designs(module, 1))
            zip_path = next((Path(directory) / 'out').rglob('*.zip'))
            desktop = Path(directory) / 'Desktop'
            desktop.mkdir()
            first = module.hand_off(zip_path, str(desktop))
            second = module.hand_off(zip_path, str(desktop))
            self.assertEqual((first.parent, first.name), (desktop, zip_path.name))
            self.assertEqual(second.name, zip_path.stem + '-2.zip')
            self.assertEqual(first.read_bytes(), zip_path.read_bytes())
            self.assertEqual(sorted(p.name for p in desktop.iterdir()), sorted([first.name, second.name]))
            # no Desktop (or one that cannot be written): the zip where it is
            self.assertEqual(module.hand_off(zip_path, ''), zip_path)
            self.assertEqual(module.hand_off(zip_path, str(desktop / 'missing')), zip_path)

    def test_the_desktop_is_asked_of_windows_never_built_from_the_profile(self):
        module = generated(SAMPLE)
        self.assertEqual(module.desktop_folder(), '')   # not Windows: it does not guess
        source = (DIST / 'inventor/build_inventor.py').read_text()
        body = source[source.index('def desktop_folder'):source.index('def hand_off')]
        self.assertIn('SHGetKnownFolderPath', body)
        self.assertIn('SpecialFolders("Desktop")', body)
        self.assertNotRegex(body.split('"""')[2], r'environ|expanduser|Path\.home|getenv')

    def test_the_end_message_ends_with_the_attach_line_and_the_full_path(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module)(directory, designs(module, 1))
            zip_path = next(Path(directory).rglob('*.zip'))
        lines = text.strip().splitlines()
        self.assertEqual(lines[-2], 'Attach this file in the DM:')
        self.assertEqual(lines[-1], str(zip_path))


class InParts(unittest.TestCase):
    def test_split_and_plan(self):
        module = generated(SAMPLE)
        self.assertEqual(module.split_parts(list('abcde'), 2), [['a', 'b'], ['c', 'd'], ['e']])
        self.assertEqual(module.split_parts([], 20), [[]])
        self.assertEqual(module.part_size_from_env({'FIXTURE_PART_SIZE': '1'}), 20)
        self.assertEqual(module.part_size_from_env({'FIXTURE_PART_SIZE': '7'}), 7)
        self.assertEqual(module.part_size_from_env({'FIXTURE_PART_SIZE': ''}), 0)
        self.assertEqual(module.part_size_from_env({'FIXTURE_PART_SIZE': 'x'}), 0)

    def test_each_part_is_its_own_folder_and_zip_with_part_k_of_n_and_the_next_run_builds_the_next_part(self):
        module = generated(SAMPLE)
        items = designs(module, 5)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            run = Run(module, env={'FIXTURE_PART_SIZE': '2'})
            seen = []
            for expected_part in (1, 2, 3):
                app, rows, text, stop = run(directory, items)
                self.assertIsNone(stop)
                self.assertEqual({row['part'] for row in rows}, {'part %d of 3' % expected_part})
                self.assertEqual([row['id'] for row in rows], [item['id'] for item in items[(expected_part - 1) * 2:expected_part * 2]])
                folder = next(Path(directory).glob('*part-%d-of-3*' % expected_part))
                self.assertTrue(folder.is_dir())
                zips = list(folder.glob('*.zip'))
                self.assertEqual(len(zips), 1)
                self.assertIn('part-%d-of-3' % expected_part, zips[0].name)
                import json
                saved = json.loads((folder / 'results.json').read_text())
                self.assertEqual({row['part'] for row in saved}, {'part %d of 3' % expected_part})
                self.assertIn('Part %d of 3 is done.' % expected_part, text)
                self.assertIn('run this builder again for part %d' % (expected_part + 1) if expected_part < 3 else 'That was the last part', text)
                seen.append(folder.name)
            self.assertEqual(len(set(seen)), 3)
            app, rows, text, stop = run(directory, items)   # everything is done
            self.assertIsNotNone(stop)
            self.assertIn('All 3 parts are done', str(stop))
            app, rows, text, stop = Run(module, env={'FIXTURE_PART_SIZE': '2', 'FIXTURE_PART': '2'})(directory, items)   # part 2 on request
            self.assertEqual({row['part'] for row in rows}, {'part 2 of 3'})

    def test_parts_and_a_shared_folder_cannot_be_combined(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module, env={'FIXTURE_PART_SIZE': '2', 'FIXTURE_SHARED_FOLDER': '1'})(directory, designs(module, 3))
            self.assertIn('cannot be used together', str(stop))


class Budget(unittest.TestCase):
    def test_a_recipe_over_its_budget_is_skipped_recorded_and_the_run_carries_on(self):
        module = generated(SAMPLE)
        self.assertEqual(module.RECIPE_SECONDS, 120)
        module.RECIPE_SECONDS = -1   # every recipe is already over budget at its first step
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module)(directory, designs(module, 2))
        self.assertEqual([row['id'] for row in rows], ['R01', 'R02'])
        for row in rows:
            self.assertEqual(row['status'], 'failed')
            self.assertTrue(row['skipped'])
            self.assertTrue(row['error'].startswith('skipped:'))
        self.assertIn('Skipped, over the -1 second budget of one recipe: R01, R02.', text)
        self.assertFalse(any(c[0] == 'Document.SaveAs' for c in app.calls))

    def test_three_identical_failures_stop_the_run_once(self):
        module = generated(SAMPLE)
        def failing(app):
            app.fail_method = 'ExtrudeFeatures.Add'
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module, configure=failing)(directory, designs(module, 6))
        self.assertEqual(len(rows), 3)
        self.assertIn('Stopped after 3 recipes failed with the same error', text)


class Preflight(unittest.TestCase):
    def test_a_translator_add_in_that_is_off_stops_the_run_once_naming_the_menu(self):
        module = generated(SAMPLE)
        def off(app):
            def missing(guid):
                raise RuntimeError('no such add-in')
            app.ApplicationAddIns.ItemById = missing
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            app, rows, text, stop = Run(module, configure=off)(directory, designs(module, 4))
            self.assertIsNone(rows)
            self.assertEqual(str(stop).count('STEP translator add-in is off'), 1)
            self.assertIn('Tools > Add-Ins', str(stop))
            self.assertFalse(any(c[0] == 'Documents.Add' for c in app.calls))   # nothing was built, not even one recipe
            self.assertEqual(list(Path(directory).iterdir()), [])

    def test_an_output_folder_that_cannot_be_written_stops_the_run_once(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            blocker = Path(directory) / 'blocker'
            blocker.write_text('a file where the folder should go')
            app, rows, text, stop = Run(module)(str(blocker / 'out'), designs(module, 2))
        self.assertIn('output folder cannot be written to', str(stop))

    def test_the_template_chain_runs_in_order_and_stops_at_the_first_that_works(self):
        module = generated(SAMPLE)
        app = mock.Application(major=22)
        calls = []
        def step(name, result):
            def run(app, doc_type, ctx):
                calls.append(name)
                return result
            return run
        for results, expected in (
                ((None, None, None, None, {'path': '', 'metric': False}), ['configured', 'default', 'search', 'remembered', 'blank']),
                ((None, None, {'path': 'found.ipt', 'metric': False}, None, None), ['configured', 'default', 'search']),
                (({'path': 'mine.ipt', 'metric': False}, None, None, None, None), ['configured']),
        ):
            calls.clear()
            names = ('configured', 'default', 'search', 'remembered', 'blank')
            with umock.patch.object(module, 'TEMPLATE_STEPS', tuple((n, step(n, r)) for n, r in zip(names, results))), \
                    umock.patch.object(module, 'template_works', lambda a, t, f: True):
                found = module.resolve_template(app, 12290, {'env': {}})
            self.assertEqual(calls, expected)
            self.assertEqual(found['step'], expected[-1])

    def test_a_choice_that_cannot_make_a_document_falls_through_and_when_nothing_works_the_run_stops_once(self):
        module = generated(SAMPLE)
        app = mock.Application(major=22)
        tried = []
        def works(app, doc_type, found):
            tried.append(found['step'])
            return False
        steps = tuple((name, (lambda n: lambda a, t, c: {'path': n + '.ipt', 'metric': False})(name)) for name in ('configured', 'search', 'blank'))
        with umock.patch.object(module, 'TEMPLATE_STEPS', steps), umock.patch.object(module, 'template_works', works):
            with self.assertRaises(module.PreflightStop) as stop:
                module.resolve_template(app, 12290, {'env': {}})
        self.assertEqual(tried, ['configured', 'search', 'blank'])
        self.assertIn('Inventor has no part template that makes a document', str(stop.exception))
        self.assertIn('Modify', str(stop.exception))

    def test_templates_that_are_not_installed_are_found_by_the_bounded_search(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            deep = Path(directory) / 'Templates' / 'Metric'
            deep.mkdir(parents=True)
            (deep / 'Standard (mm).ipt').write_text('t')
            (Path(directory) / 'Templates' / 'Standard.ipt').write_text('t')
            (Path(directory) / 'Templates' / 'Standard.IAM').write_text('t')
            found = module.find_templates([directory], ('.ipt',))
            self.assertEqual([Path(p).name for p in found], ['Standard (mm).ipt', 'Standard.ipt'])   # metric first, case-insensitive
            self.assertEqual([Path(p).name for p in module.find_templates([directory], ('.iam',))], ['Standard.IAM'])
            self.assertEqual(module.find_templates([directory], ('.ipt',), depth=0), [])   # bounded by depth
            self.assertEqual(module.find_templates([directory], ('.ipt',), limit=1), [])   # and by entries looked at
            app = mock.Application(major=22)
            app.FileManager.GetTemplateFile = lambda *args: ''
            with umock.patch.object(module, 'template_search_roots', lambda a, e=None: [directory]):
                found = module.resolve_template(app, 12290, {'env': {}, 'unattended': True, 'pick': lambda *a: None})
            self.assertEqual(found['step'], 'search')
            self.assertTrue(found['path'].endswith('Standard (mm).ipt'))

    def test_a_picked_template_is_remembered_for_the_next_run_and_nobody_is_asked_when_unattended(self):
        module = generated(SAMPLE)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            chosen = Path(directory) / 'mine.ipt'
            chosen.write_text('t')
            memory = str(Path(directory) / 'fixture-templates.json')
            asked = []
            app = mock.Application(major=22)
            app.FileManager.GetTemplateFile = lambda *args: ''
            ctx = {'env': {}, 'memory': memory, 'unattended': False, 'pick': lambda kind, suffixes: asked.append(kind) or str(chosen)}
            with umock.patch.object(module, 'template_search_roots', lambda a, e=None: []):
                self.assertEqual(module.resolve_template(app, 12290, ctx)['step'], 'remembered')
                self.assertEqual(asked, ['part'])
                asked.clear()
                self.assertEqual(module.resolve_template(app, 12290, dict(ctx, pick=lambda *a: asked.append('again')))['step'], 'remembered')
                self.assertEqual(asked, [])   # remembered, not asked again
                self.assertEqual(module.resolve_template(app, 12291, dict(ctx, unattended=True, pick=lambda *a: asked.append('no')))['step'], 'blank')
                self.assertEqual(asked, [])


class NoSeparateScripts(unittest.TestCase):
    """What a volunteer runs: no powershell.exe, no cmd, no .ps1 step, no Compress-Archive."""
    BAD = re.compile(r'(?i)powershell|\.ps1|cmd\.exe|\bcmd /|Compress-Archive|WScript\.Shell.*Run|Shell\(')

    def test_the_inventor_python_builder_and_the_ilogic_rule_start_nothing_but_explorer(self):
        for name in ('inventor/build_inventor.py', 'inventor/build_inventor.vb'):
            text = (DIST / name).read_text()
            self.assertIsNone(self.BAD.search(text), name)
            starts = re.findall(r'(?:Popen\(|Process\.Start\()([^)\n]*)', text)
            self.assertTrue(starts)
            self.assertTrue(all('explorer' in s for s in starts), starts)

    def test_the_inventor_readme_leads_with_the_route_inside_inventor_for_locked_down_machines(self):
        readme = (DIST / 'inventor/README.md').read_text()
        self.assertRegex(readme, r'blocks terminals, PowerShell or `\.bat` files, use the route inside Inventor')


class EnvironmentReads(unittest.TestCase):
    def test_an_unset_environment_variable_never_reaches_trim(self):
        # 2026.12.01.1: CStr(Environment.GetEnvironmentVariable("FIXTURE_PART_SIZE")).Trim() threw NullReferenceException
        # whenever the variable was unset (every volunteer): CStr keeps a String Nothing as Nothing.
        rule = (DIST / 'inventor/build_inventor.vb').read_text()
        self.assertNotIn('CStr(Environment.GetEnvironmentVariable(', rule)
        self.assertNotIn('CStr(System.Environment.GetEnvironmentVariable(', rule)
        self.assertNotRegex(rule, r'GetEnvironmentVariable\([^()]*\)\.')


class Versions(unittest.TestCase):
    def test_the_builders_carry_a_new_version(self):
        # The built script carries the emitter's version (bumped whenever the Inventor output changes).
        version = re.search(r"^BUILDER_VERSION = '([0-9.]+)'", (ROOT / 'builders/gen/emit_inventor.py').read_text(), re.M).group(1)
        self.assertIn(version, (DIST / 'inventor/build_inventor.py').read_text())
        # 2026.12.01.1 was the broken Inventor release: every later build must carry a newer version, and the dist files
        # must carry the generator's current one (not pinned here, so each bump does not need a test edit).
        dist = (DIST / 'inventor/build_inventor.py').read_text()
        versions = re.findall(r'20\d\d\.\d\d\.\d\d\.\d+', dist)
        self.assertTrue(versions)
        self.assertTrue(all(tuple(map(int, v.split('.'))) > (2026, 12, 1, 1) for v in versions), versions)


if __name__ == '__main__':
    unittest.main()
