"""Run generated entry points with a recording Fusion API, without Fusion."""
import importlib.util
import io
import json
import os
from pathlib import Path
import sys
import time
import tempfile
import types
import unittest
import zipfile
import unittest.mock as umock

ROOT = Path(__file__).resolve().parents[2]


def load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


emitter = load('emit_fusion', ROOT / 'builders/gen/emit_fusion.py')
mock = load('fusion_api', ROOT / 'builders/mock/fusion_api.py')
SAMPLE = Path(__file__).with_name('fixtures_fusion_sample.json')
SPEC = ROOT / 'builders/spec/recipes/fusion.json'


class FusionTests(unittest.TestCase):
    def setUp(self):
        if not os.environ.get('TMPDIR'):
            raise RuntimeError('Set the Fusion lane TMPDIR before running tests')
        self.tmp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.tmp.cleanup)

    def execute(self, spec, queue=False, fail=None, extra=None, prepare=None):
        # These tests pin the Fusion-only recipes; the common ones have test_fusion_common.
        outputs = emitter.emit(spec, common=False)
        key = 'builders/dist/fusion/fixture_job.py' if queue else 'builders/dist/fusion/FixtureBuilder/FixtureBuilder.py'
        api, app, design, log = mock.make_api()
        design.exportManager.fail = fail
        if prepare:
            prepare(design)
        namespace = {'__name__': 'job' if queue else 'test', 'adsk': api, 'app': app,
                     'FIXTURE_OUTPUT': self.tmp.name, **(extra or {})}
        exec(compile(outputs[key], key, 'exec'), namespace)
        if not queue:
            namespace['main'](app, api)
        folder = Path(self.tmp.name) / (namespace['SCRIPT_NAME'] + '-Fusion-' + namespace['BUILDER_VERSION'])
        rows = json.loads((folder / 'results.json').read_text())
        return namespace, rows, log, folder, design

    def test_sample_every_variant(self):
        spec = json.loads(SAMPLE.read_text())
        namespace, rows, log, folder, _ = self.execute(spec)
        self.assertEqual([r['id'] for r in rows], [r['id'] for r in emitter._recipes(spec)])
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
        self.assertEqual(sum(c[0] == 'close' for c in log), len(rows))
        self.assertTrue(all(c == ('close', False) for c in log if c[0] == 'close'))
        features = [c[1] for c in log if c[0] == 'feature']
        self.assertEqual(features, ['extrude', 'extrude', 'revolve', 'revolve', 'extrude', 'hole',
                                   'extrude', 'hole', 'extrude', 'fillet', 'extrude', 'fillet',
                                   'extrude', 'chamfer', 'extrude', 'chamfer'])
        self.assertIn(('extent', '12 mm', 0), log)
        self.assertIn(('angle', False, '270 deg'), log)
        self.assertIn(('counterbore', '5 mm', '9 mm', '3 mm'), log)
        self.assertIn(('variable_fillet', 1, '1 mm', '3 mm', True), log)
        self.assertIn(('two_chamfer', 1, '1 mm', '2 mm', False, True), log)
        self.assertIn(('angle_chamfer', 1, '2 mm', '30 deg', True, True), log)
        for row in rows:
            self.assertEqual(row['files'], [row['id']+'.f3d', row['id']+'.step'])
            self.assertNotIn('PRIVATE', (folder / row['files'][1]).read_text())
        with zipfile.ZipFile(folder / 'Fusion-2.0.12345-12345.zip') as archive:
            self.assertEqual(len(archive.namelist()), 2*len(rows)+2)
            names = archive.namelist()
            self.assertIn('Fusion-2.0.12345-12345/FixtureBuilder.log', names)
            self.assertNotIn('Fusion-2.0.12345-12345/run.log', names)
            zipped_log = archive.read('Fusion-2.0.12345-12345/FixtureBuilder.log').decode()
        # The portal reads the builder version from the zipped log and from every results row.
        version = namespace['BUILDER_VERSION']
        self.assertIn(' builder=' + version + ' recipe=setup step=Fixture Builder ' + version, zipped_log)
        self.assertTrue(all(r['builder'] == version for r in rows))
        self.assertEqual(zipped_log.count(' builder=' + version + ' recipe='), len(rows) + 1)
        # No path or account name in anything that is zipped.
        for text in (zipped_log, (folder / 'results.json').read_text()):
            self.assertNotIn(self.tmp.name, text)
            self.assertNotIn(str(Path.home()), text)
        self.assertIn(self.tmp.name, (folder / 'run.log').read_text())
        # Exports must occur in document lifetime and in native then STEP order.
        groups = []
        for call in log:
            if call[0] == 'document':
                groups.append([])
            if call[0] in ('export', 'close'):
                groups[-1].append(call[:2])
        self.assertTrue(all(g == [('export', 'f3d'), ('export', 'step'), ('close', False)] for g in groups))

    def test_export_waits_for_fusion_events_first(self):
        # Exported right after the design is made, the default material asset can carry the account's user id (field run).
        namespace, rows, log, folder, _ = self.execute(json.loads(SAMPLE.read_text()))
        source = (ROOT / 'builders/gen/emit_fusion.py').read_text()
        self.assertLess(source.index('settle(adsk)\n            manager = design.exportManager'),
                        source.index("createFusionArchiveExportOptions(str(out / native))"))
        calls, started = [], time.time()
        api = types.SimpleNamespace(doEvents=lambda: calls.append(1), SETTLE_SECONDS=0.2)
        namespace['settle'](api)
        self.assertGreater(len(calls), 2)
        self.assertGreaterEqual(time.time() - started, 0.2)

    def test_new_folder_every_run_never_touches_existing(self):
        spec = {'recipes': json.loads(SAMPLE.read_text())['recipes'][:1]}
        for queue, script in ((False, 'FixtureBuilder'), (True, 'fixture_job')):
            tmp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
            self.addCleanup(tmp.cleanup)
            parent = Path(tmp.name)
            key = 'builders/dist/fusion/fixture_job.py' if queue else 'builders/dist/fusion/FixtureBuilder/FixtureBuilder.py'
            source = emitter.emit(spec)[key]
            seen = []
            for number in (1, 2, 3):
                api, app, _, _ = mock.make_api()
                ns = {'__name__': 'job' if queue else 'test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': str(parent)}
                exec(compile(source, key, 'exec'), ns)
                if not queue:
                    ns['main'](app, api)
                base = script + '-Fusion-' + ns['BUILDER_VERSION']
                folder = parent / (base if number == 1 else base + '-' + str(number))
                self.assertTrue(folder.is_dir(), folder)
                first = (folder / 'run.log').read_text().splitlines()[0]
                self.assertEqual(first, str(folder))
                rows = json.loads((folder / 'results.json').read_text())
                self.assertTrue(all(r['output_folder'] == folder.name for r in rows))
                text = (folder / 'results.json').read_text()
                self.assertNotIn('/', json.dumps([r['output_folder'] for r in rows]))
                self.assertNotIn(str(parent), text)
                self.assertEqual(sorted(p.name for p in parent.iterdir()),
                                 sorted(p.name for p in parent.iterdir() if p.is_dir()))
                seen.append(folder)
                (folder / 'keep.txt').write_text('mine %d' % number)
                before = {f: sorted(p.name for p in f.iterdir()) for f in seen}
            for number, folder in enumerate(seen, 1):
                self.assertEqual((folder / 'keep.txt').read_text(), 'mine %d' % number)
            self.assertEqual(len(seen), 3)

    def test_actual_spec_every_recipe(self):
        if not SPEC.exists():
            self.skipTest('SPEC lane fusion.json has not arrived; sample suite covers supported operations')
        spec = json.loads(SPEC.read_text())
        ns, rows, log, _, _ = self.execute(spec)
        self.assertEqual([r['id'] for r in rows], [r['id'] for r in emitter._recipes(spec)])
        self.assertTrue(all(r['status'] in ('ok', 'not_scripted') for r in rows), rows)
        self.assertTrue(all(r['error'] for r in rows if r['status'] == 'not_scripted'))
        # F45 adds the planar and cross-component curved To Object designs.
        expected = set("""F01a F01b F02a F02b F03a F03b F03c F03d F04a F04b F04c F04d F04e
            F05a F05b F06a F06b F07a F07b F07c F08a F08b F08c F08d F08e F08f F08g F08h F09a F10a F10b F10c F10d F10e F10f F10g F10h
            F11a F11b F12a F12b F12c F12d F12e F12f F12g F12h F12i F12j F12k F12l F13a F13b
            F15a F15b F15c F15d F15e F15f F16a F16b F16c F16d F16e F16f F16h
            F17a F17b F17c F17d F17e F17f F17g F18a F18b F18c F18d F18e
            F20a F20b F20c F20d F22a F22c F23a F24a F25a F25b F25c F25d F26a F27a F27b F27c
            F28a F28b F28c F29a F29b F29c F29d F32a F32b F33a F33b
            F35a F35b F35c F36a F36b F37a F37b F37c F38a F38b F39a F39b F40a F41a F42a F45a F45b F48a F49a
            M01a M01b M01c M01d M01e M01f M02a M02b M03a M03b M04a M04b M05a M05b M06a M06b
            M07a M07b M08a M08b M09a M09b M10a M11a M11b""".split())
        # F51 records supported All extents and empty participants; mock success
        # checks API scripting, while real Join refusals have a separate test.
        expected.update(('F51a', 'F51b', 'F51c', 'F51d'))
        # F50 r2 adds two scripted extrudes from named sketches (variants a and b).
        expected.update(('F50a', 'F50b'))
        # F44a/b (sheet-metal Face, material side) and F47a-c (one Assemble > Constraint set with 1-3 rows),
        # mapped from the calls verified on a real Fusion (2707.1.23).
        # P33 adds the sketch-tool and plane-tool face split.
        expected.update('F52b F54b F56a F56b F56c F60a F60b F60c F61a F63d F63e F64d F64e'.split())
        expected.add('P33a')
        expected.update(('F44a', 'F44b', 'F47a', 'F47b', 'F47c'))
        # F46a–c are scripted body attribute designs (appearance, material, name after Hole).
        expected.update(('F46a', 'F46b', 'F46c'))
        # F52 to F62 (Fusion sheet metal): the emitter maps the hems with a gap (F61b, F61c) and the contour flange (F62a, F62b)
        # with its existing hem and contour_flange actions; every other twin names a datum, position, unfold, bend, corner or
        # rule value it refuses (F61a: a hem gap of 0), and is reported as not scripted.
        expected.update(('F61b', 'F61c', 'F62a', 'F62b'))
        # F63–F70 add scripted thin, revolve, entity, All, move, remove and projection cases.
        # F66b/c and F68b/c now use native To Object and rotation moves.
        expected.update('F66b F66c F68b F68c'.split())
        expected.update('F63a F63b F63c F65a F65b F65c F66a F67a F67b F67c F68a F68d F69a F69b F70a F70b'.split())
        # Sheet-metal flanges with every height datum (FlangeHeightDatumTypes, incl. TangentToBend), inside/outside bend
        # position and the Face settings: F52a, F53a-c, F54a/c, F55a-c, F58a/b, F59a/b.
        expected.update('F52a F53a F53b F53c F54a F54c F55a F55b F55c F58a F58b F59a F59b'.split())
        # F64a-c now make open thin extrudes.
        expected.update('F64a F64b F64c'.split())
        self.assertEqual({r['id'] for r in rows if r['status'] == 'ok'}, expected)
        self.assertIn(('hole_depth', '6 mm', '180 deg'), log)
        self.assertIn(('hole_depth', '6 mm', '118 deg'), log)
        self.assertIn(('hole_to_face', 0, False), log)
        self.assertIn(('variable_fillet', 1, '3 mm', '1 mm', True), log)
        groups, current = [], None
        for call in log:
            if call[0] == 'document':
                current = []
                groups.append(current)
            elif call[0] == 'feature':
                current.append(call[1])
        expected_groups = []
        api_names = {'Extrude':'extrude','Revolve':'revolve','Hole':'hole','Fillet':'fillet',
                     'Chamfer':'chamfer','Pattern_rect':'rectangularPattern','Pattern_circ':'circularPattern',
                     'Thread':'thread','Shell':'shell','Joint':'joint','JointOrigin':'jointOrigin',
                     'MoveBody':'move', 'RemoveBody':'remove',
                     # Coils are built as a sweep along a helix wire.
                     'Coil':'sweep'}
        def native_sequence(features):
            result = []
            for feature in features:
                if feature['type'] == 'Component':
                    result.extend(native_sequence(feature['recipe']['features']))
                elif feature['type'] == 'Split':
                    result.append('splitBody' if feature['method'] in ('solid', 'trim') else 'splitFace')
                elif feature['type'] == 'AssemblyConstraintFeature':
                    # F47 builds each component's block with one native Extrude before the constraint set.
                    result.extend(['extrude'] * len(feature['params']['components']))
                elif feature['type'] in api_names:
                    result.append(api_names[feature['type']])
            return result
        for recipe, result in zip(emitter._recipes(spec), rows):
            if result['status'] == 'ok':
                expected_groups.append(native_sequence(ns['translate'](recipe['ops'])['features']))
        # F22c translates its second body with a native Move feature. Keep
        # that history in the comparison rather than treating it as an extrude.
        scripted_ids = [r['id'] for r in rows if r['status'] == 'ok']
        self.assertEqual(len(groups), len(expected_groups))
        for recipe_id, actual, expected_sequence in zip(scripted_ids, groups, expected_groups):
            with self.subTest(recipe=recipe_id):
                self.assertEqual(actual, expected_sequence)
        # Compare our detached resolution with the SPEC lane's authoritative core.
        core_path = ROOT / 'builders/gen/core.py'
        if core_path.exists():
            core = load('fixture_core_fusion_test', core_path)
            ours = {r['id']:r['ops'] for r in emitter._recipes(spec)}
            # core currently ignores variant base:null; schema.md explicitly allows
            # this override. Test that override independently above and compare
            # all other designs without changing another lane's implementation.
            overrides = {r['id']+v for r in spec['recipes'] for v, data in r['variants'].items()
                         if 'base' in data}
            for r in core.iter_recipes(spec):
                if r['id'] not in overrides:
                    self.assertEqual(ours[r['id']], r['ops'], r['id'])

    def test_distribution_matches_authoritative_spec(self):
        if not SPEC.exists():
            self.skipTest('SPEC lane fusion.json has not arrived')
        for path, source in emitter.emit(json.loads(SPEC.read_text())).items():
            self.assertEqual((ROOT / path).read_text(), source, path)


    def test_queue_globals(self):
        spec = json.loads(SAMPLE.read_text())
        spec['recipes'] = spec['recipes'][:1]
        _, rows, _, _, design = self.execute(spec, queue=True)
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertEqual(design.rootComponent.description, '')

    def test_recipe_filter_builds_only_named_ids(self):
        spec = json.loads(SAMPLE.read_text())
        source = emitter.emit(spec)['builders/dist/fusion/fixture_job.py']
        ids = {}
        exec(compile(source, 'job', 'exec'), ids)
        wanted = ids['RECIPES'][1]['id']
        _, rows, _, _, _ = self.execute(spec, queue=True, extra={'RECIPE_FILTER': [wanted]})
        self.assertEqual([row['id'] for row in rows], [wanted])
        with self.assertRaisesRegex(RuntimeError, 'RECIPE_FILTER matches no recipe'):
            self.execute(spec, queue=True, extra={'RECIPE_FILTER': ['nope']})

    def test_recipes_txt_beside_the_script_picks_recipes(self):
        spec = json.loads(SAMPLE.read_text())
        source = emitter.emit(spec)['builders/dist/fusion/FixtureBuilder/FixtureBuilder.py']
        ids = {}
        exec(compile(source, 'script', 'exec'), ids)
        first, second, third = (r['id'] for r in ids['RECIPES'][:3])
        other = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(other.cleanup)
        script_dir = Path(other.name) / 'FixtureBuilder'
        script_dir.mkdir()
        def fresh():
            # Every run needs its own output parent: execute() reads the first folder name.
            self.tmp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
            self.addCleanup(self.tmp.cleanup)
        (script_dir / 'recipes.txt').write_text(
            '\ufeff# my picks\n%s, %s\n%s  # not this one: %s\n' % (third.lower(), first, second, 'x'), encoding='utf-8')
        extra = {'__file__': str(script_dir / 'FixtureBuilder.py')}
        fresh()
        _, rows, _, folder, _ = self.execute(spec, extra=extra)
        self.assertEqual([r['id'] for r in rows], [r['id'] for r in ids['RECIPES'] if r['id'] in (first, second, third)])
        self.assertIn('recipes ' + ','.join(r['id'] for r in rows), (folder / 'FixtureBuilder.log').read_text())
        # A name the builder does not have stops the run before anything is built, and says which.
        (script_dir / 'recipes.txt').write_text('P01a Z99z\n', encoding='utf-8')
        fresh()
        with self.assertRaisesRegex(RuntimeError, 'recipes.txt names recipes this builder does not have: .*Z99z'):
            self.execute(spec, extra=extra)
        # An empty file, or none, builds everything; RECIPE_FILTER wins over the file.
        (script_dir / 'recipes.txt').write_text('# nothing yet\n', encoding='utf-8')
        fresh()
        _, rows, _, _, _ = self.execute(spec, extra=extra)
        self.assertEqual(len(rows), len(ids['RECIPES']))
        (script_dir / 'recipes.txt').write_text('%s\n' % first, encoding='utf-8')
        fresh()
        _, rows, _, _, _ = self.execute(spec, extra={**extra, 'RECIPE_FILTER': [second]})
        self.assertEqual([r['id'] for r in rows], [second])

    def test_scripts_and_add_ins_folder_layout(self):
        # What Fusion's Scripts and Add-Ins dialog needs (checked statically, nothing is installed):
        # a folder X holding X.py and X.manifest, type script, run(context) in the .py, a GUID id.
        with zipfile.ZipFile(ROOT / 'builders/dist/fusion/FixtureBuilder.zip') as archive:
            self.assertEqual(sorted(archive.namelist()),
                             ['FixtureBuilder/FixtureBuilder.manifest', 'FixtureBuilder/FixtureBuilder.py'])
            manifest = json.loads(archive.read('FixtureBuilder/FixtureBuilder.manifest'))
            source = archive.read('FixtureBuilder/FixtureBuilder.py').decode()
        self.assertEqual(manifest['autodeskProduct'], 'Fusion')
        self.assertEqual(manifest['type'], 'script')
        self.assertEqual(sorted(manifest['supportedOS'].split('|')), ['mac', 'windows'])
        self.assertRegex(manifest['id'], r'^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$')
        self.assertIs(manifest['runOnStartup'], False)
        self.assertIn('\ndef run(context):', source)
        self.assertTrue(source.startswith("SCRIPT_NAME = 'FixtureBuilder'\n"))

    def test_refused_root_rename_still_builds(self):
        spec = json.loads(SAMPLE.read_text())
        spec['recipes'] = spec['recipes'][:1]

        class Root(type(mock.make_root([]))):
            def __setattr__(self, key, value):
                if key == 'name' and 'name' in vars(self):
                    raise RuntimeError('root component name cannot be changed')
                super().__setattr__(key, value)

        def refuse(design):
            design.rootComponent = Root(**vars(design.rootComponent))
        _, rows, _, _, _ = self.execute(spec, queue=True, prepare=refuse)
        self.assertEqual(rows[0]['status'], 'ok')

    def test_failed_export_closes_and_removes_partial_files(self):
        spec = json.loads(SAMPLE.read_text())
        spec['recipes'] = spec['recipes'][:1]
        _, rows, log, folder, _ = self.execute(spec, fail='step')
        self.assertTrue(all(row['status'] == 'failed' for row in rows))
        self.assertEqual(rows[0]['error'], 'STEP export failed')
        self.assertFalse(list(folder.glob('*.f3d')))
        self.assertEqual(log[-1], ('close', False))

    def test_unsupported_never_opens_document(self):
        spec = {'recipes': [dict(id='F99a', ops=[{'type': 'sheetmetal'}])]}
        _, rows, log, _, _ = self.execute(spec)
        self.assertEqual(rows[0]['status'], 'not_scripted')
        self.assertFalse(log)

    def test_refused_ops_are_never_scripted_by_default(self):
        # A recipe without a scripted flag whose ops the emitter refuses must not count as scripted.
        spec = {'recipes': [dict(id='F99a', ops=[{'type': 'drawing'}]),
                            dict(id='F99b', ops=[{'type': 'sheetmetal'}])]}
        outputs = emitter.emit(spec)
        ns = {}
        exec(compile(outputs['builders/dist/fusion/fixture_job.py'], 'job', 'exec'), ns)
        self.assertTrue(all(not r['scripted'] and r['why_not'] for r in ns['RECIPES']), ns['RECIPES'])
        self.assertIn('cloud-saved design', ns['RECIPES'][0]['why_not'])
        self.assertIn('DataFile', ns['RECIPES'][0]['why_not'])
        _, run, log, _, _ = self.execute(spec)
        self.assertEqual([r['status'] for r in run], ['not_scripted', 'not_scripted'])
        self.assertFalse(log)

    def test_sheet_metal_f52_to_f62_actions_the_emitter_lacks_are_refused_cleanly(self):
        spec = json.loads(SPEC.read_text())
        by_id = {d['id']: d for d in emitter._recipes(spec)}
        wanted = {'F57a': 'collection add signature', 'F60d': 'corner_closure is not implemented'}
        _, rows, _, _, _ = self.execute(spec)
        status = {r['id']: r for r in rows}
        for rid, message in wanted.items():
            self.assertIn(rid, by_id)
            self.assertEqual(status[rid]['status'], 'not_scripted', rid)
            self.assertIn(message, status[rid]['error'], rid)

    def test_drawing_recipes_are_not_scripted_in_the_spec(self):
        spec = json.loads(SPEC.read_text())
        drawings = [r for r in spec['recipes'] if r['id'].startswith('D')]
        self.assertEqual(sorted(r['id'] for r in drawings), ['D01', 'D02', 'D03', 'D08', 'D09', 'D10', 'D19', 'D20'])
        for r in drawings:
            self.assertFalse(r['scripted'], r['id'])
        self.assertIn('no section-view call', next(r for r in drawings if r['id'] == 'D03')['why_not'])
        for r in drawings:
            if r['id'] != 'D03':
                self.assertIn('cloud-saved design', r['why_not'])
        self.assertNotIn('does not create drawing documents', json.dumps(spec))

    def test_drawing_recipes_never_call_the_drawing_api_and_cite_the_datafile_limit(self):
        # Probed live (Fusion 2706.1.17, mini 512): createDrawingInput needs the design's cloud DataFile and an unsaved
        # local design has none; Views only adds base views. The builder does not save to the cloud, so each D recipe
        # stays not_scripted with that reason and never opens a document or touches adsk.drawing.
        spec = json.loads(SPEC.read_text())
        spec['recipes'] = [r for r in spec['recipes'] if r['id'].startswith('D')]
        _, rows, log, _, _ = self.execute(spec)
        self.assertTrue(rows and all(r['status'] == 'not_scripted' for r in rows), rows)
        self.assertFalse([c for c in log if c[0] in ('drawing_call', 'document')], log)
        for r in spec['recipes']:
            self.assertIn('DataFile', r['why_not'], r['id'])
            self.assertIn('2706.1.17', r['why_not'], r['id'])
        api, _, _, _ = mock.make_api()
        with self.assertRaises(TypeError):
            api.drawing.DrawingManager.get().createDrawingInput(None, 0)
        self.assertIn('no section-view call', next(r for r in spec['recipes'] if r['id'] == 'D03')['why_not'])

    def test_selector_zero_and_multiple_are_errors(self):
        outputs = emitter.emit({'recipes': []})
        ns = {'__name__': 'test'}
        exec(outputs['builders/dist/fusion/fixture_job.py'], ns)
        spec = json.loads(SAMPLE.read_text())
        fillet = emitter._recipes(spec)[6]
        for duplicate in (False, True):
            api, _, design, _ = mock.make_api()
            recipe = ns['translate'](fillet['ops'])
            ns['build'](design, {'features':recipe['features'][:-1]}, api)
            if duplicate:
                edges = design.rootComponent.bRepBodies[0].edges
                edges.append(edges[3])
            else:
                recipe['features'][-1]['edges'][0]['edge']['through'] = [123, 456, 789]
            with self.assertRaisesRegex(RuntimeError, 'not unique'):
                ns['build'](design, {'features':recipe['features'][-1:]}, api)

    def test_scripts_compile(self):
        for path, source in emitter.emit(json.loads(SAMPLE.read_text())).items():
            if not path.endswith('.py'):
                self.assertEqual(json.loads(source)['author'], '')
                continue
            compile(source, path, 'exec')
            self.assertNotIn('saveAs(', source)
            self.assertNotIn('currentUser', source.replace('# Remove editable descriptions; do not access currentUser or the data service.', ''))

class FusionSafetyTests(unittest.TestCase):
    def namespace(self):
        ns = {'__name__': 'test'}
        source = emitter.emit({'recipes': []})['builders/dist/fusion/fixture_job.py']
        exec(compile(source, 'fixture_job.py', 'exec'), ns)
        return ns

    def test_unimplemented_semantics_are_rejected(self):
        ns = self.namespace()
        cases = [
            {'type':'extrude','distance':10,'thin':True,'thickness':2},
            {'type':'extrude','distance':10,'start':'from_object'},
            {'type':'revolve','axis':'Z','angle':90,'extent':'unsupported'},
            {'type':'fillet','edges':[],'r':2,'continuity':'G3'},
            {'type':'sketch','plane':'YZ','entities':[{'type':'text','value':'A'}]},
            {'type':'chamfer','edge':{'edge':{'through':[0,0,0],'dir':'X'}},
             'd1':1,'ref_face':{'face':{'contains':[0,0,0],'normal':'+Z'}}},
            {'type':'fillet_variable','edge':{'edge':{'through':[0,0,0],'dir':'Z'}},
             'intermediate_points':[{'at':[0,0,5],'r':2}]},
        ]
        for op in cases:
            with self.subTest(op=op), self.assertRaises(ns['NotScripted']):
                ns['translate']([op])

    def test_resolver_edits_delete_replace_and_variant_base(self):
        spec = {'recipes': [dict(id='F01', base=None, variants={
            'a': {'ops': [{'type':'sketch','name':'s'}, {'type':'extrude','distance':10}]},
            'b': {'from':'a', 'edit':[{'name':'s','set':{'dims':True}},
                                      {'index':1,'replace':{'type':'revolve'}}],
                  'ops':[{'type':'fillet'}]},
            'c': {'from':'b', 'edit':[{'index':1,'delete':True}]}}),
            dict(id='F02', base='F01a', variants={
                'a':{'ops':[]}, 'b':{'base':None,'ops':[{'type':'hole'}]}})]}
        rows = {r['id']:r for r in emitter._recipes(spec)}
        self.assertEqual([o['type'] for o in rows['F01c']['ops']], ['sketch','fillet'])
        self.assertTrue(rows['F01b']['ops'][0]['dims'])
        self.assertNotIn('dims', rows['F01a']['ops'][0])
        self.assertEqual(rows['F02a']['ops'], rows['F01a']['ops'])
        self.assertEqual(rows['F02b']['ops'], [{'type':'hole'}])

    def test_cyclic_and_unsafe_identifiers_rejected(self):
        with self.assertRaisesRegex(ValueError, 'Cyclic'):
            emitter.emit({'recipes':[dict(id='F01',variants={'a':{'from':'b'},'b':{'from':'a'}})]})
        with self.assertRaisesRegex(ValueError, 'Unsafe'):
            emitter.emit({'recipes':[dict(id='../bad',ops=[])]})

    def test_standalone_run_imports_fusion(self):
        api, app, _, _ = mock.make_api()
        package = types.ModuleType('adsk')
        package.core, package.fusion = api.core, api.fusion
        ns = {'__name__':'test', 'FIXTURE_OUTPUT':os.environ['TMPDIR']}
        source = emitter.emit({'recipes':[]})['builders/dist/fusion/FixtureBuilder/FixtureBuilder.py']
        exec(source, ns)
        calls = []
        ns['main'] = lambda a, d: calls.append((a, d))
        previous = {key:sys.modules.get(key) for key in ('adsk','adsk.core','adsk.fusion')}
        try:
            sys.modules.update({'adsk':package, 'adsk.core':api.core, 'adsk.fusion':api.fusion})
            ns['run'](None)
        finally:
            for key, value in previous.items():
                if value is None:
                    sys.modules.pop(key, None)
                else:
                    sys.modules[key] = value
        self.assertEqual(calls, [(app, package)])



class FusionPrivacyTests(unittest.TestCase):
    """The shared privacy block (builders/gen/privacy_runtime.py) inside the generated Fusion scripts, run on the mock."""
    WIN = {'home': 'C:\\Users\\alice', 'user': 'alice', 'windows': True}
    POSIX = {'home': '/Users/alice', 'user': 'alice', 'windows': False}
    PATH_XML = ('<Design Doc="C:\\Users\\alice\\OneDrive - Acme\\cad\\a.f3d"><Ref file="/Users/alice/Documents/x.step"/>'
                '<Author>alice</Author></Design>')

    def setUp(self):
        if not os.environ.get('TMPDIR'):
            raise RuntimeError('Set the Fusion lane TMPDIR before running tests')
        self.tmp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.tmp.cleanup)
        self.out = Path(self.tmp.name)
        source = emitter.emit(json.loads(SAMPLE.read_text()), common=False)['builders/dist/fusion/FixtureBuilder/FixtureBuilder.py']
        self.ns = {'__name__': 'test'}
        exec(compile(source, 'FixtureBuilder.py', 'exec'), self.ns)

    def fake_f3d(self, path, member=PATH_XML.encode('utf-8'), binary=b''):
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('Manifest.xml', member)
            z.writestr('FusionAssetName[Active]/Breps.BlobParts/B.smb', bytes(range(256)) * 8 + binary)
            z.writestr('Previews/small.png', b'\x89PNG\r\n\x1a\n' + bytes(64))

    def test_the_block_is_the_shared_file_verbatim(self):
        text = (ROOT / 'builders/gen/privacy_runtime.py').read_text(encoding='utf-8').rstrip('\n')
        source = emitter.emit(json.loads(SAMPLE.read_text()), common=False)['builders/dist/fusion/fixture_job.py']
        self.assertIn(text, source)

    def test_an_f3d_with_a_local_path_in_a_text_member_is_scrubbed_and_binary_members_are_kept(self):
        p = self.out / 'P01a.f3d'
        self.fake_f3d(p)
        with zipfile.ZipFile(p) as z:
            before = {n: z.read(n) for n in z.namelist()}
        self.ns['privacy_clean_file'](p, self.WIN)
        with zipfile.ZipFile(p) as z:
            after = {n: z.read(n) for n in z.namelist()}
        self.assertEqual(list(after), list(before))
        text = after['Manifest.xml'].decode()
        self.assertNotIn('alice', text)
        self.assertNotIn('OneDrive', text)
        self.assertIn('%USERPROFILE%', text)
        for name in ('FusionAssetName[Active]/Breps.BlobParts/B.smb', 'Previews/small.png'):
            self.assertEqual(after[name], before[name], name)
        self.assertEqual(self.ns['privacy_scan_file'](p, self.WIN)[0], set())

    def messagelog_f3d(self, path, line, name='Toolpath/Iron.MessageLog/3.messagelog'):
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('Manifest.xml', b'<Design/>')
            z.writestr(name, line)
            z.writestr('Toolpath/Iron.Data/toolpath.bin', bytes(range(256)) * 4)

    def test_a_cam_messagelog_with_the_home_path_is_scrubbed_and_the_toolpath_data_is_kept(self):
        p = self.out / 'M02a.f3d'
        self.messagelog_f3d(p, b'12:00:01 Using CAM kernel from: /Users/alice/Library/Application Support/Autodesk/x\nready\n')
        self.assertTrue(self.ns['privacy_scan_file'](p, self.POSIX)[0])        # the check is unchanged: it sees the path
        results = [dict(id='M02a', status='ok', files=['M02a.f3d'], error='')]
        self.assertEqual(self.ns['privacy_finish'](self.out, results, self.POSIX), 0)
        self.assertEqual(results[0]['status'], 'ok')
        with zipfile.ZipFile(p) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(z.namelist(), ['Manifest.xml', 'Toolpath/Iron.MessageLog/3.messagelog', 'Toolpath/Iron.Data/toolpath.bin'])
            log = z.read('Toolpath/Iron.MessageLog/3.messagelog').decode()
            self.assertEqual(z.read('Toolpath/Iron.Data/toolpath.bin'), bytes(range(256)) * 4)
        self.assertNotIn('alice', log)
        self.assertIn('Using CAM kernel from: ', log)
        self.assertEqual(self.ns['privacy_scan_file'](p, self.POSIX)[0], set())

    def test_a_messagelog_this_block_cannot_read_as_text_is_emptied(self):
        p = self.out / 'M02a.f3d'
        self.messagelog_f3d(p, b'\0\0/Users/alice/Library/x\0')
        self.ns['privacy_clean_file'](p, self.POSIX)
        with zipfile.ZipFile(p) as z:
            self.assertEqual(z.read('Toolpath/Iron.MessageLog/3.messagelog'), b'')
            self.assertEqual(len(z.read('Toolpath/Iron.Data/toolpath.bin')), 1024)
        self.assertEqual(self.ns['privacy_scan_file'](p, self.POSIX)[0], set())

    def test_a_home_path_in_another_member_of_the_f3d_is_still_refused(self):
        p = self.out / 'M02a.f3d'
        with zipfile.ZipFile(p, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('Toolpath/Iron.MessageLog/3.messagelog', b'Using CAM kernel from: /Users/alice/x\n')
            z.writestr('Toolpath/Iron.Data/toolpath.bin', b'\0\0/Users/alice/Library/x/\0')
        results = [dict(id='M02a', status='ok', files=['M02a.f3d'], error='')]
        self.assertEqual(self.ns['privacy_finish'](self.out, results, self.POSIX), 1)
        self.assertEqual((results[0]['status'], results[0]['files']), ('failed', []))
        self.assertFalse((self.out / 'M02a.f3d').exists())

    def test_clear_description_skips_with_a_note_only_when_fusion_is_offline(self):
        class Part:
            def __init__(self, message):
                self.message, self.value = message, 'x'

            def __setattr__(self, name, value):
                if name == 'description' and self.message:
                    raise RuntimeError(self.message)
                object.__setattr__(self, name, value)
        online = Part('')
        self.assertEqual(self.ns['clear_description'](online), '')
        self.assertEqual(online.description, '')
        self.assertIn('offline', self.ns['clear_description'](Part('RuntimeError: Description cannot be changed while offline')))
        with self.assertRaises(RuntimeError):
            self.ns['clear_description'](Part('something else broke'))
        with self.assertRaises(RuntimeError):
            self.ns['clear_description'](Part('The offline cache is full'))

    def check_messagelog(self, ident, content, name='Toolpath/Iron.MessageLog/3.messagelog', ok_bytes=None):
        p = self.out / 'M02a.f3d'
        self.messagelog_f3d(p, content, name=name)
        results = [dict(id='M02a', status='ok', files=['M02a.f3d'], error='')]
        self.assertEqual(self.ns['privacy_finish'](self.out, results, ident), 0)
        self.assertEqual(results[0]['status'], 'ok')
        with zipfile.ZipFile(p) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(z.read('Toolpath/Iron.Data/toolpath.bin'), bytes(range(256)) * 4)
            log = z.read(name)
        self.assertNotIn(b'alice', log)
        self.assertNotIn('a\0l\0i\0c\0e'.encode('latin-1'), log)
        self.assertEqual(self.ns['privacy_scan_file'](p, ident)[0], set())
        return log

    def test_a_utf16_messagelog_with_a_bom_is_scrubbed(self):
        log = self.check_messagelog(self.POSIX, '\ufeffCAM kernel from: /Users/alice/x\n'.encode('utf-16'))
        self.assertIn('CAM kernel from', log.decode('utf-16'))

    def test_a_messagelog_with_a_windows_path_without_a_drive_letter_is_scrubbed(self):
        self.check_messagelog(self.WIN, b'CAM kernel from: \\Users\\alice\\x\n')

    def test_a_messagelog_with_a_linux_home_path_is_scrubbed(self):
        ident = {'home': '/home/alice', 'user': 'alice', 'windows': False}
        self.check_messagelog(ident, b'CAM kernel from: /home/alice/x\n')

    def test_a_messagelog_member_name_in_another_case_is_scrubbed(self):
        self.check_messagelog(self.POSIX, b'CAM kernel from: /Users/alice/x\n', name='Toolpath/Iron.MessageLog/3.MessageLog')

    def test_a_zero_length_messagelog_stays_valid(self):
        self.assertEqual(self.check_messagelog(self.POSIX, b''), b'')

    def test_a_path_in_a_binary_f3d_member_fails_the_row_and_removes_its_files(self):
        self.fake_f3d(self.out / 'P01a.f3d')
        self.fake_f3d(self.out / 'P02a.f3d', binary=b'\0\0/Users/alice/Library/x/\0')
        (self.out / 'P01a.step').write_text("FILE_NAME('','',(''),(''),'','','');\n")
        (self.out / 'P02a.step').write_text("FILE_NAME('','',(''),(''),'','','');\n")
        (self.out / 'FixtureBuilder.log').write_text('2026 builder=x recipe=P01a step=ok C:\\Users\\alice\\x\n')
        results = [dict(id='P01a', status='ok', files=['P01a.f3d', 'P01a.step'], error=''),
                   dict(id='P02a', status='ok', files=['P02a.f3d', 'P02a.step'], error='')]
        self.assertEqual(self.ns['privacy_finish'](self.out, results, self.POSIX), 1)
        self.assertEqual((results[1]['status'], results[1]['files']), ('failed', []))
        self.assertEqual(results[1]['error'], 'a file still contains your user folder path; it was not kept')
        self.assertEqual(results[0]['status'], 'ok')
        self.assertFalse((self.out / 'P02a.f3d').exists() or (self.out / 'P02a.step').exists())
        self.assertNotIn('alice', (self.out / 'FixtureBuilder.log').read_text())

    def test_an_f3d_member_this_python_cannot_read_is_noted_not_failed(self):
        p = self.out / 'P01a.f3d'
        with zipfile.ZipFile(p, 'w') as z:
            z.writestr('a.dat', b'x' * 20)
        data = bytearray(p.read_bytes())
        for sig, off in ((b'PK\x03\x04', 8), (b'PK\x01\x02', 10)):       # a compression method no Python reads
            at = data.find(sig)
            data[at + off:at + off + 2] = (99).to_bytes(2, 'little')
        p.write_bytes(bytes(data))
        results = [dict(id='P01a', status='ok', files=['P01a.f3d'], error='')]
        self.assertEqual(self.ns['privacy_finish'](self.out, results, self.POSIX), 0)
        self.assertEqual(results[0]['status'], 'ok')
        self.assertEqual(p.read_bytes(), bytes(data))
        self.assertIn('privacy scan: 1 archive member(s)', results[0]['observations'][0])

    def test_main_refuses_an_output_folder_with_the_user_name_and_creates_nothing(self):
        api, app, _, _ = mock.make_api()
        target = self.out / 'alice-files'
        ns = dict(self.ns, adsk=api, app=app, FIXTURE_OUTPUT=str(target))
        ns['privacy_identity'] = lambda: dict(self.POSIX, home='/nowhere')
        self.ns['main'].__globals__.update(ns)
        with self.assertRaisesRegex(RuntimeError, 'FixtureBuilder'):
            self.ns['main'](app, api)
        self.assertFalse(target.exists())

    def test_main_takes_exactly_the_opted_in_output_folder_and_nothing_else(self):
        # Our own test machine names one folder with a user name in it by repeating it in FIXTURE_OUTPUT_EXACT_OK.
        api, app, _, _ = mock.make_api()
        target = self.out / 'alice-files'
        for exact, refused in ((str(target) + 'x', True), (str(target), False)):
            ns = dict(self.ns, adsk=api, app=app, FIXTURE_OUTPUT=str(target), FIXTURE_OUTPUT_EXACT_OK=exact)
            ns['privacy_identity'] = lambda: dict(self.POSIX, home='/nowhere')
            self.ns['main'].__globals__.update(ns)
            if refused:
                with self.assertRaisesRegex(RuntimeError, 'FixtureBuilder'):
                    self.ns['main'](app, api)
                self.assertFalse(target.exists())
            else:
                try:
                    self.ns['main'](app, api)
                except RuntimeError as exc:
                    self.assertNotIn('user name', str(exc))
                self.assertTrue(target.exists())
        self.ns['main'].__globals__.pop('FIXTURE_OUTPUT_EXACT_OK', None)

    def test_main_ships_a_scrubbed_f3d_and_no_user_path_anywhere_in_the_zip(self):
        api, app, design, log = mock.make_api()
        plain = design.exportManager.execute

        def execute(options):
            if options[0] == 'f3d':
                self.fake_f3d(Path(options[1]))
                return True
            return plain(options)
        design.exportManager.execute = execute
        out = self.out / 'out'
        spec = {'recipes': json.loads(SAMPLE.read_text())['recipes'][:1]}
        source = emitter.emit(spec, common=False)['builders/dist/fusion/FixtureBuilder/FixtureBuilder.py']
        ns = {'__name__': 'test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': str(out)}
        exec(compile(source, 'FixtureBuilder.py', 'exec'), ns)
        ns['privacy_identity'] = lambda: dict(self.POSIX, home='/Users/alice')
        ns['main'](app, api)
        zips = list(out.rglob('*.zip'))
        self.assertEqual(len(zips), 1)
        with zipfile.ZipFile(zips[0]) as z:
            self.assertTrue(any(n.endswith('.f3d') for n in z.namelist()))
            for name in z.namelist():
                data = z.read(name)
                if name.endswith('.f3d'):
                    with zipfile.ZipFile(io.BytesIO(data)) as inner:
                        data = inner.read('Manifest.xml')
                self.assertNotIn(b'alice', data, name)
                self.assertNotIn(b'OneDrive', data, name)
        rows = json.loads(next(out.rglob('results.json')).read_text())
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)

    def test_author_and_account_fields_in_the_f3d_metadata_are_neutral(self):
        p = self.out / 'P01a.f3d'
        self.fake_f3d(p, member=b'<Props><Author>Jane Doe</Author><Creator name="x" Owner="jdoe"/></Props>')
        self.ns['privacy_clean_file'](p, self.POSIX)
        with zipfile.ZipFile(p) as z:
            text = z.read('Manifest.xml').decode()
        self.assertIn('<Author>Fixture Builder</Author>', text)
        self.assertNotIn('Jane', text)
        self.assertNotIn('jdoe', text)

    def test_an_uncaught_error_is_raised_scrubbed(self):
        api, app, _, _ = mock.make_api()
        self.ns['privacy_guard'].__globals__['privacy_identity'] = lambda: dict(self.POSIX)
        self.ns['run_main'] = lambda a, b: (_ for _ in ()).throw(ValueError('failed at /Users/alice/OneDrive - Acme/x'))
        with self.assertRaises(ValueError) as ctx:
            self.ns['main'](app, api)
        for word in ('alice', 'Acme', 'OneDrive'):
            self.assertNotIn(word, str(ctx.exception))

    def test_step_header_keeps_only_the_bare_file_name_and_neutral_author_and_organisation(self):
        p = self.out / 'P01a.step'
        p.write_text("HEADER;\nFILE_NAME('/Users/alice/OneDrive/out/P01a.step','2026',('Alice'),('Acme'),'pp','Fusion','');\nENDSEC;\n")
        self.ns['clean_step'](p)
        text = p.read_text()
        self.assertIn("FILE_NAME('P01a.step','',('Fixture Builder'),('Fixture Builder'),'','','');", text)
        for word in ('alice', 'Alice', 'Acme', 'OneDrive'):
            self.assertNotIn(word, text)

    def test_a_scan_cap_fails_the_row(self):
        (self.out / 'P01a.f3d').write_bytes(os.urandom((64 << 20) + 1))
        results = [dict(id='P01a', status='ok', files=['P01a.f3d'], error='')]
        self.ns['privacy_finish'](self.out, results, self.POSIX)
        self.assertEqual(results[0]['status'], 'failed')
        self.assertFalse((self.out / 'P01a.f3d').exists())


    def test_step_header_with_a_semicolon_in_a_string_is_cleaned_whole(self):
        p = self.out / 'P01a.step'
        p.write_text("HEADER;\nFILE_NAME('/Users/alice/a'');b.step','2026',('Alice '');)'),('Acme (x);'),'pp','Fusion','');\nENDSEC;\nDATA;\n")
        self.ns['clean_step'](p)
        self.assertEqual(p.read_text(), "HEADER;\nFILE_NAME('P01a.step','',('Fixture Builder'),('Fixture Builder'),'','','');\nENDSEC;\nDATA;\n")

    def test_a_run_folder_that_cannot_be_listed_fails_closed(self):
        (self.out / 'a.step').write_text('x')

        def boom(path, pattern):
            raise PermissionError(13, 'denied')
        with umock.patch.object(Path, 'rglob', boom), self.assertRaisesRegex(RuntimeError, 'could not be listed'):
            self.ns['privacy_finish'](self.out, [], self.POSIX)


if __name__ == '__main__':
    unittest.main()


class EmbossFoldContractProbeTests(unittest.TestCase):
    def test_reports_missing_types_and_available_member_documentation(self):
        probe = load('probe_fusion_emboss_fold', ROOT / 'builders/tools/probe_fusion_emboss_fold.py')

        class Features:
            def createInput(self):
                """Installed binding signature placeholder for the inspection test."""

        output = []
        probe.report_contracts(types.SimpleNamespace(EmbossFeatures=Features), output.append)
        self.assertTrue(any('EmbossFeatures.createInput: Installed binding signature' in s for s in output))
        for name in ('EmbossFeatureInput', 'FoldFeatures', 'FoldFeatureInput'):
            self.assertTrue(any(s.startswith(name + ': unavailable:') for s in output))
