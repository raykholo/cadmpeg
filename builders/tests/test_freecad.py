"""FreeCAD Fixture Builder: emitter, capability table, contract and privacy helpers (no FreeCAD needed)."""
import io
import json
import os
import pathlib
import sys
import tempfile
import unittest
import zipfile
from unittest import mock

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
import core  # noqa: E402
import emit_freecad  # noqa: E402

FAMILY_COUNTS = {'P': 38, 'S': 47, 'A': 23, 'X': 39, 'E': 16, 'D': 20}


def load_runtime(source=None):
    """Exec the generated script without running main(); FreeCAD itself is never imported."""
    source = source or emit_freecad.emit(core.load_specs())['builders/dist/freecad/build_freecad.py']
    scope = {'FIXTURE_NO_MAIN': True, '__name__': 'fc_runtime'}
    exec(compile(source, 'build_freecad.py', 'exec'), scope)
    return scope


class EmitterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.specs = core.load_specs()
        cls.out = emit_freecad.emit(cls.specs)
        cls.cap = emit_freecad.capability(cls.specs)

    def test_every_booklet_design_of_the_six_families_is_listed(self):
        counts = {}
        for rid in self.cap:
            counts[rid[0]] = counts.get(rid[0], 0) + 1
        self.assertEqual(counts, FAMILY_COUNTS)

    def test_every_unscripted_design_has_a_reason(self):
        for rid, row in self.cap.items():
            self.assertEqual(bool(row['why_not']), not row['scripted'], rid)

    def test_sheet_metal_is_not_scripted_with_the_addon_reason(self):
        for rid, row in self.cap.items():
            if rid[0] == 'S':
                self.assertFalse(row['scripted'])
                self.assertIn('SheetMetal', row['why_not'])

    def test_parts_are_scripted(self):
        for rid, row in self.cap.items():
            if rid[0] in 'PX' and rid != 'P15b':
                self.assertTrue(row['scripted'], rid)

    def test_generated_script_compiles_and_has_no_placeholders(self):
        text = self.out['builders/dist/freecad/build_freecad.py']
        compile(text, 'build_freecad.py', 'exec')
        self.assertNotIn('@@', text)
        self.assertIn("BUILDER_VERSION = '%s'" % emit_freecad.BUILDER_VERSION, text)

    def test_future_version_is_refused(self):
        saved = emit_freecad.BUILDER_VERSION
        emit_freecad.BUILDER_VERSION = '2999.01.01.1'
        try:
            with self.assertRaisesRegex(ValueError, 'dated in the future'):
                emit_freecad.emit(self.specs)
        finally:
            emit_freecad.BUILDER_VERSION = saved

    def test_dist_matches_the_generator(self):
        for relative, text in self.out.items():
            self.assertEqual((ROOT / relative.removeprefix('builders/')).read_text(encoding='utf-8'), text, relative)


class RuntimeHelperTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    def test_frames_follow_freecad_planes(self):
        f = self.rt['frame_for']({'plane': 'XZ'})
        self.assertEqual(f.n, (0.0, -1.0, 0.0))
        self.assertEqual(f.local((3, 0, 7)), (3.0, 7.0))
        g = self.rt['frame_for']({'plane': {'base': 'XY', 'offset': 30}})
        self.assertEqual(g.o, (0.0, 0.0, 30.0))
        face = self.rt['frame_for']({'on_face': {'face': {'contains': [0, 15, 5], 'normal': '+Y'}}, 'plane': 'XY'})
        self.assertEqual(face.n, (0.0, 1.0, 0.0))
        self.assertEqual(face.local((2, 15, 5)), (0.0, 2.0))

    def test_frame_axis_names(self):
        f = self.rt['Frame']('-Y')
        self.assertEqual(f.axis_name('X'), 'H_Axis')
        self.assertEqual(f.axis_name('Z'), 'V_Axis')
        with self.assertRaises(ValueError):
            f.axis_name('Y')

    def test_expectation_check(self):
        ok = self.rt['expected_ok']
        self.assertEqual(ok({'volume': 6000, 'bbox': [[0, 0, 0], [20, 30, 10]]}, 6000.1, ([0, 0, 0], [20, 30, 10])), [])
        self.assertTrue(ok({'volume': 6000}, 5000, ([0, 0, 0], [1, 1, 1])))
        self.assertTrue(ok({'bbox': [[0, 0, 0], [20, 30, 10]]}, 1, ([0, 0, 0], [20, 30, 12])))
        self.assertEqual(ok({'volume': None, 'bbox': [[0, None, 0], [1, None, 1]]}, 5, ([0, 9, 0], [1, 9, 1])), [])

    def test_scrub_removes_identity(self):
        text = self.rt['scrub_text']('/home/alice/x.FCStd by alice on box1', '/home/alice', 'alice', 'box1')
        self.assertNotIn('alice', text)
        self.assertNotIn('box1', text)
        # a short word inside another word is left alone
        self.assertEqual(self.rt['scrub_text']('array', '', 'ray', ''), 'array')

    def test_step_header_is_neutralised(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            p = pathlib.Path(d) / 'a.step'
            p.write_text("HEADER;\nFILE_DESCRIPTION(('x'),'2;1');\nFILE_NAME('/home/me/a.step','2026',('Me'),('Org'),'pp','FreeCAD','');\nENDSEC;\n")
            self.rt['clean_step'](p)
            text = p.read_text()
            self.assertIn("FILE_NAME('Fixture Builder'", text)
            self.assertNotIn('Me', text.replace('Fixture Builder', ''))
            p.write_text('HEADER;\nENDSEC;\n')
            with self.assertRaisesRegex(RuntimeError, 'FILE_NAME'):
                self.rt['clean_step'](p)

    def test_fcstd_scrub_fails_if_identity_survives(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            p = pathlib.Path(d) / 'a.FCStd'
            with zipfile.ZipFile(p, 'w') as z:
                z.writestr('Document.xml', '<Document><P name="FileName" value="%s/a.FCStd"/></Document>' % pathlib.Path.home())
            self.rt['clean_fcstd'](p)
            with zipfile.ZipFile(p) as z:
                self.assertNotIn(str(pathlib.Path.home()), z.read('Document.xml').decode())

    def test_output_folder_is_never_reused(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            parent = pathlib.Path(d)
            a = self.rt['new_output_folder'](parent, 'x')
            (a / 'keep.txt').write_text('1')
            b = self.rt['new_output_folder'](parent, 'x')
            self.assertEqual((a.name, b.name), ('x', 'x-2'))
            self.assertEqual((a / 'keep.txt').read_text(), '1')


class FakeFreeCAD:
    @staticmethod
    def Version():
        return ['1', '1', '4', '20260928 (Git shallow)']


class ContractTests(unittest.TestCase):
    def test_main_writes_the_output_contract(self):
        rt = load_runtime()
        fake = FakeFreeCAD()
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            def build_design(app, recipe, out, fc, part, sketcher, importer):
                if recipe['id'] == 'P02a':
                    raise RuntimeError('boom at %s' % (pathlib.Path.home() / 'x'))
                (out / (recipe['id'] + '.FCStd')).write_text('n')
                (out / (recipe['id'] + '.step')).write_text('s')
                return recipe['id'] + '.FCStd', recipe['id'] + '.step', []
            rt['build_design'] = build_design
            rt['main'].__globals__['build_design'] = build_design
            env = {'FIXTURE_OUTPUT': d, 'FIXTURE_FILTER': 'P01a,P02a,S01a'}
            mods = {'FreeCAD': fake, 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}
            with mock.patch.dict(os.environ, env), mock.patch.dict(sys.modules, mods):
                results = rt['main']()
            folder = next(pathlib.Path(d).iterdir())
            self.assertEqual(folder.name, 'build_freecad-FreeCAD-' + emit_freecad.BUILDER_VERSION)
            rows = json.loads((folder / 'results.json').read_text())
            self.assertEqual([(r['id'], r['status']) for r in rows], [('P01a', 'ok'), ('P02a', 'failed'), ('S01a', 'not_scripted')])
            for r in rows:
                self.assertEqual((r['app'], r['version'], r['build'], r['output_folder']), ('FreeCAD', '1.1.4', '20260928', folder.name))
            self.assertEqual(rows[0]['files'], ['P01a.FCStd', 'P01a.step'])
            self.assertNotIn(str(pathlib.Path.home()), rows[1]['error'])
            self.assertIn('SheetMetal', rows[2]['error'])
            log = (folder / 'run.log').read_text().splitlines()
            self.assertEqual(log[0], str(folder))
            self.assertEqual([l for l in log if l.startswith('START')], ['START P01a', 'START P02a', 'START S01a'])
            self.assertFalse((folder / 'P02a.FCStd').exists())
            with zipfile.ZipFile(folder / 'FreeCAD-1.1.4-20260928.zip') as z:
                self.assertEqual(sorted(n.split('/')[-1] for n in z.namelist()), ['P01a.FCStd', 'P01a.step', 'results.json'])


if __name__ == '__main__':
    unittest.main()
