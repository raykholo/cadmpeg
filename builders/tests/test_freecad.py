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

FAMILY_COUNTS = {'P': 38, 'S': 47, 'A': 23, 'X': 39, 'E': 16, 'D': 20, 'N': 62}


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

    def test_sheet_metal_is_scripted_except_what_the_addon_cannot_do(self):
        s_rows = {rid: row for rid, row in self.cap.items() if rid[0] == 'S'}
        self.assertEqual(sorted(rid for rid, row in s_rows.items() if not row['scripted']),
                         ['S02i', 'S10a'])
        for rid, row in s_rows.items():
            if not row['scripted']:
                self.assertIn('SheetMetal add-on', row['why_not'], rid)

    def test_the_split_surface_suppress_spiral_and_face_colour_recipes_are_scripted(self):
        for rid in ('E03a', 'E03b', 'E03c', 'E03d', 'E03e', 'P15b', 'X10f', 'A01e', 'S03c', 'S04c', 'S12a'):
            self.assertTrue(self.cap[rid]['scripted'], rid)

    def test_model_states_and_view_representations_say_what_freecad_lacks(self):
        for rid in ('A08a', 'A08b', 'A09a', 'A09b'):
            self.assertFalse(self.cap[rid]['scripted'], rid)
            self.assertIn('FreeCAD 1.1.4 has no', self.cap[rid]['why_not'], rid)

    def test_sheet_metal_rows_carry_the_flat_size_and_the_pinned_addon(self):
        text = self.out['builders/dist/freecad/build_freecad.py']
        self.assertIn(emit_freecad.SHEETMETAL_COMMIT, text)
        self.assertIn(emit_freecad.SHEETMETAL_VERSION, text)
        rt = load_runtime(emit_freecad.emit(self.specs)['builders/dist/freecad/build_freecad.py'])
        self.assertEqual(rt['BY_ID']['S05a']['expect']['flat'], [116.95, 76.95])

    def test_every_drawing_recipe_is_a_drawing_row_with_its_model(self):
        rows = {}
        text = self.out['builders/dist/freecad/build_freecad.py']
        rt = load_runtime(text)
        for row in rt['RECIPES']:
            if row['id'][0] == 'D':
                rows[row['id']] = row
        self.assertEqual(len(rows), 20)
        for rid, row in rows.items():
            if rid in ('D04a', 'D06a'):
                self.assertEqual(row['kind'], 'part', rid)
                continue
            self.assertEqual(row['kind'], 'drawing', rid)
            self.assertTrue(row['models'], rid)
        self.assertEqual(sorted(rows['D09b']['models']), ['D09-part'])
        self.assertEqual(sorted(rows['D08a']['models']), ['F10a'])

    def test_the_n_family_is_scripted_except_the_lock_recipe(self):
        n_rows = {rid: row for rid, row in self.cap.items() if rid[0] == 'N'}
        self.assertEqual(sorted(rid for rid, row in n_rows.items() if not row['scripted']), ['N36c'])
        self.assertIn('no Lock constraint type', n_rows['N36c']['why_not'])

    def test_every_scripted_n_design_has_an_expected_volume_and_bbox(self):
        rt = load_runtime(emit_freecad.emit(self.specs)['builders/dist/freecad/build_freecad.py'])
        for rid, row in rt['BY_ID'].items():
            if rid[0] == 'N' and row['scripted']:
                self.assertGreater(row['expect']['volume'], 0, rid)
                self.assertEqual(len(row['expect']['bbox']), 2, rid)
                self.assertTrue(all(lo < hi for lo, hi in zip(*row['expect']['bbox'])), rid)

    def test_n_spec_file_is_what_the_generator_writes(self):
        import freecad_n_spec
        self.assertEqual(emit_freecad.N_SPEC.read_text(encoding='utf-8'), freecad_n_spec.render())

    def test_n_expected_values_follow_the_recipe_text(self):
        rt = load_runtime(emit_freecad.emit(self.specs)['builders/dist/freecad/build_freecad.py'])
        ex = lambda rid: rt['BY_ID'][rid]['expect']
        self.assertAlmostEqual(ex('N01a')['volume'], 3141.59265, delta=0.01)          # pi * 20 * 10 * 5
        self.assertAlmostEqual(ex('N03a')['volume'], 666.66667, delta=0.01)           # 2/3 * 20 * 10 * 5
        self.assertAlmostEqual(ex('N06a')['volume'], 426.66667, delta=0.01)           # 2/3 * 16 * 8 * 5
        self.assertAlmostEqual(ex('N08a')['volume'], 1570.79633, delta=0.01)
        self.assertEqual(ex('N10a')['volume'], 16000.0)
        self.assertEqual(ex('N12a')['bbox'], [[77, 22, 5.0], [97, 32, 10.0]])
        self.assertEqual(ex('N14a')['volume'], 2000.0)
        self.assertEqual(ex('N18a')['volume'], 1100.0)
        self.assertAlmostEqual(ex('N37a')['volume'], 32 / 15 ** 0.5 * 2, delta=0.001)  # triangle 8/sqrt(15) by 8, pad 2
        self.assertAlmostEqual(ex('N38a')['volume'], 8 * 3.14159265, delta=0.001)     # quarter disc of radius 4, pad 2

    def test_parts_are_scripted(self):
        for rid, row in self.cap.items():
            if rid[0] in 'PX' and True:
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

    def test_n_volume_tolerance_is_tight_and_the_default_is_unchanged(self):
        check = self.rt['expected_ok']
        self.assertEqual(check({'volume': 1000.0}, 1015.0, ([0, 0, 0], [1, 1, 1])), [])
        self.assertTrue(check({'volume': 1000.0}, 1015.0, ([0, 0, 0], [1, 1, 1]), rel=1e-3))
        self.assertEqual(check({'volume': 1000.0}, 1000.5, ([0, 0, 0], [1, 1, 1]), rel=1e-3), [])

    def test_mesh_volume_of_a_unit_box(self):
        class P:
            def __init__(self, x, y, z):
                self.x, self.y, self.z = x, y, z
        pts = [P(x, y, z) for x in (0, 1) for y in (0, 1) for z in (0, 1)]
        idx = lambda x, y, z: x * 4 + y * 2 + z
        quads = [((0, 0, 0), (1, 0, 0), (1, 1, 0), (0, 1, 0)), ((0, 0, 1), (0, 1, 1), (1, 1, 1), (1, 0, 1)),
                 ((0, 0, 0), (0, 1, 0), (0, 1, 1), (0, 0, 1)), ((1, 0, 0), (1, 0, 1), (1, 1, 1), (1, 1, 0)),
                 ((0, 0, 0), (0, 0, 1), (1, 0, 1), (1, 0, 0)), ((0, 1, 0), (1, 1, 0), (1, 1, 1), (0, 1, 1))]
        tris = []
        for q in quads:
            a, b, c, d = [idx(*p) for p in q]
            tris += [(a, b, c), (a, c, d)]

        class Shape:
            @staticmethod
            def tessellate(_):
                return pts, tris
        self.assertAlmostEqual(self.rt['mesh_volume'](Shape, 0.1), 1.0, places=9)

    def test_sheet_metal_helpers(self):
        self.assertEqual(self.rt['axis_of']('-Y'), (1, -1.0))
        with self.assertRaises(self.rt['NotScripted']):
            self.rt['axis_of']('up')
        flat = self.rt['flat_problems']
        self.assertEqual(flat({'flat': [116.95, 76.95]}, [116.96, 76.95]), [])
        self.assertTrue(flat({'flat': [116.95, 76.95]}, [100.0, 76.95]))
        self.assertTrue(flat({'flat': [116.95, 76.95]}, None))
        self.assertEqual(flat({}, None), [])

    def test_face_colours_round_trip_through_the_material_list(self):
        data = self.rt['material_list_bytes']([(1.0, 0.0, 0.0), (0.0, 0.0, 1.0)])
        self.assertEqual(self.rt['read_material_list'](data), [(1.0, 0.0, 0.0), (0.0, 0.0, 1.0)])

    def test_face_colours_are_written_into_the_gui_document(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            path = pathlib.Path(d) / 'x.FCStd'
            with zipfile.ZipFile(path, 'w') as z:
                z.writestr('Document.xml', '<Document/>')
            back = self.rt['write_face_colours'](path, {'Body': [(1.0, 0.0, 0.0), (0.0, 0.0, 1.0)]})
            self.assertEqual(back, {'Body': [(1.0, 0.0, 0.0), (0.0, 0.0, 1.0)]})
            with zipfile.ZipFile(path) as z:
                self.assertEqual(sorted(z.namelist()), ['Document.xml', 'GuiDocument.xml', 'ShapeAppearance1'])

    def test_missing_addon_is_not_scripted_with_the_pinned_version(self):
        class Fc:
            @staticmethod
            def getUserAppDataDir():
                return '/nonexistent/'
        names = ('SheetMetalCmd', 'SheetMetalBaseCmd', 'SheetMetalHem', 'SheetMetalCornerReliefCmd', 'SheetMetalUnfoldCmd', 'SheetMetalFoldCmd')
        with mock.patch.dict(sys.modules, {n: None for n in names}), \
                mock.patch.dict(os.environ, {'FIXTURE_SHEETMETAL': '/nonexistent/x'}):
            with self.assertRaises(self.rt['NotScripted']) as ctx:
                self.rt['load_sheetmetal'](Fc)
        self.assertIn(emit_freecad.SHEETMETAL_COMMIT[:10], str(ctx.exception))
        self.assertIn('FIXTURE_SHEETMETAL', str(ctx.exception))

    def test_addon_version_is_read_from_its_package_file(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            (pathlib.Path(d) / 'package.xml').write_text('<package><version>9.9.9</version></package>')
            fakes = {}
            for n in ('SheetMetalCmd', 'SheetMetalBaseCmd', 'SheetMetalHem', 'SheetMetalCornerReliefCmd', 'SheetMetalUnfoldCmd', 'SheetMetalFoldCmd'):
                fakes[n] = mock.MagicMock(__file__=str(pathlib.Path(d) / (n + '.py')))
            with mock.patch.dict(sys.modules, fakes):
                mods, version = self.rt['load_sheetmetal'](FakeFreeCAD)
            self.assertEqual(version, '9.9.9')
            self.assertEqual(sorted(mods), sorted(fakes))

    def test_hem_length_maps_to_the_addon_width(self):
        # Inventor's hem length runs over the whole bend; the add-on's width starts at the bend's outer top.
        # Recipe S04a (gap 1, length 8, t 2) makes the add-on width 8 - (1/2 + 2) = 5.5; S04b (gap 1.5) 5.25.
        build = self.rt['SheetMetalBuild'](mock.MagicMock(), 'S04a', mock.MagicMock(), mock.MagicMock(), mock.MagicMock())
        build.sm = dict(t=2.0, r=1.0, k=0.44, up=2, sign=1.0)
        build.sm_mods = {'SheetMetalHem': mock.MagicMock()}
        build.sm_feature = mock.MagicMock()
        build.finish = mock.MagicMock()
        build.free_edge = mock.MagicMock(return_value=('Edge7', 1))
        build.shape_owner = mock.MagicMock()
        feat = build.sm_feature.return_value
        feat.Shape.cut.return_value.Solids = [mock.MagicMock(Volume=10.0, CenterOfMass=mock.MagicMock(x=50.0, y=55.0, z=20.0))]
        op = {'edge': {'edge': {'through': [50, 60, 20], 'dir': 'X'}}, 'hem_type': 'single', 'direction': '-Y', 'gap': 1, 'length': 8}
        build.sm_hem({'action': 'hem', 'app': op}, op)
        self.assertEqual((feat.width, feat.opening, feat.HemType), (5.5, 1.0, 'Open'))
        op['gap'] = 1.5
        build.sm_hem({'action': 'hem', 'app': op}, op)
        self.assertEqual(feat.width, 5.25)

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


class DrawingHelperTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    def test_scales_and_sheet_sizes(self):
        self.assertEqual(self.rt['parse_scale']('1:2'), 0.5)
        self.assertEqual(self.rt['parse_scale']('2:1'), 2.0)
        self.assertEqual(self.rt['sheet_size']('A4', 'portrait'), (210.0, 297.0))
        self.assertEqual(self.rt['sheet_size']('Letter', 'landscape'), (279.4, 215.9))

    def test_templates_cover_every_sheet_the_recipes_ask_for(self):
        asked = set()
        for row in self.rt['RECIPES']:
            if row.get('kind') != 'drawing':
                continue
            for op in row['ops']:
                if op.get('type') != 'drawing':
                    continue
                for sheet in op.get('sheets') or [op]:
                    if sheet.get('size'):
                        asked.add((sheet['size'], sheet['orientation'].split('_')[0]))
        self.assertTrue(asked <= set(self.rt['TEMPLATE_FILES']) | {('A3', 'portrait')}, asked)

    def test_pdf_writer_makes_a_readable_file(self):
        pdf = self.rt['PdfSheet']()
        page = pdf.new_page(100, 50)
        pdf.polyline(page, [(1, 1), (50, 20)])
        pdf.text(page, 5, 5, 3, 'R5 (a) \u00b0')
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            path = pathlib.Path(d) / 'a.pdf'
            pdf.save(path)
            data = path.read_bytes()
        self.assertTrue(data.startswith(b'%PDF-1.4'))
        self.assertIn(b'%%EOF', data)
        self.assertIn(b'/Count 1', data)
        self.assertIn(b'R5 \\(a\\) ?', data)
        self.assertNotIn(b'/Author', data)

    def test_svg_path_points(self):
        polys = self.rt['_path_points']('m10 20h5v-5z M0 0 L3 4')
        self.assertEqual(polys[0], [(10.0, 20.0), (15.0, 20.0), (15.0, 15.0), (10.0, 20.0)])
        self.assertEqual(polys[1], [(0.0, 0.0), (3.0, 4.0)])

    def test_template_text_is_drawn_from_the_filled_fields(self):
        pdf = self.rt['PdfSheet']()
        page = pdf.new_page(100, 50)
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            svg = pathlib.Path(d) / 't.svg'
            svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" xmlns:freecad="x" width="100mm" height="50mm" viewBox="0 0 100 50">'
                           '<path d="m1 1h98" stroke="#000"/><text x="5" y="5" freecad:editable="Who"><tspan x="5" y="5">Designed by Name</tspan></text></svg>')
            self.rt['draw_template'](pdf, page, svg, 100, 50, {'Who': 'Fixture Builder'})
        ops = ' '.join(page['ops'])
        self.assertIn('(Fixture Builder)', ops)
        self.assertNotIn('Designed by Name', ops)

    def test_expected_view_types(self):
        f = self.rt['expected_view_types']
        sheet = {'views': [{'type': 'base'}, {'type': 'section'}]}
        self.assertEqual(f(sheet, False), ['TechDraw::DrawViewPart', 'TechDraw::DrawViewSection'])
        sheet = {'views': [{'type': 'base'}, {'type': 'projected'}, {'type': 'projected'}]}
        self.assertEqual(f(sheet, True), ['TechDraw::DrawProjGroupItem'] * 3)
        self.assertEqual(f(sheet, False), ['TechDraw::DrawViewPart'] * 2 + ['TechDraw::DrawViewPart'])
        self.assertEqual(f({'views': []}, False), [])

    def test_drawing_rows_carry_their_model_and_all_dimensions(self):
        rows = {r['id']: r for r in self.rt['RECIPES']}
        d05 = [op for op in rows['D05a']['ops'] if op['type'] == 'drawing'][0]
        self.assertEqual([d['value'] for d in d05['dimensions']], [40, 30, 5, 25])
        self.assertEqual(rows['D05a']['models']['D04a']['expect']['bbox'], [[0, 0, 0], [40, 30, 30]])
        self.assertEqual([op.get('op') for op in rows['D09b']['ops'] if op['type'] == 'app_specific'],
                         ['external_design', 'edit_external_design'])

    def test_a_drawing_recipe_row_that_is_not_scripted_keeps_its_reason(self):
        emit = emit_freecad
        saved = emit.DRAWING_WHY
        emit.DRAWING_WHY = {'parts_list': 'no parts list'}
        try:
            cap = emit.capability(core.load_specs())
        finally:
            emit.DRAWING_WHY = saved
        self.assertEqual(cap['D08a']['why_not'], 'no parts list')
        self.assertTrue(cap['D01a']['scripted'])

    def test_dimension_check_names_the_wrong_value(self):
        b = self.rt['DrawingBuild'].__new__(self.rt['DrawingBuild'])
        b.dim_log = [dict(tag='x', want=40.0, got=40.0, kind='DistanceX'), dict(tag='y', want=30.0, got=29.0, kind='DistanceY')]
        with self.assertRaisesRegex(RuntimeError, 'y reads 29.0'):
            b.check_dimensions()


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
                if recipe['id'] != 'D05a':
                    (out / (recipe['id'] + '.step')).write_text('s')
                if recipe['id'] == 'D05a':
                    (out / 'D05a.pdf').write_text('p')
                    (out / 'D05a.dxf').write_text('d')
                    return 'D05a.FCStd', ['D05a.pdf', 'D05a.dxf'], []
                return recipe['id'] + '.FCStd', recipe['id'] + '.step', []
            rt['build_design'] = build_design
            rt['main'].__globals__['build_design'] = build_design
            env = {'FIXTURE_OUTPUT': d, 'FIXTURE_FILTER': 'P01a,P02a,S10a,D05a'}
            mods = {'FreeCAD': fake, 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}
            with mock.patch.dict(os.environ, env), mock.patch.dict(sys.modules, mods):
                results = rt['main']()
            folder = next(pathlib.Path(d).iterdir())
            self.assertEqual(folder.name, 'build_freecad-FreeCAD-' + emit_freecad.BUILDER_VERSION)
            rows = json.loads((folder / 'results.json').read_text())
            self.assertEqual([(r['id'], r['status']) for r in rows], [('P01a', 'ok'), ('P02a', 'failed'), ('S10a', 'not_scripted'), ('D05a', 'ok')])
            self.assertEqual(rows[3]['files'], ['D05a.FCStd', 'D05a.pdf', 'D05a.dxf'])
            for r in rows:
                self.assertEqual((r['app'], r['version'], r['build'], r['output_folder']), ('FreeCAD', '1.1.4', '20260928', folder.name))
            self.assertEqual(rows[0]['files'], ['P01a.FCStd', 'P01a.step'])
            self.assertNotIn(str(pathlib.Path.home()), rows[1]['error'])
            self.assertIn('SheetMetal', rows[2]['error'])
            log = (folder / 'run.log').read_text().splitlines()
            self.assertEqual(log[0], str(folder))
            self.assertEqual([l for l in log if l.startswith('START')], ['START P01a', 'START P02a', 'START S10a', 'START D05a'])
            self.assertFalse((folder / 'P02a.FCStd').exists())
            with zipfile.ZipFile(folder / 'FreeCAD-1.1.4-20260928.zip') as z:
                self.assertEqual(sorted(n.split('/')[-1] for n in z.namelist()), ['D05a.FCStd', 'D05a.dxf', 'D05a.pdf', 'P01a.FCStd', 'P01a.step', 'results.json'])


@unittest.skipUnless(os.environ.get('FREECADCMD') and os.environ.get('FIXTURE_REAL_SHEETMETAL'),
                     'set FREECADCMD and FIXTURE_REAL_SHEETMETAL=1 (the pinned SheetMetal add-on installed) to run S in real FreeCAD')
class RealSheetMetalRun(unittest.TestCase):
    """Runs the generated script in headless FreeCAD for the S recipes (mini256 does this; no mock)."""

    def test_every_scripted_s_recipe_builds_and_matches_its_expected_size(self):
        import subprocess
        out = emit_freecad.emit(core.load_specs())
        cap = emit_freecad.capability(core.load_specs())
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            script = pathlib.Path(d) / 'build_freecad.py'
            script.write_text(out['builders/dist/freecad/build_freecad.py'], encoding='utf-8')
            ids = sorted(r for r in cap if r[0] == 'S')
            env = dict(os.environ, FIXTURE_OUTPUT=str(pathlib.Path(d) / 'out'), FIXTURE_FILTER=','.join(ids))
            subprocess.run([os.environ['FREECADCMD'], str(script)], env=env, cwd=d, capture_output=True, timeout=1500)
            results = json.loads(next((pathlib.Path(d) / 'out').iterdir()).joinpath('results.json').read_text())
        by_id = {r['id']: r for r in results}
        self.assertEqual(sorted(by_id), ids)
        for rid in ids:
            want = 'ok' if cap[rid]['scripted'] else 'not_scripted'
            self.assertEqual(by_id[rid]['status'], want, '%s: %s' % (rid, by_id[rid]['error']))


if __name__ == '__main__':
    unittest.main()
