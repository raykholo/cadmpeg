"""FreeCAD Fixture Builder: emitter, capability table, contract and privacy helpers (no FreeCAD needed)."""
import io
import json
import io
import math
import os
import pathlib
import sys
import tempfile
import time
import unittest
import zipfile
import zlib
from unittest import mock

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))
import core  # noqa: E402
import emit_freecad  # noqa: E402
import freecad_fake as ff  # noqa: E402

# P17 r2 adds six thread designs to the P family.
# Inventor-only isolation recipes add 35 P designs (P21-P32) and 5 S designs (S16-S17).
FAMILY_COUNTS = {'P': 87, 'S': 52, 'A': 67, 'X': 39, 'E': 16, 'D': 33, 'N': 62}


def load_runtime(source=None):
    """Exec the generated script without running main(); FreeCAD itself is never imported."""
    source = source or emit_freecad.emit(core.load_specs())['builders/dist/freecad/build_freecad.py']
    scope = {'FIXTURE_NO_MAIN': True, '__name__': 'fc_runtime'}
    exec(compile(source, 'build_freecad.py', 'exec'), scope)
    return scope


class RecordingGeometryTests(unittest.TestCase):
    def test_recording_runs_each_eligible_recipe_and_fails_unexpected_errors(self):
        source = """
class NotScripted(Exception):
    pass
RECIPES = [dict(id='declined', scripted=False, why_not='native thread unsupported'),
           dict(id='built', scripted=True, why_not=''),
           dict(id='gap', scripted=True, why_not='')]
def build_design(app, recipe, out, fc, part, sketcher, importer):
    if recipe['id'] == 'gap':
        app.newDocument('gap').addObject('PartDesign::Pocket', 'Pocket')
"""
        rows = ff.record_source(source)
        self.assertEqual([r['id'] for r in rows], ['declined', 'built', 'gap'])
        self.assertEqual([r['status'] for r in rows], ['not_scripted', 'ok', 'not_scripted'])
        self.assertEqual(rows[0]['error'], 'native thread unsupported')
        self.assertIn('PartDesign::Pocket', rows[2]['error'])
        with self.assertRaisesRegex(RuntimeError, 'geometry mismatch'):
            ff.record_source(source + "\n    raise RuntimeError('geometry mismatch')\n")

    def test_rectangle_pad_geometry_and_refusal(self):
        app = ff.RecordingApp()
        doc = app.newDocument('analytic')
        body = doc.addObject('PartDesign::Body', 'Body')
        sketch = body.newObject('Sketcher::SketchObject', 'Sketch')
        sketch.Placement = ff.RecordingPlacement(ff.Matrix(1, 0, 0, 10, 0, 1, 0, 20, 0, 0, 1, 30, 0, 0, 0, 1))
        points = [ff.Vector(x, y) for x, y in ((0, 0), (4, 0), (4, 3), (0, 3))]
        for a, b in zip(points, points[1:] + points[:1]):
            sketch.addGeometry(ff.LineSegment(a, b), False)
        pad = body.newObject('PartDesign::Pad', 'Pad')
        pad.Profile, pad.Type, pad.Length, pad.Reversed = sketch, 'Length', 5, True
        doc.recompute()
        self.assertEqual(body.Shape.Volume, 60)
        self.assertEqual(body.Shape.Area, 94)
        self.assertEqual(body.Shape.lo, (10, 20, 25))
        self.assertEqual(body.Shape.hi, (14, 23, 30))
        self.assertIs(body.Tip, pad)
        self.assertEqual(len(body.Shape.Faces), 6)
        self.assertEqual(len(body.Shape.Edges), 12)
        top = body.Shape.Faces[1]
        self.assertEqual(top.normalAt(0, 0).z, -1)
        self.assertEqual(top.distToShape(ff.Vertex(ff.Vector(12, 21, 25)))[0], 0)
        pad.TaperAngle = 3
        with self.assertRaisesRegex(ff.RecordingGap, 'tapered'):
            doc.recompute()

    def test_recording_box_fillet_geometry_and_suppression(self):
        doc = ff.RecordingApp().newDocument('fillet')
        body = doc.addObject('PartDesign::Body', 'Body')
        sk = body.newObject('Sketcher::SketchObject', 'Sketch')
        points = [ff.Vector(x, y) for x, y in ((0, 0), (10, 0), (10, 8), (0, 8))]
        for a, b in zip(points, points[1:] + points[:1]):
            sk.addGeometry(ff.LineSegment(a, b))
        pad = body.newObject('PartDesign::Pad', 'Pad')
        pad.Profile, pad.Length = sk, 6
        doc.recompute()
        names = ['Edge%d' % (i+1) for i, e in enumerate(pad.Shape.Edges)
                 if abs(e.Vertexes[1].Point.z-e.Vertexes[0].Point.z) == 6]
        fillet = body.newObject('PartDesign::Fillet', 'Fillet')
        fillet.Base, fillet.Radius = (pad, names), 1
        doc.recompute()
        loss = 1-math.pi/4
        self.assertAlmostEqual(body.Shape.Volume, 480-24*loss)
        self.assertAlmostEqual(body.Shape.Area, 376+24*(math.pi/2-2)-8*loss)
        self.assertTrue(body.Shape.isValid())
        self.assertIs(body.Tip, fillet)
        doc.recompute()
        self.assertAlmostEqual(body.Shape.Volume, 480-24*loss)
        fillet.Suppressed = True
        doc.recompute()
        self.assertEqual(body.Shape.Volume, 480)
        fillet.Suppressed = False
        fillet.Radius = 4
        with self.assertRaisesRegex(ff.RecordingGap, 'oversized'):
            doc.recompute()

    def test_circle_pad_geometry(self):
        doc = ff.RecordingApp().newDocument('circle')
        body = doc.addObject('PartDesign::Body', 'Body')
        sketch = body.newObject('Sketcher::SketchObject', 'Sketch')
        sketch.addGeometry(ff.Circle(ff.Vector(2, 3), ff.Vector(0, 0, 1), 2))
        pad = body.newObject('PartDesign::Pad', 'Pad')
        pad.Profile, pad.Type, pad.Length, pad.Reversed = sketch, 'Length', 5, False
        doc.recompute()
        self.assertAlmostEqual(body.Shape.Volume, 20 * math.pi)
        self.assertAlmostEqual(body.Shape.Area, 28 * math.pi)
        self.assertEqual(body.Shape.lo, (0, 1, 0))
        self.assertEqual(body.Shape.hi, (4, 5, 5))
        self.assertEqual(len(body.Shape.Faces), 3)
        side = body.Shape.Faces[2]
        point = ff.Vector(4, 3, 2)
        self.assertEqual(side.distToShape(ff.Vertex(point))[0], 0)
        self.assertEqual(side.normalAt(*side.Surface.parameter(point)).x, 1)
        with self.assertRaisesRegex(ff.RecordingGap, 'PartDesign::Pocket'):
            body.newObject('PartDesign::Pocket', 'Pocket')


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
        self.assertEqual(len(rows), 33)
        for rid, row in rows.items():
            if rid in ('D04a', 'D06a'):
                self.assertEqual(row['kind'], 'part', rid)
                continue
            self.assertEqual(row['kind'], 'drawing', rid)
            self.assertTrue(row['models'], rid)
        self.assertEqual(sorted(rows['D09b']['models']), ['D09-part'])
        # D20: one Top view of F04a and exactly one dimension, a diameter, a radius or an angle by variant.
        kinds = {v: [d['type'] for d in rows['D20' + v]['ops'][0]['dimensions']] for v in 'abc'}
        self.assertEqual(kinds, {'a': ['diameter'], 'b': ['radius'], 'c': ['angle']})
        for v in 'abc':
            self.assertEqual([x['orientation'] for x in rows['D20' + v]['ops'][0]['views']], ['Top'], v)
        self.assertEqual(sorted(rows['D08a']['models']), ['F10a'])

    def test_drawing_companions_are_drawing_rows_that_show_their_part(self):
        rt = load_runtime(self.out['builders/dist/freecad/build_freecad.py'])
        rows = {r['id']: r for r in rt['RECIPES']}
        companions = dict(D10='F04a', D11='D04a', D12='D06a', D13='P03a', D14='P03b', D15='P07a', D16='P08a', D17='P06a', D18='P06b', D19='F10a')
        for rid, model in companions.items():
            row = rows[rid + 'a']
            self.assertTrue(row['scripted'], rid)
            self.assertEqual((row['kind'], sorted(row['models'])), ('drawing', [model]), rid)
            op = [o for o in row['ops'] if o['type'] == 'drawing'][0]
            self.assertIn('iso', [v['type'] for v in op['views']], rid)
            self.assertEqual(self.cap[rid + 'a'], {'scripted': True, 'why_not': ''}, rid)
        self.assertEqual(rows['D19a']['ops'][0]['parts_list'], {'placement': 'top_right'})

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

    def test_asm_spec_file_is_what_the_generator_writes(self):
        import freecad_asm_spec
        self.assertEqual(emit_freecad.ASM_SPEC.read_text(encoding='utf-8'), freecad_asm_spec.render())

    def test_a11_to_a26_are_scripted_except_the_flexible_subassembly(self):
        rows = {rid: row for rid, row in self.cap.items() if rid[0] == 'A' and int(rid[1:3]) >= 11}
        self.assertEqual(len(rows), 44)
        self.assertEqual(sorted(rid for rid, row in rows.items() if not row['scripted']), ['A24a', 'A24b'])
        for rid in ('A24a', 'A24b'):
            self.assertIn('no flexible subassembly', rows[rid]['why_not'])

    def test_every_scripted_a11_to_a26_row_carries_the_shared_expectation(self):
        rt = load_runtime(emit_freecad.emit(self.specs)['builders/dist/freecad/build_freecad.py'])
        shared = json.loads((ROOT.parent / 'expect.json').read_text(encoding='utf-8'))['assemblies']
        for rid, want in shared.items():
            if rid == 'A27a':  # A27 is outside FreeCAD's booklet scope.
                self.assertNotIn(rid, rt['BY_ID'])
                continue
            row = rt['BY_ID'][rid]
            if row['scripted']:
                self.assertEqual(row['kind'], 'assembly', rid)
                self.assertEqual(row['asm_expect'], want, rid)
                self.assertTrue(row['ops'], rid)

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
            if rid.startswith('P17'):
                self.assertFalse(row['scripted'], rid)
                self.assertEqual(row['why_not'], emit_freecad.UNSUPPORTED_OPS['thread'], rid)
            # P20 is a five-program design (cut Feature scope); FreeCAD declines it with a reason.
            elif rid[0] in 'PX' and not rid.startswith('P20'):
                self.assertTrue(row['scripted'], rid)

    def test_suppressed_fillets_stay_in_tree_and_restore_volume(self):
        rt = load_runtime()
        rows = {r['id']: r for r in rt['RECIPES']}
        # P04f, P04g and P04h move from refused to scripted suppression.
        for rid in ('P04f', 'P04g', 'P04h'):
            row = rows[rid]
            self.assertTrue(row['scripted'])
            self.assertIn('not yet checked on a real FreeCAD run', row['notes'])
            doc = ff.Doc(rid)
            build = rt['Build'](doc, rid, ff.FakeApp(), None, None)
            body = build.new_body()
            base = body.newObject('PartDesign::Pad', 'Pad')
            base.Shape = ff.Shape(6000, (-10, -15, 0), (10, 15, 10))
            build.find_edge = lambda edge: (0, None)
            op = row['ops'][-1]
            build.do_fillet(dict(op, suppressed_in_tree=False))
            self.assertLess(body.Tip.Shape.Volume, row['expect']['volume'])
            # Start again from the pad, as the recipe does.
            body.Tip = base
            build.do_fillet(op)
            feat = body.Tip
            self.assertTrue(feat.Suppressed)
            self.assertIn(feat, doc.Objects)
            self.assertIn(feat, body.Group)
            self.assertEqual(len(feat.Base[1]), len(op['edges']))
            self.assertEqual(feat.Radius, op['r'])
            self.assertEqual(body.Shape.Volume, row['expect']['volume'])
            original = body.newObject
            def legacy(kind, name):
                obj = original(kind, name)
                del obj.Suppressed
                return obj
            body.newObject = legacy
            body.Tip = base
            with self.assertRaisesRegex(rt['NotScripted'], 'Suppressed property missing'):
                build.do_fillet(op)
            self.assertIn(body.Tip, doc.Objects)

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
        self.assertEqual(self.rt['scrub_text']('array', '', 'sam', ''), 'array')

    def test_step_header_is_neutralised(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            p = pathlib.Path(d) / 'a.step'
            p.write_text("HEADER;\nFILE_DESCRIPTION(('x'),'2;1');\nFILE_NAME('/home/me/a.step','2026',('Me'),('Org'),'pp','FreeCAD','');\nENDSEC;\n")
            self.rt['clean_step'](p)
            text = p.read_text()
            self.assertIn("FILE_NAME('a.step','',('Fixture Builder'),('Fixture Builder')", text)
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
        self.assertIn(b'R5 \\(a\\) \\260', data)   # the degree sign, in WinAnsiEncoding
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

    def test_an_iso_view_counts_as_a_plain_view_part_beside_a_projection_group(self):
        sheet = {'views': [{'type': 'base'}, {'type': 'projected'}, {'type': 'projected'}, {'type': 'iso'}, {'type': 'section'}]}
        self.assertEqual(self.rt['expected_view_types'](sheet, True),
                         sorted(['TechDraw::DrawProjGroupItem'] * 3 + ['TechDraw::DrawViewPart', 'TechDraw::DrawViewSection']))

    def drawing_stub(self):
        b = self.rt['DrawingBuild'].__new__(self.rt['DrawingBuild'])
        b.V = lambda *a: a
        return b

    def test_an_iso_view_looks_along_the_diagonal_at_its_own_scale_and_is_a_view_of_its_own(self):
        b = self.drawing_stub()
        calls = []

        def add_base(entry, model, spec, pos, direction=None, scale=None):
            v = mock.MagicMock(name='iso')
            calls.append((pos, direction, scale))
            entry['views'].append(('base', v))
            return v
        b.add_base = add_base
        entry = {'views': [('group', 'g')]}
        v = b.add_iso_view(entry, {}, {'type': 'iso', 'scale': '1:2'}, (10.0, 20.0))
        self.assertEqual(calls, [((10.0, 20.0), 'isometric', 0.5)])
        self.assertEqual(entry['views'][-1], ('iso', v))
        self.assertEqual(self.rt['VIEW_AXES']['isometric'][0], (1, -1, 1))

    def test_a_sheet_with_a_projection_group_puts_section_and_iso_views_in_a_column_to_its_right(self):
        b = self.drawing_stub()
        placed = []
        b.add_section_view = lambda entry, base, spec, model, pos: placed.append(('section', base, pos))
        b.add_iso_view = lambda entry, model, spec, pos: placed.append(('iso', pos))
        b.add_detail_view = lambda entry, base, spec, pos: placed.append(('detail', pos))
        entry = {'base_view': 'anchor'}
        b.layout_right_column(entry, {}, [{'type': 'section'}], [], [{'type': 'iso'}], (148.5, 127.0))
        self.assertEqual(placed, [('section', 'anchor', (223.5, 162.0)), ('iso', (223.5, 92.0))])

    def test_a_projection_groups_items_are_read_back_sorted_with_the_other_views(self):
        """Real FreeCAD lists the iso and section views before the group's items; the comparison must not depend on that order."""
        T = lambda t, **k: mock.MagicMock(TypeId=t, **k)
        group = T('TechDraw::DrawProjGroup', Views=[T('TechDraw::DrawProjGroupItem') for _ in range(3)])
        page = mock.MagicMock(Views=[T('TechDraw::DrawViewPart'), T('TechDraw::DrawViewSection'), group,
                                     T('TechDraw::DrawViewDimension')])
        sheet = {'views': [{'type': 'base'}, {'type': 'projected'}, {'type': 'projected'}, {'type': 'iso'}, {'type': 'section'}]}
        self.assertEqual(self.rt['sheet_view_types'](page), self.rt['expected_view_types'](sheet, True))

    def test_a_dimension_to_a_silhouette_point_without_a_vertex_gets_a_cosmetic_vertex(self):
        """The far side of a cylinder seen side-on is an outline with no vertex: the dimension makes one there (D16a on FreeCAD 1.1)."""
        b = self.drawing_stub()
        view = mock.MagicMock(TypeId='TechDraw::DrawViewPart', name='front')
        vertices = {(30.0, 5.0): 'Vertex1'}
        made = []
        b.view_offset = lambda v, model: (0.0, 0.0)
        b.project_point = lambda v, model, p: (p[0], p[2])
        b.doc = mock.MagicMock()
        b.find_vertex = lambda v, pt, axis=None, tol=1e-3: vertices.get((float(pt[0]), float(pt[1])))
        view.makeCosmeticVertex.side_effect = lambda pt: vertices.__setitem__((pt[0], pt[1]), 'Vertex9')
        b.add_dimension = lambda entry, v, kind, refs, value, tag: made.append((kind, refs, value)) or 'dim'
        entry = {'views': [('base', view)], 'dimdraw': []}
        b.dimension_between(entry, {}, {'between': [[-30, 0, 5], [30, 0, 5]], 'value': 60}, 'tag')
        self.assertEqual(made, [('DistanceX', ['Vertex9', 'Vertex1'], 60)])

    def test_a_projection_group_whose_side_view_crosses_the_sheet_edge_moves_right(self):
        b = self.drawing_stub()
        V = lambda x: mock.MagicMock(X=x)
        edge = lambda *xs: mock.MagicMock(Vertexes=[V(x) for x in xs])
        views = {'front': (0.0, (-30.0, 30.0)), 'right': (-75.0, (-30.0, 30.0))}
        items = [mock.MagicMock(X=x) for x, _ in views.values()]
        spans = dict(zip(map(id, items), (s for _, s in views.values())))
        b.view_edges = lambda item: [(0, edge(*spans[id(item)]))]
        b.doc = mock.MagicMock()
        group = mock.MagicMock(X=108.5, Views=items)
        b.keep_group_inside(group)
        self.assertEqual(group.X, 125.0)          # the right view's left edge was at 3.5 mm, now 20 mm
        group = mock.MagicMock(X=180.0, Views=items)
        b.keep_group_inside(group)
        self.assertEqual(group.X, 180.0)          # a group already inside stays where it is

    def test_no_dimension_is_read_from_an_iso_view(self):
        b = self.drawing_stub()
        iso, base = mock.MagicMock(TypeId='TechDraw::DrawViewPart', name='iso'), mock.MagicMock(TypeId='TechDraw::DrawViewPart', name='base')
        b.view_offset = lambda view, model: (0.0, 0.0)
        b.project_point = lambda view, model, p: (p[0], p[2])
        b.find_vertex = lambda view, pt, axis=None: 'Vertex1'
        made = []
        b.add_dimension = lambda entry, view, kind, refs, value, tag: made.append((view, kind, value)) or 'dim'
        entry = {'views': [('iso', iso), ('base', base)], 'dimdraw': []}
        b.dimension_between(entry, {}, {'between': [[0, 0, 0], [40, 0, 0]], 'value': 40}, 'tag')
        self.assertEqual(made, [(base, 'DistanceX', 40)])
        with self.assertRaisesRegex(RuntimeError, 'no view of the sheet'):
            b.dimension_between({'views': [('iso', iso)], 'dimdraw': []}, {}, {'between': [[0, 0, 0], [40, 0, 0]], 'value': 40}, 'tag')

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

    @staticmethod
    def listDocuments():
        return {}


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
            rt['find_template'] = lambda *a: pathlib.Path('stock-template.svg')   # the double has no FreeCAD resource folder
            env = {'FIXTURE_OUTPUT': d, 'FIXTURE_FILTER': 'P01a,P02a,S10a,D05a', 'FIXTURE_DESKTOP': 'off'}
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


class AssemblyJointTests(unittest.TestCase):
    """Joints and the assembly self-check, on the stand-in in builders/mock/freecad_fake.py (no FreeCAD)."""

    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    def make(self, solver=None, name='A02a'):
        app = ff.FakeApp()
        doc = app.newDocument(name, solver)
        b = self.rt['Build'](doc, name, app, mock.MagicMock(), mock.MagicMock())
        ju, ua = ff.joint_modules()
        b.joint_modules = lambda: (ju, ua)
        b.assembly_object()
        b.element_name = lambda entry, sel: 'Face1'
        b.tangent_radius = lambda moving, sel: 2.5
        self.app, self.doc, self.b = app, doc, b
        return b

    def insert(self, name, recipe, volume, lo, hi, at=(0, 0, 0), grounded=False):
        b = self.b
        body = self.doc.addObject('PartDesign::Body', 'Body_' + name)
        body.Shape = ff.Shape(volume, lo, hi)
        link = b.asm.newObject('App::Link', name)
        link.LinkedObject = body
        link.Placement = ff.Placement(ff.Vector(*at))
        entry = dict(link=link, body=body, build=None, recipe=recipe, visible=True, name=name, link_name=link.Name)
        b.components[name] = entry
        b.expected[link.Name] = b.copy_placement(link.Placement)
        if grounded:
            b.ground(entry, True)
        return entry

    def two_parts(self, solver=None, ring_at=(70, 0, 0)):
        self.make(solver)
        block = self.insert('block', 'P01a', 6000, (-10, -15, 0), (10, 15, 10), grounded=True)
        ring = self.insert('ring', 'P02a', 62831.85, (-30, -30, 0), (30, 30, 40), at=ring_at)
        return block, ring

    def expected_move(self, dz):
        def place(con, kind, moving, fixed, sa, sb):
            pl = moving['link'].Placement
            moving['link'].Placement = ff.Placement(pl.Base + ff.Vector(0, 0, dz), pl.Rotation)
        return place

    def test_trials_cover_both_signs_and_the_kick_for_angles(self):
        jt = self.rt['joint_trials']
        self.assertEqual([(t['value'], t['flip']) for t in jt('mate', {'offset': 0})], [(0.0, False), (0.0, True)])
        self.assertEqual({t['value'] for t in jt('flush', {'offset': 5})}, {5.0, -5.0})
        self.assertEqual({t['kick'] for t in jt('angle', {'angle': 30})}, {0.0, 10.0, -10.0})
        self.assertEqual({t['value'] for t in jt('tangent', {}, radius=2.5)}, {0.0, 2.5, -2.5})
        with self.assertRaises(self.rt['NotScripted']):
            jt('weld', {})

    def test_every_relation_has_a_joint_type_that_exists_in_freecad_1_1(self):
        ju, _ = ff.joint_modules()
        for kind, joint in self.rt['JOINT_FOR_RELATION'].items():
            self.assertIn(joint, ju.JointTypes, kind)
        self.assertEqual(set(self.rt['JOINT_FOR_RELATION']), {'mate', 'flush', 'angle', 'insert', 'tangent'})

    def test_placement_delta(self):
        d = self.rt['placement_delta']
        a = ff.Placement(ff.Vector(1, 2, 3), ff.Rotation(ff.Vector(0, 0, 1), 30))
        b = ff.Placement(ff.Vector(1, 2, 4), ff.Rotation(ff.Vector(0, 0, 1), 31))
        dist, turn = d(a, b)
        self.assertAlmostEqual(dist, 1.0)
        self.assertAlmostEqual(turn, math.radians(1), places=9)
        self.assertTrue(self.rt['placement_matches'](a, ff.Placement(ff.Vector(1, 2, 3 + 1e-7), a.Rotation)))
        self.assertFalse(self.rt['placement_matches'](a, ff.Placement(ff.Vector(1, 2, 3 + 1e-5), a.Rotation)))

    def test_a_mate_becomes_a_distance_joint_when_the_solver_reproduces_the_placement(self):
        def solver(doc):    # the solver only honours the reversed joint with Distance -5
            joint = next(o for o in doc.Objects if getattr(o, 'JointType', None) == 'Distance')
            flipped = abs(joint.Offset2.Rotation.Angle - math.pi) < 1e-9
            ring = doc.getObject('ring')
            if flipped and joint.Distance == -5.0:
                ring.Placement = ff.Placement(ff.Vector(70, 0, 15))
            else:
                ring.Placement = ff.Placement(ff.Vector(70, 0, 99))
            return 0
        block, ring = self.two_parts(solver)
        self.b.place_by_constraint = self.expected_move(15)
        self.b.constrain({'type': 'mate', 'a': 'ring', 'b': 'block', 'offset': 5})
        rows = [r for r in self.b.joint_log if r['relation'] == 'mate']
        self.assertEqual(len(rows), 1)
        self.assertEqual((rows[0]['joint'], rows[0]['value'], rows[0]['flip'], rows[0]['a'], rows[0]['b']), ('Distance', -5.0, True, 'ring', 'block'))
        joints = [o for o in self.doc.Objects if hasattr(o, 'JointType')]
        self.assertEqual([(j.JointType, j.Reference1[0].Name, j.Reference2[0].Name) for j in joints], [('Distance', 'ring', 'block')])
        self.assertEqual(ring['link'].Placement.Base.z, 15)
        grounded = [o for o in self.doc.Objects if hasattr(o, 'ObjectToGround')]
        self.assertEqual([g.ObjectToGround.Name for g in grounded], ['block'])

    def test_a_relation_no_joint_reproduces_is_kept_as_a_placement_and_says_why(self):
        block, ring = self.two_parts(lambda doc: 0)         # the solver never moves anything
        self.b.place_by_constraint = self.expected_move(10)
        self.b.constrain({'type': 'flush', 'a': 'ring', 'b': 'block', 'offset': 0})
        row = [r for r in self.b.joint_log if r['relation'] == 'flush'][0]
        self.assertIsNone(row['joint'])
        self.assertIn('Distance joint solves to another placement', row['fallback'])
        self.assertEqual(ring['link'].Placement.Base.z, 10)
        self.assertFalse([o for o in self.doc.Objects if hasattr(o, 'JointType')])
        self.assertTrue(any('kept as a placement' in n for n in self.b.notes))

    def test_a_missing_assembly_workbench_falls_back_per_relation(self):
        block, ring = self.two_parts(lambda doc: 0)

        def boom():
            raise ImportError('no JointObject')
        self.b.joint_modules = boom
        self.b.place_by_constraint = self.expected_move(10)
        self.b.constrain({'type': 'mate', 'a': 'ring', 'b': 'block'})
        row = [r for r in self.b.joint_log if r['relation'] == 'mate'][0]
        self.assertIn('no JointObject', row['fallback'])

    def test_grounding_adds_and_removes_the_grounded_joint(self):
        block, ring = self.two_parts()
        self.b.ground(ring, True)
        self.b.ground(ring, True)
        self.assertEqual(len([o for o in self.doc.Objects if hasattr(o, 'ObjectToGround')]), 2)
        self.b.ground(block, False)
        self.assertEqual([o.ObjectToGround.Name for o in self.doc.Objects if hasattr(o, 'ObjectToGround')], ['ring'])
        self.assertEqual([r['a'] for r in self.b.joint_log if r['relation'] == 'ground'], ['ring'])

    def test_a_tangent_adds_a_perpendicular_joint_and_starts_from_the_laid_down_pose(self):
        starts = []

        def solver(doc):
            starts.append(doc.getObject('ring').Placement.Rotation.Angle)
            doc.getObject('ring').Placement = ff.Placement(ff.Vector(70, 0, 12.5), ff.Rotation(ff.Vector(1, 0, 0), 90))
            return 0
        block, ring = self.two_parts(solver)

        def place(con, kind, moving, fixed, sa, sb):
            moving['link'].Placement = ff.Placement(ff.Vector(70, 0, 12.5), ff.Rotation(ff.Vector(1, 0, 0), 90))
        self.b.place_by_constraint = place
        self.b.constrain({'type': 'tangent', 'a': 'ring', 'b': 'block', 'solution': 'outside'})
        types = sorted(o.JointType for o in self.doc.Objects if hasattr(o, 'JointType'))
        self.assertEqual(types, ['Distance', 'Perpendicular'])
        self.assertAlmostEqual(starts[0], math.pi / 2)
        self.assertEqual([r['joint'] for r in self.b.joint_log if r['relation'] == 'tangent'], ['Distance', 'Perpendicular'])

    def test_unknown_relation_is_not_scripted(self):
        self.two_parts()
        with self.assertRaises(self.rt['NotScripted']):
            self.b.constrain({'type': 'gear', 'a': 'ring', 'b': 'block'})

    def finish(self, solver=None):
        """A saved two-part assembly (mate, ring on the block) ready for verify_assembly."""
        def solve(doc):
            doc.getObject('ring').Placement = ff.Placement(ff.Vector(70, 0, 10))
            return 0
        block, ring = self.two_parts(solver or solve)
        self.b.place_by_constraint = self.expected_move(10)
        self.b.constrain({'type': 'mate', 'a': 'ring', 'b': 'block'})
        for entry in (block, ring):
            entry['link'].Shape = entry['body'].Shape.copy()
            entry['link'].Shape.transformShape(entry['link'].Placement)
        return block, ring

    def test_the_self_check_passes_and_reports_what_it_found(self):
        self.finish()
        report = self.b.verify_assembly(self.app, 'out/A02a.FCStd')
        self.assertEqual((report['components'], report['joints'], report['grounded']), (2, 1, 1))
        self.assertEqual([p['component'] for p in report['parts']], ['block', 'ring'])
        self.assertEqual(report['parts'][0]['volume'], 6000)
        self.assertEqual(report['assembled_bbox'], [[-10.0, -30.0, 0.0], [100.0, 30.0, 50.0]])
        self.assertEqual(self.b.joint_log[1]['joint'], 'Distance')

    def test_the_self_check_names_a_wrong_placement(self):
        block, ring = self.finish()
        ring['link'].Placement = ff.Placement(ff.Vector(70, 0, 10.001))
        with self.assertRaisesRegex(RuntimeError, r'ring global placement is off by 0.001 mm'):
            self.b.verify_assembly(self.app, 'out/A02a.FCStd')

    def test_the_self_check_names_a_wrong_volume_and_bbox_and_count(self):
        block, ring = self.finish()
        block['body'].Shape = ff.Shape(5000, (-10, -15, 0), (10, 15, 12))
        ring['link'].Shape.hi = (100, 30, 60)
        self.doc.addObject('App::Link', 'stray')
        with self.assertRaises(RuntimeError) as cm:
            self.b.verify_assembly(self.app, 'out/A02a.FCStd')
        text = str(cm.exception)
        self.assertIn('3 components after reopening, expected 2', text)
        self.assertIn('block: volume 5000.00, expected 6000.00', text)
        self.assertIn('block: bbox maxZ 12.000, expected 10.000', text)
        self.assertIn('ring bbox maxZ 60.000000, expected 50.000000', text)

    def test_the_self_check_names_a_missing_joint(self):
        block, ring = self.finish()
        joint = next(o for o in self.doc.Objects if hasattr(o, 'JointType'))
        self.doc.removeObject(joint.Name)
        with self.assertRaisesRegex(RuntimeError, r'joints after reopening \[\], expected'):
            self.b.verify_assembly(self.app, 'out/A02a.FCStd')

    def test_the_self_check_fails_if_the_saved_joints_solve_elsewhere(self):
        calls = []

        def solver(doc):
            calls.append(1)
            doc.getObject('ring').Placement = ff.Placement(ff.Vector(70, 0, 10 if len(calls) < 2 else 11))
            return 0
        self.finish(solver)
        with self.assertRaisesRegex(RuntimeError, r'after re-solving the saved joints'):
            self.b.verify_assembly(self.app, 'out/A02a.FCStd')

    def test_pattern_copies_are_checked_and_logged_without_a_joint(self):
        block, ring = self.two_parts()
        self.b.pattern_component({'component': 'ring', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 70}})
        row = [r for r in self.b.joint_log if r['relation'] == 'pattern'][0]
        self.assertIsNone(row['joint'])
        self.assertIn('no pattern joint', row['fallback'])
        for name in ('ring', 'ring_2', 'ring_3'):
            link = self.doc.getObject(name)
            link.Shape = ring['body'].Shape.copy()
            link.Shape.transformShape(link.Placement)
        self.doc.getObject('block').Shape = block['body'].Shape.copy()
        self.assertEqual(self.b.verify_assembly(self.app, 'out/A02a.FCStd')['components'], 4)


@unittest.skipUnless(os.environ.get('FREECADCMD') and os.environ.get('FIXTURE_REAL_SHEETMETAL'),
                     'set FREECADCMD and FIXTURE_REAL_SHEETMETAL=1 (the pinned SheetMetal add-on installed) to run S in real FreeCAD')
class RealSheetMetalRun(unittest.TestCase):
    """Runs the generated script in headless FreeCAD for the S recipes (the FreeCAD test host does this; no mock)."""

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


class AsmV2CompareTests(unittest.TestCase):
    """The expectation compare of the A11 to A26 assemblies (pure data, no FreeCAD)."""

    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()
        cls.shared = json.loads((ROOT.parent / 'expect.json').read_text(encoding='utf-8'))['assemblies']

    def found_like(self, rid):
        """A reopened assembly that is exactly what the expectation says."""
        exp = self.shared[rid]
        found = dict(solids=exp['solids'], bbox=[list(exp['bbox'][0]), list(exp['bbox'][1])],
                     instances={i['path']: dict(t=list(i['t']), R=[list(r) for r in i['R']], suppressed=bool(i.get('suppressed')), part=i['part'],
                                                grounded=bool(i['grounded']), external=bool(i.get('external')))
                                for i in exp['instances']},
                     probes=[p[3] == 'in' for p in exp.get('probes', [])],
                     free={k: dict(rot=list(v['rot']), trans=list(v['trans'])) for k, v in exp.get('free', {}).items()}, joints=[],
                     external_refs=sorted(exp.get('external_refs', [])), levels=exp.get('levels'), leaf_bbox={})
        if exp.get('joint'):
            jtype = self.rt['ASM2_JOINT'][exp['joint']]
            keep = self.rt['ASM2_LIMIT_KEYS'].get(jtype, ())
            found['joints'] = [dict(type=jtype, suppressed=False, limits={k: list(v) for k, v in (exp.get('limits') or {}).items() if k in keep and v is not None})]
        if exp.get('mate_suppressed'):
            found['joints'] = found['joints'] + [dict(type='Distance', suppressed=True, limits={})]
        if 'pattern' in exp:
            found['pattern'] = self.rt['asm2_pattern']([dict(t=i['t'], R=i['R']) for i in exp['instances'] if i['path'].endswith('/block')], exp['pattern'].get('axis', 'Z')[0])
        if 'mirror_plane' in exp:
            axis, value = exp['mirror_plane'].replace(' ', '').split('=')
            a, c = 'xyz'.index(axis), float(value)
            one = ([0.0, 0.0, 0.0], [10.0, 20.0, 5.0])
            two = ([0.0, 0.0, 0.0], [10.0, 20.0, 5.0])
            two[0][a], two[1][a] = 2 * c - one[1][a], 2 * c - one[0][a]
            found['leaf_bbox'] = {'fillet': one, 'fillet_m': two}
        return found

    def test_a_result_equal_to_the_expectation_has_no_problems(self):
        for rid in ('A11a', 'A12c', 'A20b', 'A21b', 'A22a', 'A25b'):
            problems, _ = self.rt['asm2_problems'](self.shared[rid], self.found_like(rid))
            self.assertEqual(problems, [], rid)

    def test_wrong_solids_bbox_origin_and_matrix_are_named(self):
        found = self.found_like('A11a')
        found['solids'] = 3
        found['bbox'][1][0] += 0.02
        found['instances']['block2']['t'][1] = 1.0
        found['instances']['block2']['R'][0][0] = 1.0
        problems, _ = self.rt['asm2_problems'](self.shared['A11a'], found)
        text = ' | '.join(problems)
        for part in ('3 solids, expected 2', 'bbox maxX', 'instance block2 at', 'instance block2 matrix'):
            self.assertIn(part, text)

    def test_the_twin_tolerance_and_unscored_matrices_are_honoured(self):
        found = self.found_like('A19b')
        found['bbox'][1][0] += 0.05                       # inside A19b's 0.1 mm
        found['instances']['pin']['R'] = [[1, 0, 0], [0, 1, 0], [0, 0, 1]]     # pin: R_scored false
        found['joints'] = [dict(type='Ball', suppressed=False, limits={})]
        problems, _ = self.rt['asm2_problems'](self.shared['A19b'], found)
        self.assertEqual(problems, [])
        found = self.found_like('A20a')                   # score_R false: a rotated copy is fine
        found['instances']['fillet_m']['R'] = [[1, 0, 0], [0, 1, 0], [0, 0, 1]]
        self.assertEqual(self.rt['asm2_problems'](self.shared['A20a'], found)[0], [])

    def test_score_t_false_skips_the_origin_but_not_the_bbox(self):
        found = self.found_like('A20a')
        found['instances']['fillet_m']['t'] = [0.0, 0.0, 0.0]
        self.assertEqual(self.rt['asm2_problems'](self.shared['A20a'], found)[0], [])
        found['bbox'][1][0] = 40.0
        self.assertTrue(any('bbox' in p for p in self.rt['asm2_problems'](self.shared['A20a'], found)[0]))

    def test_probes_and_free_motion_are_compared(self):
        found = self.found_like('A20a')
        found['probes'][2] = False
        problems, _ = self.rt['asm2_problems'](self.shared['A20a'], found)
        self.assertTrue(any('probe' in p for p in problems))
        found = self.found_like('A15a')
        found['free']['block'] = dict(rot=['Z', 'X'], trans=[])
        problems, _ = self.rt['asm2_problems'](self.shared['A15a'], found)
        self.assertTrue(any('block free rotations' in p for p in problems))
        found = self.found_like('A14a')
        found['joints'] = [dict(type='Fixed', suppressed=False, limits={})]
        found['free']['block2'] = dict(rot=[], trans=[])   # measured and fixed: fine
        self.assertEqual(self.rt['asm2_problems'](self.shared['A14a'], found)[0], [])
        found['free']['block2'] = dict(rot=[], trans=['X'])
        self.assertTrue(self.rt['asm2_problems'](self.shared['A14a'], found)[0])

    def test_limits_are_compared_where_freecad_stores_them_and_skipped_elsewhere(self):
        found = self.found_like('A15a')
        found['joints'] = [dict(type='Revolute', suppressed=False, limits={'rotation_deg': [-45.0, 90.0]})]
        self.assertEqual(self.rt['asm2_problems'](self.shared['A15a'], found), ([], []))
        found['joints'][0]['limits'] = {'rotation_deg': [-45.0, 80.0]}
        self.assertTrue(any('rotation_deg limit' in p for p in self.rt['asm2_problems'](self.shared['A15a'], found)[0]))
        found = self.found_like('A18b')
        found['joints'] = [dict(type='Distance', suppressed=False, limits={})]
        problems, skipped = self.rt['asm2_problems'](self.shared['A18b'], found)
        self.assertEqual(problems, [])
        self.assertEqual(len(skipped), 3)
        found = self.found_like('A19c')
        found['joints'] = [dict(type='Ball', suppressed=False, limits={})]
        problems, skipped = self.rt['asm2_problems'](self.shared['A19c'], found)
        self.assertEqual((problems, len(skipped)), ([], 1))
        self.assertIn('cone_half_angle_deg', skipped[0])

    def test_a_suppressed_mate_must_be_suppressed_in_the_file(self):
        found = self.found_like('A25d')
        found['joints'] = [dict(type='Distance', suppressed=False, limits={})]
        self.assertTrue(any('not suppressed' in p for p in self.rt['asm2_problems'](self.shared['A25d'], found)[0]))
        found['joints'][0]['suppressed'] = True
        self.assertEqual(self.rt['asm2_problems'](self.shared['A25d'], found)[0], [])

    # -- the review round: part ids, grounding, file links, levels, patterns, mirror planes, mate suppression
    def test_every_twin_equal_to_its_expectation_has_no_problems(self):
        for rid in sorted(self.shared):
            problems, _ = self.rt['asm2_problems'](self.shared[rid], self.found_like(rid))
            self.assertEqual(problems, [], rid)

    def test_wrong_part_grounding_and_file_link_flags_are_named(self):
        found = self.found_like('A23b')
        found['instances']['pin']['part'] = 'P02a'
        found['instances']['block']['grounded'] = False
        found['instances']['pin']['external'] = True
        problems = ' | '.join(self.rt['asm2_problems'](self.shared['A23b'], found)[0])
        for part in ('instance pin is part P02a, expected P16a', 'instance block grounded=False, expected True', 'instance pin links a file'):
            self.assertIn(part, problems)

    def test_a_broken_link_is_told_from_a_kept_one(self):
        found = self.found_like('A23b')
        self.assertEqual(found['external_refs'], ['P01a'])
        found['external_refs'] = ['P01a', 'P16a']       # the link of the pin was not broken
        self.assertTrue(any('file links to' in p for p in self.rt['asm2_problems'](self.shared['A23b'], found)[0]))
        found['external_refs'] = []
        self.assertTrue(any('file links to' in p for p in self.rt['asm2_problems'](self.shared['A23b'], found)[0]))

    def test_levels_are_compared(self):
        found = self.found_like('A13a')
        found['levels'] = 2
        self.assertTrue(any('assembly levels' in p for p in self.rt['asm2_problems'](self.shared['A13a'], found)[0]))

    def test_patterns_are_compared_by_kind_count_spacing_and_step(self):
        for rid, tweak, text in (('A21a', lambda p: p.update(count=2), 'pattern has 2 instances'),
                                 ('A21a', lambda p: p.update(spacing_mm=41.0), 'pattern spacing'),
                                 ('A21c', lambda p: p.update(direction=[1.0, 0.0, 0.0]), 'pattern direction'),
                                 ('A22a', lambda p: p.update(step_deg=90.0), 'pattern step'),
                                 ('A22a', lambda p: p.update(kind='linear'), 'pattern is linear')):
            found = self.found_like(rid)
            tweak(found['pattern'])
            self.assertTrue(any(text in p for p in self.rt['asm2_problems'](self.shared[rid], found)[0]), rid + ' ' + text)
        found = self.found_like('A21a')
        found['pattern'] = None
        self.assertTrue(any('no pattern copies' in p for p in self.rt['asm2_problems'](self.shared['A21a'], found)[0]))

    def test_the_pattern_reader_sees_linear_and_circular_copies(self):
        pat = self.rt['asm2_pattern']
        eye = [[1, 0, 0], [0, 1, 0], [0, 0, 1]]
        lin = pat([dict(t=[k * 40.0, 0, 0], R=eye) for k in range(3)], 'Z')
        self.assertEqual((lin['kind'], lin['count'], round(lin['spacing_mm'], 6), lin['direction']), ('linear', 3, 40.0, [1.0, 0.0, 0.0]))
        uneven = pat([dict(t=[0, 0, 0], R=eye), dict(t=[40.0, 0, 0], R=eye), dict(t=[90.0, 0, 0], R=eye)], 'Z')
        self.assertEqual(uneven['kind'], 'irregular')
        circ = pat([dict(t=[40.0, 0, 0], R=eye), dict(t=[-40.0, 1e-13, 0], R=[[-1, 0, 0], [0, -1, 0], [0, 0, 1]])], 'Z')
        self.assertEqual((circ['kind'], round(circ['step_deg'], 6)), ('circular', 180.0))
        off = pat([dict(t=[40.0, 0, 0], R=eye), dict(t=[-30.0, 0, 0], R=[[-1, 0, 0], [0, -1, 0], [0, 0, 1]])], 'Z')
        self.assertEqual(off['kind'], 'irregular')       # turned, but not about the origin

    def test_a_mirror_twin_needs_two_instances_that_are_reflections(self):
        found = self.found_like('A20a')
        found['leaf_bbox']['fillet_m'][1][0] += 1.0
        self.assertTrue(any('not mirror images' in p for p in self.rt['asm2_problems'](self.shared['A20a'], found)[0]))
        found = self.found_like('A20b')
        found['leaf_bbox'] = {'fillet': ([0, 0, 0], [1, 1, 1])}
        self.assertTrue(any('has 1 instances' in p for p in self.rt['asm2_problems'](self.shared['A20b'], found)[0]))

    def test_a_mate_suppressed_false_means_no_suppressed_joint(self):
        found = self.found_like('A25a')
        found['joints'] = [dict(type='Distance', suppressed=True, limits={})]
        self.assertTrue(any('suppresses none' in p for p in self.rt['asm2_problems'](self.shared['A25a'], found)[0]))
        found['joints'][0]['suppressed'] = False
        self.assertEqual(self.rt['asm2_problems'](self.shared['A25a'], found)[0], [])

    def test_the_spec_agrees_with_expect_on_part_and_grounding(self):
        """The recipe text and the answer key must say the same about which part every instance is and what is grounded."""
        spec = json.loads((ROOT / 'spec' / 'recipes' / 'freecad-asm.json').read_text(encoding='utf-8'))['recipes']
        for row in spec:
            if not row['scripted']:
                continue
            got = {}
            subs = {}
            for op in row['ops']:
                if 'subassembly' in op:
                    d = op['subassembly']
                    subs[(d['in'] + '/' if d.get('in') else '') + d['name']] = bool(d.get('grounded'))
            ins = [op['insert'] for op in row['ops'] if 'insert' in op]
            for i in ins:
                if i.get('sub_instance'):
                    continue
                path = (i['in'] + '/' if i.get('in') else '') + i['name']
                chain = [] if not i.get('in') else [subs[i['in'].rsplit('/', k)[0]] for k in range(i['in'].count('/') + 1)]
                got[path] = ('%s-mirrored' % i['recipe'] if i.get('mirror_part') else i.get('part_id', i['recipe']), bool(i.get('grounded')) and all(chain))
            for m in (op['mirror'] for op in row['ops'] if 'mirror' in op):
                got[m['name']] = (got[m['component']][0], False)
            want = {i['path']: (i['part'], bool(i['grounded'])) for i in row['asm_expect']['instances']}
            # copies of a subassembly (second instance, pattern copies) are not in the spec's inserts: compare the originals only; grounded in the top = the part and every subassembly above it
            for path, value in got.items():
                self.assertEqual(want.get(path), value, '%s %s' % (row['id'], path))

    def test_the_check_script_knows_every_joint_kind_the_runtime_does(self):
        import ast
        tree = ast.parse((ROOT / 'ci' / 'freecad_asm_v2_check.py').read_text(encoding='utf-8'))
        kind = next(ast.literal_eval(n.value) for n in tree.body if isinstance(n, ast.Assign) and getattr(n.targets[0], 'id', '') == 'KIND')
        self.assertEqual(kind['rigid'], 'Fixed')
        for name, ftype in self.rt['ASM2_JOINT'].items():
            if name != 'planar':
                self.assertEqual(kind[name], ftype)
        self.assertEqual(kind['planar'], self.rt['ASM2_JOINT']['planar'])
        for rid, exp in self.shared.items():
            if exp.get('joint'):
                self.assertIn(exp['joint'], kind, rid)
                self.assertIn(exp['joint'], self.rt['ASM2_JOINT'], rid)


class DetailViewSettleTests(unittest.TestCase):
    """D01e crashed FreeCAD 1.1.4 (SIGSEGV, intermittent) when a document with a detail view was closed while TechDraw's
    worker thread was still cutting the detail; the builder now lets the views settle first."""

    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    def test_a_document_without_a_detail_view_is_left_alone(self):
        doc = mock.MagicMock()
        doc.Objects = [mock.MagicMock(TypeId='TechDraw::DrawViewPart', State=['Touched'])]
        self.rt['settle_techdraw'](doc)
        doc.recompute.assert_not_called()

    def test_a_detail_view_is_recomputed_until_nothing_is_touched(self):
        detail = mock.MagicMock(TypeId='TechDraw::DrawViewDetail')
        states = [['Touched'], ['Touched'], []]
        type(detail).State = mock.PropertyMock(side_effect=lambda: states.pop(0) if states else [])
        doc = mock.MagicMock()
        doc.Objects = [detail]
        with mock.patch.dict(self.rt, {'time': mock.MagicMock(monotonic=mock.Mock(side_effect=iter(range(0, 1000))), sleep=lambda s: None)}):
            self.rt['settle_techdraw'](doc, seconds=500)
        self.assertGreaterEqual(doc.recompute.call_count, 1)

    def test_every_drawing_document_settles_before_it_is_saved_read_or_closed(self):
        import re
        source = pathlib.Path(__file__).resolve().parents[1].joinpath('gen', 'freecad_runtime.py').read_text(encoding='utf-8')
        body = source[source.index('def build_drawing_design'):source.index('def check_dxf')]
        self.assertLess(body.index('settle_techdraw(doc)'), body.index('doc.saveAs'))
        self.assertLess(body.index('settle_techdraw(doc)', body.index('finally:')), body.index('app.closeDocument(doc.Name)', body.index('finally:')))
        read = source[source.index('def read_back_document'):source.index('# -- the PDF of a sheet')]
        self.assertEqual(len(re.findall('settle_techdraw', read)), 2)


class AsmV2BuildFlowTests(unittest.TestCase):
    """build_asm2_design and external_body on stand-ins (no FreeCAD): preferences, backups, failures, stale sources."""

    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    class Params:
        def __init__(self, value):
            self.value, self.log = value, []

        def GetBool(self, key, default):
            return self.value if self.value is not None else default

        def SetBool(self, key, value):
            self.log.append(value)
            self.value = value

    class App:
        def __init__(self, params, out):
            self.params, self.out, self.closed, self.docs = params, out, [], {}

        def ParamGet(self, path):
            return self.params

        def newDocument(self, name):
            doc = mock.MagicMock()
            doc.Name = name
            doc.saveAs.side_effect = lambda p: pathlib.Path(p).write_text('x')
            return doc

        def closeDocument(self, name):
            self.closed.append(name)

        def listDocuments(self):
            return self.docs

    def run_design(self, out, params, fail_in=None, builder=None):
        rt = self.rt
        app = self.App(params, out)
        b = builder or mock.MagicMock()
        b.extra_docs, b.pending_edits, b.written, b.notes, b.joint_log = [], [], [], [], []
        b.step_shapes = [mock.MagicMock()]
        b.verify_asm2.return_value = dict(skipped=[])
        if fail_in == 'run':
            def boom(ops):
                b.extra_docs.append(mock.MagicMock(Name='src'))
                (out / 'half.FCBak').write_text('x')
                raise RuntimeError('boom')
            b.run.side_effect = boom
        if fail_in == 'verify':
            b.verify_asm2.side_effect = RuntimeError('mismatch')
        old = {k: rt[k] for k in ('make_builder', 'set_neutral_properties', 'clean_fcstd', 'clean_step')}
        rt['make_builder'] = lambda *a: b
        rt['set_neutral_properties'] = lambda d: None
        rt['clean_fcstd'] = lambda p: None
        rt['clean_step'] = lambda p: None
        part = mock.MagicMock()
        part.makeCompound.return_value.exportStep.side_effect = lambda p: pathlib.Path(p).write_text('s')
        recipe = dict(id='A99a', ops=[], asm_expect={})
        try:
            return app, b, rt['build_asm2_design'](app, recipe, out, None, part, None, None)
        finally:
            rt.update(old)

    def test_the_backup_preference_is_restored_and_only_new_backups_are_deleted(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            (out / 'mine.FCBak').write_text('keep')
            params = self.Params(True)
            self.run_design(out, params)
            self.assertEqual(params.log, [False, True])
            self.assertTrue((out / 'mine.FCBak').exists())
            params = self.Params(False)
            with self.assertRaises(RuntimeError):
                self.run_design(out, params, fail_in='run')
            self.assertEqual(params.log, [False, False])         # restored to what it was, also on failure
            self.assertTrue((out / 'mine.FCBak').exists())
            self.assertFalse((out / 'half.FCBak').exists())

    def test_a_failed_build_leaves_no_half_built_files_and_closes_its_sources(self):
        for stage in ('run', 'verify'):
            with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
                out = pathlib.Path(d)
                b = mock.MagicMock()
                with self.assertRaises(RuntimeError):
                    app, _, _ = self.run_design(out, self.Params(True), fail_in=stage, builder=b)
                self.assertFalse((out / 'A99a.FCStd').exists(), stage)
                self.assertFalse((out / 'A99a.step').exists(), stage)

    def test_the_sources_of_a_failed_build_are_closed(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            apps = []
            orig = self.App.__init__
            def keep(app, *a):
                orig(app, *a)
                apps.append(app)
            with mock.patch.object(self.App, '__init__', keep), self.assertRaises(RuntimeError):
                self.run_design(out, self.Params(True), fail_in='run')
            self.assertIn('src', apps[0].closed)

    def test_a_good_build_keeps_its_files(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            _, _, result = self.run_design(out, self.Params(True))
            self.assertEqual(result[:2], ('A99a.FCStd', 'A99a.step'))
            self.assertTrue((out / 'A99a.FCStd').exists() and (out / 'A99a.step').exists())

    def external(self, out, listed=None):
        rt = self.rt
        written = []
        doc = mock.MagicMock()
        doc.FileName = str(out / 'P01a.FCStd')
        doc.Objects = [mock.MagicMock(TypeId='PartDesign::Body')]
        app = mock.MagicMock()
        app.listDocuments.return_value = listed or {}
        b = rt['Build'].__new__(rt['Build'])
        b.App, b.extra_docs, b.written = app, [], written

        def write(rid, path, ins):
            pathlib.Path(path).write_text('fresh')
            return doc
        b.write_source_part = write
        return b, doc, app

    def test_a_stale_source_file_is_never_linked(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            (out / 'P01a.FCStd').write_text('stale, from an older builder')
            b, doc, app = self.external(out)
            self.rt['CURRENT_OUT'] = out
            try:
                body, _ = b.external_body(dict(recipe='P01a', external='P01a.FCStd'))
            finally:
                self.rt['CURRENT_OUT'] = None
            self.assertEqual((out / 'P01a.FCStd').read_text(), 'fresh')
            self.assertEqual(b.extra_docs, [doc])
            app.openDocument.assert_not_called()

    def test_a_document_someone_else_has_open_is_neither_reused_nor_closed(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            other = mock.MagicMock(FileName=str(out / 'P01a.FCStd'))
            b, doc, app = self.external(out, listed={'P01a': other})
            self.rt['CURRENT_OUT'], self.rt['STARTUP_DOCS'] = out, {'P01a'}
            try:
                with self.assertRaisesRegex(RuntimeError, 'already open'):
                    b.external_body(dict(recipe='P01a', external='P01a.FCStd'))
            finally:
                self.rt['CURRENT_OUT'], self.rt['STARTUP_DOCS'] = None, None
            self.assertEqual(b.extra_docs, [])
            app.closeDocument.assert_not_called()

    def test_a_link_target_an_earlier_design_left_open_is_ours_to_close_and_rewrite(self):
        # the run of 2026.11.24.2: A23a reopened its saved file, FreeCAD loaded P01a and P16a as link targets and left them
        # open, so A23b and A23c refused to write them again
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            (out / 'P01a.FCStd').write_text('from A23a')
            left = mock.MagicMock(FileName=str(out / 'P01a.FCStd'))
            b, doc, app = self.external(out, listed={'P01a': left, 'Unnamed': mock.MagicMock(FileName='')})
            self.rt['CURRENT_OUT'], self.rt['STARTUP_DOCS'] = out, {'Unnamed'}
            try:
                body, _ = b.external_body(dict(recipe='P01a', external='P01a.FCStd'))
            finally:
                self.rt['CURRENT_OUT'], self.rt['STARTUP_DOCS'] = None, None
            app.closeDocument.assert_called_once_with('P01a')
            self.assertEqual((out / 'P01a.FCStd').read_text(), 'fresh')
            self.assertEqual(b.extra_docs, [doc])

    def test_a_finished_design_closes_the_link_targets_it_loaded_and_only_those(self):
        with tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as d:
            out = pathlib.Path(d)
            app = self.App(self.Params(True), out)
            app.docs = {'Mine': object(), 'P01a': object(), 'P16a': object()}
            self.rt['STARTUP_DOCS'] = {'Mine'}
            try:
                self.rt['close_run_docs'](app)
            finally:
                self.rt['STARTUP_DOCS'] = None
            self.assertEqual(sorted(app.closed), ['P01a', 'P16a'])



WIN = {'home': 'C:\\Users\\alice', 'user': 'alice', 'windows': True}
POSIX = {'home': '/home/alice', 'user': 'alice', 'windows': False}
FAKE_DOC_XML = ('<?xml version="1.0"?>\n<Document SchemaVersion="4" FileName="C:\\Users\\alice\\OneDrive - Acme Ltd\\cad\\P01a.FCStd">\n'
                '<Properties Count="2">\n<Property name="FileName" type="App::PropertyString"><String value="C:\\Users\\alice\\OneDrive - Acme Ltd\\cad\\P01a.FCStd"/></Property>\n'
                '<Property name="Comment" type="App::PropertyString"><String value="made by alice"/></Property>\n</Properties>\n'
                '<Link file="C:\\Users\\alice\\Documents\\parts\\Base.FCStd" other="keep/this"/>\n</Document>\n')


def fake_fcstd(path, extra=None, xml=FAKE_DOC_XML):
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('Document.xml', xml)
        z.writestr('Body.Shape.brp', bytes(range(256)) * 4)
        for name, data in (extra or {}).items():
            z.writestr(name, data)


class PrivacyTests(unittest.TestCase):
    """The shared privacy block (builders/gen/privacy_runtime.py) as the FreeCAD builder embeds it."""

    @classmethod
    def setUpClass(cls):
        cls.rt = load_runtime()

    def tmp(self):
        d = tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR'))
        self.addCleanup(d.cleanup)
        return pathlib.Path(d.name)

    def test_the_block_is_the_shared_file_verbatim(self):
        text = (ROOT / 'gen' / 'privacy_runtime.py').read_text(encoding='utf-8').rstrip('\n')
        self.assertIn(text, emit_freecad.emit(core.load_specs())['builders/dist/freecad/build_freecad.py'])

    def test_text_scrub_names_the_home_folder_by_platform(self):
        scrub = self.rt['privacy_scrub_text']
        self.assertEqual(scrub('in C:\\Users\\alice\\x\\a.log', WIN), 'in %USERPROFILE%\\<path>')
        self.assertEqual(scrub('in c:/users/ALICE/x', WIN), 'in %USERPROFILE%\\<path>')
        self.assertEqual(scrub('{"p": "C:\\\\Users\\\\alice\\\\x"}', WIN), '{"p": "%USERPROFILE%\\<path>"}')
        self.assertEqual(scrub('at /home/alice/x/y', POSIX), 'at ~/<path>')
        self.assertEqual(scrub('at /Users/bob/x', POSIX), 'at ~/<path>')
        self.assertEqual(scrub('C:\\Users\\Public\\FixtureOut\\a', WIN), 'C:\\Users\\Public\\FixtureOut\\a')
        self.assertEqual(scrub('/Users/Shared/a', POSIX), '/Users/Shared/a')

    def test_text_scrub_hides_onedrive_company_folders_and_the_user_name(self):
        scrub = self.rt['privacy_scrub_text']
        out = scrub('C:\\Users\\alice\\OneDrive - Acme Ltd\\cad\\a', WIN)
        self.assertNotIn('OneDrive', out)
        self.assertNotIn('Acme', out)
        self.assertEqual(scrub('made by alice, an array', POSIX), 'made by user, an array')
        self.assertEqual(scrub('alice', {'home': '', 'user': '', 'windows': False}), 'alice')

    def test_scrub_bytes_keeps_utf16_and_untouched_bytes(self):
        scrub = self.rt['privacy_scrub_bytes']
        raw = 'C:\\Users\\alice\\a'.encode('utf-16')
        out = scrub(raw, WIN)
        self.assertEqual(out[:2], raw[:2])
        self.assertEqual(out[2:].decode('utf-16-le'), '%USERPROFILE%\\<path>')
        clean = b'\xff\x00 nothing here \xc3\xa9'
        self.assertIs(scrub(clean, WIN), clean)

    def test_fcstd_document_filename_becomes_a_bare_name_and_the_rest_is_kept(self):
        p = self.tmp() / 'a.FCStd'
        fake_fcstd(p, {'Extra.txt': 'path /home/alice/x/y here'})
        with zipfile.ZipFile(p) as z:
            before = {n: z.read(n) for n in z.namelist()}
        self.assertTrue(self.rt['privacy_clean_zip'](p, WIN, fcstd=True))
        with zipfile.ZipFile(p) as z:
            self.assertEqual(z.namelist(), list(before))
            after = {n: z.read(n) for n in z.namelist()}
        xml = after['Document.xml'].decode()
        self.assertIn('FileName="P01a.FCStd"', xml)
        self.assertIn('<String value="P01a.FCStd"/>', xml)
        self.assertIn('file="Base.FCStd"', xml)
        self.assertIn('other="keep/this"', xml)
        self.assertIn('made by user', xml)
        self.assertNotIn('alice', xml)
        self.assertNotIn('OneDrive', xml)
        self.assertEqual(after['Body.Shape.brp'], before['Body.Shape.brp'])      # untouched member: identical bytes
        self.assertEqual(self.rt['privacy_scan_file'](p, WIN)[0], set())

    def test_a_zip_with_nothing_to_scrub_is_not_rewritten(self):
        p = self.tmp() / 'a.FCStd'
        fake_fcstd(p, xml='<Document FileName="a.FCStd"/>')
        before = p.read_bytes()
        self.assertFalse(self.rt['privacy_clean_zip'](p, WIN, fcstd=True))
        self.assertEqual(p.read_bytes(), before)

    def test_scan_finds_a_path_in_every_hiding_place(self):
        scan = self.rt['privacy_scan_file']
        d = self.tmp()
        needle = b'C:\\Users\\alice\\OneDrive\\a'
        junk = bytes((i * 37) % 251 for i in range(3000))
        cases = {
            'raw.bin': junk + needle + junk,
            'zlib.bin': junk + zlib.compress(b'x' * 50 + needle + b'y' * 50) + junk,
            'utf16.bin': junk + needle.decode('latin-1').encode('utf-16-le') + junk,
            'utf16odd.bin': junk + b'.' + needle.decode('latin-1').encode('utf-16-le') + junk,
            'posix.bin': junk + b'/home/bob/proj/a' + junk,
        }
        co = zlib.compressobj(9, zlib.DEFLATED, -15)
        cases['rawdeflate.bin'] = junk + co.compress(b'q' * 40 + needle + b'q' * 40) + co.flush() + junk
        for name, data in cases.items():
            (d / name).write_bytes(data)
            self.assertTrue(scan(d / name, WIN)[0], name)
        fake_fcstd(d / 'member.zip', {'deep/a.txt': needle})
        self.assertTrue(scan(d / 'member.zip', WIN)[0])
        inner = io.BytesIO()
        with zipfile.ZipFile(inner, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('a.dxf', b'0\nSECTION ' + needle)
        with zipfile.ZipFile(d / 'nested.zip', 'w', zipfile.ZIP_STORED) as z:
            z.writestr('inner.zip', inner.getvalue())
        self.assertTrue(scan(d / 'nested.zip', WIN)[0])
        with zipfile.ZipFile(d / 'name.zip', 'w') as z:
            z.writestr('C:\\Users\\alice\\x.txt', b'1')
        self.assertTrue(scan(d / 'name.zip', WIN)[0])

    def test_scan_reports_kinds_only_and_leaves_clean_files_and_look_alikes_alone(self):
        d = self.tmp()
        (d / 'clean.step').write_text("ISO-10303-21;\nFILE_NAME('Fixture Builder','',(''),(''),'','','');\narray of C:\\Users\\Public\\x\n/Users/Shared/y\n")
        self.assertEqual(self.rt['privacy_scan_file'](d / 'clean.step', WIN), (set(), 0))
        (d / 'user.txt').write_text('Author: alice\n')
        kinds, _ = self.rt['privacy_scan_file'](d / 'user.txt', WIN)
        self.assertEqual(kinds, {'user-name'})
        self.assertEqual(self.rt['privacy_scan_file'](d / 'user.txt', {'home': '', 'user': 'al', 'windows': False})[0], set())

    def test_finish_fails_only_the_row_whose_file_still_holds_a_path(self):
        d = self.tmp()
        fake_fcstd(d / 'P01a.FCStd')
        (d / 'P01a.step').write_text("FILE_NAME('Fixture Builder');\n")
        fake_fcstd(d / 'P02a.FCStd', {'Hidden.bin': b'\0\1\2 C:\\Users\\alice\\Documents\\x \0'})
        (d / 'P02a.step').write_text("FILE_NAME('Fixture Builder');\n")
        (d / 'D01a.pdf').write_bytes(b'%PDF-1.4\n' + zlib.compress(b'BT (/home/alice/work/a.pdf) Tj ET' * 3))
        (d / 'D01a.FCStd').write_bytes(b'n')
        (d / 'notes.log').write_text('start C:\\Users\\alice\\x\n')
        results = [dict(id='P01a', status='ok', files=['P01a.FCStd', 'P01a.step'], error=''),
                   dict(id='P02a', status='ok', files=['P02a.FCStd', 'P02a.step'], error=''),
                   dict(id='D01a', status='ok', files=['D01a.FCStd', 'D01a.pdf'], error='')]
        failed = self.rt['privacy_finish'](d, results, WIN)
        self.assertEqual(failed, 2)
        self.assertEqual([r['status'] for r in results], ['ok', 'failed', 'failed'])
        self.assertEqual(results[1]['error'], 'a file still contains your user folder path; it was not kept')
        self.assertEqual(results[1]['files'], [])
        self.assertEqual(sorted(p.name for p in d.iterdir() if p.name.startswith(('P02a', 'D01a'))), [])
        self.assertTrue((d / 'P01a.FCStd').exists() and (d / 'P01a.step').exists())
        self.assertEqual((d / 'notes.log').read_text(), 'start %USERPROFILE%\\<path>\n')       # a stray log is scrubbed, not dropped
        self.assertNotIn('alice', (d / 'P01a.FCStd').read_bytes().decode('latin-1'))

    def test_finish_scrubs_the_text_files_it_keeps(self):
        d = self.tmp()
        results = [dict(id='P01a', status='failed', files=[], error='bad at /home/alice/x/f.py')]
        (d / 'results.json').write_text('[]\n')
        self.rt['privacy_finish'](d, results, POSIX)
        text = (d / 'results.json').read_text()
        self.assertIn('bad at ~/<path>', text)
        self.assertNotIn('alice', text)

    def test_output_folder_with_the_user_name_or_onedrive_is_refused(self):
        check = self.rt['privacy_check_output']
        safe = 'C:\\Users\\Public\\FixtureOut'
        for bad in ('C:\\Users\\alice\\Desktop\\out', 'D:\\work\\alice\\out', 'C:\\OneDrive - Acme\\out', 'E:\\Out\\onedrive'):
            with self.assertRaises(RuntimeError, msg=bad) as ctx:
                check(bad, WIN, safe)
            self.assertIn(safe, str(ctx.exception))
            self.assertNotIn('alice', str(ctx.exception))
        check(safe, WIN, safe)
        check('D:\\fixtures\\out', WIN, safe)
        # posix: the home folder is the safe default, so only what is below it counts
        check('/home/alice/FixtureBuilder/out', POSIX, '~/FixtureBuilder/out')
        for bad in ('/home/alice/OneDrive/out', '/Volumes/alice-ssd/out', '/home/alice/Library/CloudStorage/OneDrive-Acme/out'):
            with self.assertRaises(RuntimeError, msg=bad):
                check(bad, POSIX, '~/FixtureBuilder/out')

    def test_default_output_folder_is_the_public_folder_on_windows_and_unchanged_elsewhere(self):
        default = self.rt['privacy_default_parent']
        with mock.patch.dict(os.environ, {'PUBLIC': 'C:\\Users\\Public'}):
            self.assertEqual(str(default(WIN, pathlib.Path('x'))), str(pathlib.Path('C:\\Users\\Public') / 'FixtureOut'))
        self.assertEqual(default(POSIX, pathlib.Path('/home/alice/FixtureBuilder/out')), pathlib.Path('/home/alice/FixtureBuilder/out'))

    def test_main_refuses_to_start_in_a_folder_with_the_user_name_and_makes_nothing(self):
        rt = load_runtime()
        d = self.tmp()
        target = d / 'alice-onedrive'
        mods = {'FreeCAD': FakeFreeCAD(), 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}
        rt['main'].__globals__['privacy_identity'] = lambda: dict(POSIX, home='/nowhere')
        with mock.patch.dict(os.environ, {'FIXTURE_OUTPUT': str(target), 'FIXTURE_FILTER': 'P01a'}), \
                mock.patch.dict(sys.modules, mods), self.assertRaisesRegex(RuntimeError, 'FixtureBuilder'):
            rt['main']()
        self.assertFalse(target.exists())

    def test_main_scrubs_the_fcstd_and_drops_a_row_that_still_leaks(self):
        rt = load_runtime()
        d = self.tmp()
        mods = {'FreeCAD': FakeFreeCAD(), 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}

        def build_design(app, recipe, out, fc, part, sketcher, importer):
            fake_fcstd(out / (recipe['id'] + '.FCStd'), {'Leak.bin': b'\0 /home/alice/secret/' if recipe['id'] == 'P02a' else b'\0'})
            (out / (recipe['id'] + '.step')).write_text("FILE_NAME('Fixture Builder');\n")
            return recipe['id'] + '.FCStd', recipe['id'] + '.step', []
        rt['main'].__globals__['build_design'] = build_design
        rt['main'].__globals__['privacy_identity'] = lambda: dict(POSIX, home='/home/alice')
        with mock.patch.dict(os.environ, {'FIXTURE_OUTPUT': str(d / 'out'), 'FIXTURE_FILTER': 'P01a,P02a'}), mock.patch.dict(sys.modules, mods):
            rt['main']()
        folder = next((d / 'out').iterdir())
        rows = json.loads((folder / 'results.json').read_text())
        self.assertEqual([(r['id'], r['status']) for r in rows], [('P01a', 'ok'), ('P02a', 'failed')])
        self.assertEqual(rows[1]['error'], 'a file still contains your user folder path; it was not kept')
        with zipfile.ZipFile(folder / 'FreeCAD-1.1.4-20260928.zip') as z:
            names = sorted(n.split('/')[-1] for n in z.namelist())
            self.assertEqual(names, ['P01a.FCStd', 'P01a.step', 'results.json'])
            inner = io.BytesIO(z.read([n for n in z.namelist() if n.endswith('P01a.FCStd')][0]))
        with zipfile.ZipFile(inner) as z:
            xml = z.read('Document.xml').decode()
        self.assertIn('FileName="P01a.FCStd"', xml)
        self.assertNotIn('alice', xml)
        self.assertIn('P02a failed: a file still contains', (folder / 'run.log').read_text())

    # ---- coordinator review round: fail closed, sweep everything, names inside folders, short names, guard, exemptions, speed
    def test_a_file_that_cannot_be_unlinked_is_emptied_and_the_list_is_finished(self):
        d = self.tmp()
        for n in ('A.FCStd', 'B.FCStd', 'C.FCStd'):
            (d / n).write_bytes(b'\0 /home/alice/x/ \0')
        results = [dict(id=n[0] + '01a', status='ok', files=[n], error='') for n in ('A.FCStd', 'B.FCStd', 'C.FCStd')]
        real = pathlib.Path.unlink

        def locked(self, missing_ok=False):
            if self.name == 'B.FCStd':
                raise PermissionError('locked by a virus scanner')
            return real(self, missing_ok=missing_ok)
        with mock.patch.object(pathlib.Path, 'unlink', locked):
            self.assertEqual(self.rt['privacy_finish'](d, results, POSIX), 3)
        self.assertEqual((d / 'B.FCStd').stat().st_size, 0)           # truncated, not left in place
        self.assertFalse((d / 'A.FCStd').exists() or (d / 'C.FCStd').exists())
        self.assertTrue(all(r['status'] == 'failed' for r in results))

    def test_a_scan_error_fails_the_row_closed(self):
        d = self.tmp()
        (d / 'P01a.step').write_text("FILE_NAME('Fixture Builder');\n")
        (d / 'P02a.step').write_text("FILE_NAME('Fixture Builder');\n")
        results = [dict(id='P01a', status='ok', files=['P01a.step'], error=''), dict(id='P02a', status='ok', files=['P02a.step'], error='')]
        real = self.rt['privacy_scan_file']

        def boom(path, ident):
            if pathlib.Path(path).name == 'P01a.step':
                raise MemoryError('no memory')
            return real(path, ident)
        self.rt['privacy_finish'].__globals__['privacy_scan_file'] = boom
        try:
            self.rt['privacy_finish'](d, results, POSIX)
        finally:
            self.rt['privacy_finish'].__globals__['privacy_scan_file'] = real
        self.assertEqual([r['status'] for r in results], ['failed', 'ok'])
        self.assertFalse((d / 'P01a.step').exists())
        self.assertTrue((d / 'P02a.step').exists())

    def test_every_file_in_the_run_folder_is_swept_not_only_the_listed_ones(self):
        d = self.tmp()
        (d / 'sub').mkdir()
        (d / 'P01a.step').write_text("FILE_NAME('Fixture Builder');\n")
        (d / 'P01a.FCBak').write_bytes(b'\0\0/home/alice/secret/\0')
        (d / 'sub' / 'half.tmp').write_bytes('C:\\Users\\alice\\x'.encode('utf-16-le'))
        (d / 'sub' / 'fine.txt').write_text('nothing\n')
        (d / 'other.json').write_text('{"a": "/home/alice/x"}')
        (d / 'run.log').write_text('/home/alice/kept-out-of-the-zip\n')
        results = [dict(id='P01a', status='ok', files=['P01a.step'], error='')]
        self.rt['privacy_finish'](d, results, POSIX)
        self.assertFalse((d / 'P01a.FCBak').exists())
        self.assertFalse((d / 'sub' / 'half.tmp').exists())
        self.assertTrue((d / 'sub' / 'fine.txt').exists())
        self.assertEqual((d / 'other.json').read_text(), '{"a": "~/<path>"}')
        self.assertEqual(results[0]['status'], 'ok')
        self.assertTrue((d / 'run.log').exists())

    def test_logs_and_json_are_byte_scanned_after_the_scrub(self):
        d = self.tmp()
        # a path the regex scrub does not know how to rewrite (the user name inside a longer word with no separators)
        (d / 'x.log').write_bytes(b'ok line\n' + 'D:\\work\\alice\x00'.encode('latin-1') + b'\n')
        (d / 'y.txt').write_bytes(b'Mac /Users/alice\n')
        results = []
        (d / 'results.json').write_text('[]')
        self.rt['privacy_finish'](d, results, POSIX)
        for n in ('x.log', 'y.txt'):
            self.assertNotIn(b'alice', (d / n).read_bytes() if (d / n).exists() else b'')

    def test_the_user_name_inside_a_folder_name_is_scrubbed_and_refused_with_guards(self):
        scrub = self.rt['privacy_scrub_text']
        self.assertEqual(scrub('D:\\alice-work\\out\\a.log', WIN), 'D:\\user-folder\\out\\a.log')
        self.assertEqual(scrub('/Volumes/alice-ssd/out', POSIX), '/Volumes/user-folder/out')
        for ident in (dict(WIN, user='sam'), dict(POSIX, user='sam')):          # short names: whole words only
            self.assertEqual(scrub('D:\\crayon\\array\\x', ident), 'D:\\crayon\\array\\x')
        common = dict(POSIX, user='work')                                         # a common word is no name inside a folder name
        self.assertEqual(scrub('/srv/network/x', common), '/srv/network/x')
        check = self.rt['privacy_check_output']
        for bad in ('D:\\alice-work\\out', 'D:\\out-alice2023'):
            with self.assertRaises(RuntimeError, msg=bad):
                check(bad, WIN, 'C:\\Users\\Public\\FixtureOut')
        with self.assertRaises(RuntimeError):
            check('/Volumes/alice-ssd/out', POSIX, '~/x')
        check('D:\\crayon\\out', dict(WIN, user='sam'), 'x')
        check('/srv/network/out', common, 'x')

    def test_any_users_folder_is_scrubbed_including_8_3_short_names_and_a_sentence_end(self):
        scrub = self.rt['privacy_scrub_text']
        self.assertEqual(scrub('see C:\\Users\\JOSEPE~1\\AppData\\x', WIN), 'see %USERPROFILE%\\<path>')
        self.assertEqual(scrub('saved to C:\\Users\\bob.', WIN), 'saved to %USERPROFILE%\\<path>')
        self.assertEqual(scrub('saved to C:\\Users\\bob, then', WIN), 'saved to %USERPROFILE%\\<path>')
        self.assertEqual(scrub('"C:\\Users\\Carol Smith"', WIN), '"%USERPROFILE%\\<path>"')   # a quoted path is taken whole
        self.assertEqual(scrub('in /Users/bob.', POSIX), 'in ~/<path>')
        self.assertEqual(scrub('D:\\Users\\dave\\x', POSIX), '~/<path>')

    def test_public_and_shared_are_exempt_in_scan_and_refusal(self):
        d = self.tmp()
        (d / 'a.txt').write_text('C:\\Users\\Public\\FixtureOut\\x and C:\\Users\\Public. and /Users/Shared/y /Users/Shared\n')
        self.assertEqual(self.rt['privacy_scan_file'](d / 'a.txt', WIN)[0], set())
        self.assertEqual(self.rt['privacy_scrub_text']('C:\\Users\\Public.', WIN), 'C:\\Users\\Public.')
        check = self.rt['privacy_check_output']
        check('C:\\Users\\Public\\FixtureOut', dict(WIN, user='alice'), 'x')
        check('/Users/Shared/out', POSIX, 'x')
        self.assertEqual(self.rt['PRIVACY_EXEMPT_NAMES'], ('public', 'shared', 'default', 'all users'))

    def test_an_uncaught_error_prints_a_scrubbed_traceback_and_raises_a_scrubbed_error(self):
        guard = self.rt['privacy_guard']
        original = self.rt['privacy_identity']
        self.rt['privacy_guard'].__globals__['privacy_identity'] = lambda: dict(POSIX)

        def boom():
            raise ValueError('cannot open /home/alice/OneDrive - Acme/x.FCStd for alice')
        err = io.StringIO()
        try:
            with mock.patch.object(sys, 'stderr', err), self.assertRaises(ValueError) as ctx:
                guard(boom)
        finally:
            self.rt['privacy_guard'].__globals__['privacy_identity'] = original
        for text in (err.getvalue(), str(ctx.exception)):
            self.assertNotIn('alice', text)
            self.assertNotIn('Acme', text)
            self.assertNotIn('OneDrive', text)

    def test_main_reports_an_output_folder_that_cannot_be_made_without_the_path(self):
        rt = load_runtime()
        d = self.tmp()
        mods = {'FreeCAD': FakeFreeCAD(), 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}
        rt['main'].__globals__['privacy_identity'] = lambda: dict(POSIX, home='/home/alice')

        def nope(parent, base):
            raise PermissionError(13, 'Permission denied', str(parent))
        rt['main'].__globals__['new_output_folder'] = nope
        with mock.patch.dict(os.environ, {'FIXTURE_OUTPUT': str(d / 'o'), 'FIXTURE_FILTER': 'P01a'}), mock.patch.dict(sys.modules, mods), \
                mock.patch.object(sys, 'stderr', io.StringIO()), self.assertRaisesRegex(RuntimeError, 'Could not create the output folder'):
            rt['main']()

    def test_document_properties_that_hold_a_name_are_neutral_in_the_fcstd(self):
        p = self.tmp() / 'a.FCStd'
        xml = ('<Document><Properties Count="3">'
               '<Property name="CreatedBy" type="App::PropertyString"><String value="Alice Example"/></Property>'
               '<Property name="LastModifiedBy" type="App::PropertyString"><String value="alice@example"/></Property>'
               '<Property name="Company" type="App::PropertyString"><String value="Acme Ltd"/></Property>'
               '</Properties></Document>')
        fake_fcstd(p, xml=xml)
        self.rt['privacy_clean_zip'](p, WIN, fcstd=True)
        with zipfile.ZipFile(p) as z:
            text = z.read('Document.xml').decode()
        self.assertIn('name="CreatedBy" type="App::PropertyString"><String value="Fixture Builder"/>', text)
        self.assertIn('name="LastModifiedBy" type="App::PropertyString"><String value="Fixture Builder"/>', text)
        self.assertIn('name="Company" type="App::PropertyString"><String value=""/>', text)
        self.assertNotIn('Acme', text)
        self.assertNotIn('Alice', text)

    def test_generic_author_fields_in_xml_and_json_metadata_are_neutral(self):
        neutral = self.rt['privacy_neutral_properties']
        out = neutral('<Info><Author>Jane Doe</Author><Owner id="1">jdoe</Owner></Info> {"author": "Jane", "UserName": "jdoe"} a Author="Jane"')
        self.assertNotIn('Jane', out)
        self.assertNotIn('jdoe', out)
        self.assertIn('<Author>Fixture Builder</Author>', out)

    def test_utf16_at_an_odd_offset_inside_a_deflate_stream_is_found_and_drive_less_users_paths_too(self):
        d = self.tmp()
        scan = self.rt['privacy_scan_file']
        wide = '\\Users\\bob\\Documents\\x'.encode('utf-16-le')
        for name, payload in (('odd.bin', b'.' + wide), ('even.bin', wide), ('be.bin', '\\Users\\bob\\x'.encode('utf-16-be'))):
            blob = bytes((i * 37) % 251 for i in range(2000)) + payload + bytes(100)
            (d / ('zlib-' + name)).write_bytes(b'junk' + zlib.compress(blob))
            co = zlib.compressobj(9, zlib.DEFLATED, -15)
            (d / ('raw-' + name)).write_bytes(bytes(50) + co.compress(blob) + co.flush())
            with zipfile.ZipFile(d / ('zip-' + name + '.zip'), 'w', zipfile.ZIP_DEFLATED) as z:
                z.writestr('m.bin', blob)
            for prefix in ('zlib-', 'raw-', 'zip-'):
                path = d / (prefix + name + ('.zip' if prefix == 'zip-' else ''))
                self.assertTrue(scan(path, WIN)[0], path.name)
        for text in ('see \\Users\\bob\\x', 'see /Users/bob/x', 'D:/Users/bob/x'):
            (d / 't.txt').write_text(text)
            self.assertTrue(scan(d / 't.txt', WIN)[0], text)
        for text in ('\\Users\\Public\\x', '/Users/Shared/x', 'C:\\Users\\Default\\x', 'C:\\Users\\All Users\\x', 'C:\\Users\\Shared\\x'):
            (d / 't.txt').write_text(text)
            self.assertEqual(scan(d / 't.txt', WIN)[0], set(), text)
        self.assertEqual(self.rt['privacy_scrub_text']('see \\Users\\bob\\x', WIN), 'see %USERPROFILE%\\<path>')

    # ---- third review round: STEP header, non-latin names, caps are hits
    def test_step_header_keeps_only_the_bare_file_name_and_neutral_author_and_organisation(self):
        p = self.tmp() / 'P01a.step'
        p.write_text("HEADER;\nFILE_DESCRIPTION(('x'),'2;1');\nFILE_NAME('/home/alice/OneDrive/out/P01a.step','2026',('Alice Example'),('Acme Ltd'),'pp','FreeCAD','');\nENDSEC;\n")
        self.rt['clean_step'](p)
        text = p.read_text()
        self.assertIn("FILE_NAME('P01a.step','',('Fixture Builder'),('Fixture Builder'),'','','');", text)
        for word in ('alice', 'Alice', 'Acme', 'OneDrive'):
            self.assertNotIn(word, text)

    def test_non_latin_names_are_found_as_utf8_and_utf16_at_both_alignments_and_scrubbed(self):
        d = self.tmp()
        ident = {'home': '/home/Юрий', 'user': 'Юрий', 'windows': False}
        junk = bytes((i * 37) % 251 for i in range(1500))
        needle = '/home/Юрий/проект/a'
        cases = {'utf8': needle.encode('utf-8'), 'le': needle.encode('utf-16-le'), 'le-odd': b'.' + needle.encode('utf-16-le'),
                 'be': needle.encode('utf-16-be'), 'name-only': 'created by Юрий'.encode('utf-8')}
        for name, payload in cases.items():
            blob = junk + payload + junk
            (d / (name + '.bin')).write_bytes(blob)
            (d / (name + '.z')).write_bytes(b'xx' + zlib.compress(blob))
            for suffix in ('.bin', '.z'):
                self.assertTrue(self.rt['privacy_scan_file'](d / (name + suffix), ident)[0], name + suffix)
        self.assertEqual(self.rt['privacy_scrub_text'](needle, ident), '~/<path>')
        self.assertEqual(self.rt['privacy_scrub_bytes'](needle.encode('utf-8'), ident), '~/<path>'.encode('utf-8'))
        (d / 'clean.bin').write_bytes(junk + 'Юра'.encode('utf-8'))
        self.assertEqual(self.rt['privacy_scan_file'](d / 'clean.bin', ident)[0], set())

    def test_a_scan_cap_is_a_hit_never_clean(self):
        d = self.tmp()
        scan = self.rt['privacy_scan_file']
        (d / 'big.bin').write_bytes(os.urandom((64 << 20) + 1))      # binary, past the raw-hunt size
        self.assertIn('scan-cap', scan(d / 'big.bin', WIN)[0])
        (d / 'bomb.z').write_bytes(zlib.compress(bytes(80 << 20)))                                     # inflates past the read limit
        self.assertIn('scan-cap', scan(d / 'bomb.z', WIN)[0])
        data = b'x'
        for n in range(5):                                                                              # zips nested past the depth limit
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, 'w') as z:
                z.writestr('m.bin', data)
            data = buf.getvalue()
        (d / 'deep.zip').write_bytes(data)
        self.assertIn('scan-cap', scan(d / 'deep.zip', WIN)[0])
        (d / 'small.bin').write_bytes(bytes((i * 37) % 251 for i in range(100000)))
        self.assertEqual(scan(d / 'small.bin', WIN)[0], set())
        old = self.rt['PRIVACY_SECONDS']
        self.rt['PRIVACY_SECONDS'] = -1
        try:
            self.assertIn('scan-cap', scan(d / 'small.bin', WIN)[0])                                    # out of time
        finally:
            self.rt['PRIVACY_SECONDS'] = old
        results = [dict(id='P01a', status='ok', files=['big.bin'], error='')]
        self.rt['privacy_finish'](d, results, WIN)
        self.assertEqual(results[0]['status'], 'failed')
        self.assertFalse((d / 'big.bin').exists())

    def test_a_big_text_file_is_scanned_clean_in_bounded_time_and_a_big_binary_is_capped_fast(self):
        d = self.tmp()
        line = b"#12 = CARTESIAN_POINT('',(1.0,2.5,3.25));\n"
        (d / 'big.step').write_bytes(line * ((50 << 20) // len(line)))
        started = time.monotonic()
        self.assertEqual(self.rt['privacy_scan_file'](d / 'big.step', WIN)[0], set())
        self.assertLess(time.monotonic() - started, 60)
        (d / 'big.bin').write_bytes(os.urandom((64 << 20) + 1))
        started = time.monotonic()
        self.assertIn('scan-cap', self.rt['privacy_scan_file'](d / 'big.bin', WIN)[0])
        self.assertLess(time.monotonic() - started, 60)

    # ---- fourth review round: machine name, UNC, whole path tails, profile leaf, relocated roots, sweep in a finally
    def test_the_machine_name_is_a_guarded_word_and_unc_prefixes_are_scrubbed(self):
        ident = dict(WIN, host='WORKSTN-42')
        self.assertEqual(self.rt['privacy_scrub_text']('built on WORKSTN-42 today', ident), 'built on user today')
        self.assertEqual(self.rt['privacy_scrub_text']('x WORKSTN-420', ident), 'x WORKSTN-420')       # a word, not a prefix
        d = self.tmp()
        (d / 'h.txt').write_text('host: WORKSTN-42\n')
        self.assertEqual(self.rt['privacy_scan_file'](d / 'h.txt', ident)[0], {'host-name'})
        self.assertEqual(self.rt['privacy_scrub_text']('\\\\fileserver\\home\\bob\\proj\\a.txt', WIN), '\\\\<server>\\<share>\\<path>')
        self.assertEqual(self.rt['privacy_scrub_text']('{"p": "\\\\\\\\fileserver\\\\data\\\\x"}', WIN), '{"p": "\\\\<server>\\<share>\\<path>"}')
        (d / 'u.txt').write_text('\\\\fileserver\\data\\x')
        self.assertIn('unc', self.rt['privacy_scan_file'](d / 'u.txt', WIN)[0])
        for short in ('PC', 'localhost', 'home'):
            with mock.patch.dict(os.environ, {'COMPUTERNAME': short}):
                self.assertEqual(self.rt['privacy_identity']()['host'], '')

    def test_the_whole_path_below_a_user_folder_goes_and_a_name_with_a_space_leaves_nothing(self):
        scrub = self.rt['privacy_scrub_text']
        out = scrub('opened C:\\Users\\bob\\Dropbox (Acme Corp)\\Projects\\x.FCStd ok', WIN)
        self.assertEqual(out, 'opened %USERPROFILE%\\<path>')
        self.assertNotIn('Acme', out)
        smith = {'home': 'C:\\Users\\John Smith', 'user': 'jsmith', 'names': ['jsmith', 'John Smith'], 'windows': True}
        for text in ('C:\\Users\\John Smith\\x', '"C:\\Users\\John Smith"', '"C:\\Users\\Carol Smith"', 'C:/Users/John Smith/Documents/a'):
            self.assertNotIn('Smith', scrub(text, smith), text)
        self.assertNotIn('Smith', scrub('created by John Smith', smith))
        self.assertEqual(scrub('/home/alice/Dropbox (Acme)/x', POSIX), '~/<path>')
        self.assertEqual(scrub('"/home/alice/My Docs"', POSIX), '"~/<path>"')

    def test_the_profile_folder_leaf_and_relocated_roots_are_needles_too(self):
        d = self.tmp()
        ident = {'home': 'C:\\Users\\jsmith2', 'user': 'john', 'names': ['john', 'jsmith2'], 'windows': True,
                 'roots': ['D:\\Cloud\\OneDrive - Acme', 'E:\\Docs\\johnny']}
        (d / 'leaf.txt').write_text('profile jsmith2 here')
        self.assertIn('user-name', self.rt['privacy_scan_file'](d / 'leaf.txt', ident)[0])
        (d / 'root.txt').write_text('saved E:\\Docs\\johnny\\Part\\a.FCStd')
        self.assertIn('home', self.rt['privacy_scan_file'](d / 'root.txt', ident)[0])
        self.assertEqual(self.rt['privacy_scrub_text']('saved E:\\Docs\\johnny\\Part\\a.FCStd', ident), 'saved %USERPROFILE%\\<path>')
        self.assertNotIn('Acme', self.rt['privacy_scrub_text']('D:\\Cloud\\OneDrive - Acme\\CAD\\x', ident))
        self.assertEqual(self.rt['privacy_scrub_text']('profile jsmith2 here', ident), 'profile user here')
        env = {'USERPROFILE': 'C:\\Users\\jsmith2', 'OneDrive': 'D:\\Cloud\\OneDrive - Acme', 'COMPUTERNAME': 'WORKSTN-42'}
        with mock.patch.dict(os.environ, env), mock.patch.object(pathlib.Path, 'home', staticmethod(lambda: pathlib.PurePosixPath('/home/jsmith2'))):
            got = self.rt['privacy_identity']()
        self.assertIn('jsmith2', got['names'])
        self.assertIn('D:\\Cloud\\OneDrive - Acme', got['roots'])
        self.assertEqual(got['host'], 'WORKSTN-42')

    def test_a_crash_never_leaves_raw_files_behind(self):
        rt = load_runtime()
        d = self.tmp()
        mods = {'FreeCAD': FakeFreeCAD(), 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}

        def build_design(app, recipe, out, fc, part, sketcher, importer):
            (out / 'half.FCBak').write_bytes(b'\0 /home/alice/secret/ \0')
            (out / 'half.log').write_text('at /home/alice/x\n')
            raise SystemExit('stopped')
        rt['main'].__globals__['build_design'] = build_design
        rt['main'].__globals__['privacy_identity'] = lambda: dict(POSIX, home='/home/alice')
        with mock.patch.dict(os.environ, {'FIXTURE_OUTPUT': str(d / 'out'), 'FIXTURE_FILTER': 'P01a'}), mock.patch.dict(sys.modules, mods), \
                self.assertRaises(SystemExit):
            rt['main']()
        folder = next((d / 'out').iterdir())
        self.assertFalse((folder / 'half.FCBak').exists())
        self.assertEqual((folder / 'half.log').read_text(), 'at ~/<path>\n')

    # ---- review of #433: exemptions need a word end, the last segment, name word edges, UNC forms, zips with unreadable members
    def test_public_dot_name_is_somebodys_folder_but_a_sentence_end_after_public_is_not(self):
        scrub = self.rt['privacy_scrub_text']
        for name in ('Public', 'Shared', 'Default', 'All Users'):
            out = scrub('C:\\Users\\%s.bob\\Dropbox (Acme Corp)\\x' % name, WIN)
            self.assertNotIn('Acme', out, name)
        self.assertEqual(scrub('/Users/Shared.bob/Dropbox (Acme)/x', POSIX), '~/<path>')
        self.assertEqual(scrub('see C:\\Users\\Public. Then more', WIN), 'see C:\\Users\\Public. Then more')
        d = self.tmp()
        (d / 'a.txt').write_text('C:\\Users\\Public.bob\\x')
        self.assertIn('win-users', self.rt['privacy_scan_file'](d / 'a.txt', WIN)[0])
        (d / 'b.txt').write_text('C:\\Users\\Public. Then\n')
        self.assertEqual(self.rt['privacy_scan_file'](d / 'b.txt', WIN)[0], set())
        with self.assertRaises(RuntimeError):
            self.rt['privacy_check_output']('C:\\Users\\Public.alice\\out', WIN, 'x')
        self.rt['privacy_check_output']('C:\\Users\\Public\\FixtureOut', WIN, 'x')

    def test_the_last_path_segment_goes_whole_even_with_spaces(self):
        scrub = self.rt['privacy_scrub_text']
        for text, gone in (('C:\\Users\\bob\\Dropbox (Acme Corp). next', 'Acme'), ('open C:\\Users\\bob\\My Part.FCStd', 'Part'),
                           ('\\\\fs01\\eng\\acme project\\a b.step', 'b.step'), ('"C:\\Users\\bob\\My Part.FCStd" ok', 'Part'),
                           ('//fs01/eng/acme project/a b.step', 'b.step')):
            out = scrub(text, WIN)
            self.assertNotIn(gone, out, text)
        self.assertEqual(scrub('"C:\\Users\\bob\\My Part.FCStd" ok', WIN), '"%USERPROFILE%\\<path>" ok')     # a quote ends the path
        self.assertEqual(scrub('<a href="/home/alice/My Docs/x">', POSIX), '<a href="~/<path>">')

    def test_unc_forms_are_scrubbed_and_scanned(self):
        scrub = self.rt['privacy_scrub_text']
        d = self.tmp()
        for text in ('\\\\?\\UNC\\fs01\\eng\\a.step', '//fs01/eng/a.step', 'smb://fs01/eng/a.step', '\\\\fs01\\eng\\a.step'):
            out = scrub('x ' + text, WIN)
            self.assertEqual(out, 'x \\\\<server>\\<share>\\<path>', text)
            (d / 'u.txt').write_text('x ' + text)
            self.assertIn('unc', self.rt['privacy_scan_file'](d / 'u.txt', WIN)[0], text)
        self.assertEqual(scrub('see https://example.com/a/b', WIN), 'see https://example.com/a/b')

    def test_binary_noise_is_no_unc_server(self):
        # Seen on Fusion 2026.12 (Windows): a mesh stream held '//--/,,/' and an inflated preview PNG '//-0/-'; both failed the run.
        d = self.tmp()
        for blob in (b'\x01\x3f//--/,,/++/**/))', b'\x00\x00//-0/-\x00\x00', b'\x07\\\\--\\,,\x00'):
            (d / 'm.bin').write_bytes(blob)
            self.assertNotIn('unc', self.rt['privacy_scan_file'](d / 'm.bin', WIN)[0], blob)

    def test_a_binary_member_keeps_its_length_with_the_profile_folder_masked(self):
        # Seen on Fusion 2026.12 (Windows): OGS/DefaultScene/world, a binary display cache inside the .f3d, holds the path Fusion runs from
        # (C:/Users/<name>/AppData/Local/...) in UTF-16; the file was dropped. Only that path step is masked, same length, so the cache keeps its layout.
        d = self.tmp()
        cache = b'\x00\x01\x02' + 'C:/Users/alice/AppData/Local/x/y.dll'.encode('utf-16-le') + b'\xff' * 7
        with zipfile.ZipFile(d / 'p.f3d', 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('FusionAssetName[Active]/OGS.BlobFolder/OGS/DefaultScene/world', cache)
            z.writestr('other.bin', b'\x00\x09plain binary')
        self.assertTrue(self.rt['privacy_clean_zip'](d / 'p.f3d', WIN))
        with zipfile.ZipFile(d / 'p.f3d') as z:
            world = z.read('FusionAssetName[Active]/OGS.BlobFolder/OGS/DefaultScene/world')
            self.assertEqual(z.read('other.bin'), b'\x00\x09plain binary')
        self.assertEqual(len(world), len(cache))
        self.assertIn('C:/Public/xxxx/AppData'.encode('utf-16-le'), world)
        self.assertEqual(self.rt['privacy_scan_file'](d / 'p.f3d', WIN)[0], set())
        # a name outside a profile path is not touched here, so the scan still refuses the file (fail closed)
        stray = b'\x00\x01' + 'by alice today'.encode('utf-16-le') + b'\xff'
        self.assertEqual(self.rt['privacy_scrub_binary'](stray, WIN), stray)

    def test_a_name_of_four_or_more_characters_is_found_at_any_word_edge(self):
        d = self.tmp()
        scan = self.rt['privacy_scan_file']
        cases = {'start': b'alice created this', 'alone': b'x\nalice\ny', 'tab': b'a\talice\tb', 'bracket': b'["alice"]', 'end': b'made by alice',
                 'lenbyte': b'\x05alice\x00', 'only': b'alice', 'utf16': 'alice'.encode('utf-16-le'), 'utf16-start': 'alice here'.encode('utf-16-le'),
                 'utf16-odd': b'.' + 'alice'.encode('utf-16-le')}
        for name, data in cases.items():
            (d / (name + '.bin')).write_bytes(data)
            self.assertIn('user-name', scan(d / (name + '.bin'), WIN)[0], name)
        (d / 'no.bin').write_bytes(b'malice and alices and 1alice2')
        self.assertEqual(scan(d / 'no.bin', WIN)[0], set())
        (d / 'P01a.tmp').write_bytes(b'alice\x00partial export')
        results = []
        self.rt['privacy_finish'](d, results, WIN)
        self.assertFalse((d / 'P01a.tmp').exists())                      # a stray file of any extension is scanned, and removed on a hit

    def test_an_account_called_user_does_not_trip_the_scan_on_the_scrubs_own_token(self):
        for user in ('User', 'user', 'admin'):
            ident = dict(POSIX, user=user, names=[user])
            self.assertEqual(self.rt['privacy_names'](ident, host=False), [])
            d = self.tmp()
            (d / 'a.txt').write_text('built by user at ~/<path>\n')
            self.assertEqual(self.rt['privacy_scan_file'](d / 'a.txt', ident)[0], set())

    def test_legacy_code_pages_are_not_searched_and_utf8_is(self):
        variants = self.rt['_privacy_variants']('Zoé')
        self.assertIn('Zoé'.encode('utf-8'), variants)
        self.assertNotIn('Zoé'.encode('cp1252'), variants)

    def test_a_member_up_to_64_mb_is_scanned_and_a_bigger_one_is_a_cap(self):
        d = self.tmp()
        scan = self.rt['privacy_scan_file']
        self.assertEqual(self.rt['PRIVACY_RAW_MAX'], 64 << 20)
        (d / 'mid.bin').write_bytes(bytes((i * 7919 + (i >> 8)) & 255 for i in range(1 << 20)))
        self.assertEqual(scan(d / 'mid.bin', WIN)[0], set())
        (d / 'huge.bin').write_bytes(os.urandom((64 << 20) + 1))
        self.assertIn('scan-cap', scan(d / 'huge.bin', WIN)[0])
        self.rt['PRIVACY_SECONDS'] = -1
        try:
            self.assertIn('scan-cap', scan(d / 'mid.bin', WIN)[0])        # out of time is still a cap
        finally:
            self.rt['PRIVACY_SECONDS'] = 120

    def test_a_zip_with_an_unreadable_member_still_gets_its_readable_members_scrubbed(self):
        p = self.tmp() / 'a.f3d'
        with zipfile.ZipFile(p, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('a.dat', b'binary \0\1\2 payload ' * 20)
            z.writestr('Manifest.xml', '<Props><Author>Jane Doe</Author><P value="C:\\Users\\alice\\x"/></Props>')
        data = bytearray(p.read_bytes())
        for sig, off in ((b'PK\x03\x04', 8), (b'PK\x01\x02', 10)):          # the first member: a compression no Python reads
            at = data.find(sig)
            data[at + off:at + off + 2] = (99).to_bytes(2, 'little')
        p.write_bytes(bytes(data))
        with zipfile.ZipFile(p) as z:
            first = z.infolist()[0]
            packed = bytes(data[first.header_offset + 30 + len(first.filename):first.header_offset + 30 + len(first.filename) + first.compress_size])
        self.assertTrue(self.rt['privacy_clean_zip'](p, WIN))
        with zipfile.ZipFile(p) as z:
            self.assertEqual(z.namelist(), ['a.dat', 'Manifest.xml'])
            self.assertEqual(z.infolist()[0].compress_type, 99)
            text = z.read('Manifest.xml').decode()
            new_first = z.infolist()[0]
            after = p.read_bytes()[new_first.header_offset + 30 + len(new_first.filename):][:new_first.compress_size]
        self.assertEqual(after, packed)                                      # the unreadable member is byte for byte as it was
        self.assertNotIn('alice', text)
        self.assertNotIn('Jane', text)
        results = [dict(id='P01a', status='ok', files=['a.f3d'], error='')]
        self.rt['privacy_finish'](p.parent, results, WIN)
        self.assertEqual(results[0]['status'], 'ok')
        self.assertIn('privacy scan: 1 archive member(s)', results[0]['observations'][0])

    def test_a_run_folder_that_cannot_be_listed_fails_closed_with_a_message_and_no_zip(self):
        d = self.tmp()
        (d / 'a.step').write_text('x')

        def boom(self, pattern):
            raise PermissionError(13, 'denied')
        with mock.patch.object(pathlib.Path, 'rglob', boom), self.assertRaisesRegex(RuntimeError, 'could not be listed'):
            self.rt['privacy_finish'](d, [], WIN)
        rt = load_runtime()
        mods = {'FreeCAD': FakeFreeCAD(), 'Part': mock.MagicMock(), 'Sketcher': mock.MagicMock(), 'Import': mock.MagicMock()}
        rt['main'].__globals__['build_design'] = lambda app, recipe, out, fc, part, sketcher, importer: (_ for _ in ()).throw(RuntimeError('x'))
        with mock.patch.dict(os.environ, {'FIXTURE_OUTPUT': str(d / 'o'), 'FIXTURE_FILTER': 'P01a'}), mock.patch.dict(sys.modules, mods), \
                mock.patch.object(pathlib.Path, 'rglob', boom), mock.patch.object(sys, 'stderr', io.StringIO()), self.assertRaises(RuntimeError):
            rt['main']()
        self.assertEqual(list((d / 'o').rglob('*.zip')) if (d / 'o').exists() else [], [])

    def test_step_header_with_a_semicolon_in_a_string_is_cleaned_whole(self):
        p = self.tmp() / 'P01a.step'
        p.write_text("HEADER;\nFILE_NAME('C:\\Users\\alice\\a'');b.step','2026',('Alice '');)'),('Acme (x);'),'pp','FreeCAD','');\nENDSEC;\nDATA;\n")
        self.rt['clean_step'](p)
        text = p.read_text()
        self.assertEqual(text, "HEADER;\nFILE_NAME('P01a.step','',('Fixture Builder'),('Fixture Builder'),'','','');\nENDSEC;\nDATA;\n")


if __name__ == '__main__':
    unittest.main()

class CoverageEvidenceTest(unittest.TestCase):
    def test_capability_is_not_mock_execution(self):
        import coverage
        rows = coverage.mock_results('freecad', core.load_specs())
        self.assertEqual(len(rows), len(coverage.core.load_emitter('freecad').capability(core.load_specs())))
        # Execution moves P01a/P01b, P13a/P13b, P15a/P15b, P16a, P24a,
        # S01a/S01b, S16a/S16b/S16c, X07a and E02a out of the blanket gap.
        # P04a/b/c/f/g/h, P21a/c, X15b, S07a/b/c and S15a move to scripted
        # after analytic box-edge fillet recompute; S15b still needs Pocket recompute.
        by_id = {r['id']: r for r in rows}
        for rid in ('P04a', 'P04b', 'P04c', 'P04f', 'P04g', 'P04h',
                    'P21a', 'P21c', 'X15b', 'S07a', 'S07b', 'S07c', 'S15a'):
            self.assertEqual(by_id[rid]['status'], 'ok', by_id[rid])
        self.assertIn('PartDesign::Pocket', by_id['S15b']['error'])
        self.assertTrue(any(r['status'] == 'ok' for r in rows))
        self.assertTrue(all(r['error'] for r in rows if r['status'] == 'not_scripted'))
        with mock.patch.object(ff, 'record_source', side_effect=RuntimeError('recorder failed')):
            # coverage imports a fresh mock module; patch its loader boundary to
            # prove that a capability declaration cannot replace execution.
            with mock.patch.object(coverage.core, 'load_emitter', return_value=emit_freecad), \
                 mock.patch.object(coverage.importlib.util, 'module_from_spec', return_value=ff), \
                 mock.patch('importlib.machinery.SourceFileLoader.exec_module'):
                with self.assertRaisesRegex(RuntimeError, 'recorder failed'):
                    coverage.mock_results('freecad', core.load_specs())


class PdfSheetTextTest(unittest.TestCase):
    """D20a's diameter dimension printed as '?5': the sheet PDF wrote ASCII only. Helvetica in WinAnsiEncoding has the diameter sign."""

    def test_the_diameter_and_degree_signs_are_written_not_replaced(self):
        rt = load_runtime()
        pdf = rt['PdfSheet']()
        page = pdf.new_page(297, 210)
        pdf.text(page, 10, 10, 3.5, '\u00d85 (R2.5) 90\u00b0 \u2713')
        self.assertIn('(\\3305 \\(R2.5\\) 90\\260 ?) Tj', page['ops'][-1])
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, 'sheet.pdf')
            pdf.save(path)
            self.assertIn(b"/Encoding /WinAnsiEncoding", pathlib.Path(path).read_bytes())
