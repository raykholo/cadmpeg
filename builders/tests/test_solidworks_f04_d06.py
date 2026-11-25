"""F04a (F01a plus a simple through hole) and D06a (a five-line plate with a hole) on SolidWorks.

Both are built from operations the SolidWorks emitter already has (a sketch of lines or a centred rectangle, a blind extrude, a Hole
Wizard hole), so this file proves them rather than adding code. The spec the tests run is solidworks.json with F04 and D06 (and F01, which
F04 is based on) taken from the fusion and inventor specs and given app solidworks, for whichever of them the SolidWorks spec lacks.
Where the real SolidWorks spec already carries an entry, that entry is used unchanged, so the file keeps passing once the spec has them.

Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed. The mock is not a kernel: its geometry is expect.json's,
so the answers are also checked here against the area and volume worked out from the recipe's own operations.
"""
import copy
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

from builders.gen.core import iter_recipes, validate_spec
from builders.gen.emit_solidworks import _designs
from builders.mock.solidworks_com import Application, install_pywin32, prepare_topology
from builders.tests.test_solidworks import lint_vba, runtime
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_vba_lint import bare_references

ROOT = Path(__file__).resolve().parents[2]
SPEC = ROOT / 'builders/spec/recipes'
EXPECT = json.loads((ROOT / 'expect.json').read_text())['files']
IDS = ['F04a', 'D06a']


def load(app):
    return json.loads((SPEC / (app + '.json')).read_text())


def borrowed(donor, recipe_id, notes, only_a=True):
    recipe = copy.deepcopy(next(r for r in donor['recipes'] if r['id'] == recipe_id))
    recipe['app'] = 'solidworks'
    recipe['app_notes'] = notes
    recipe.pop('why_not', None)
    if only_a:
        recipe['variants'] = {'a': recipe['variants']['a']}
        recipe['expect'] = {'a': recipe['expect']['a']}
    for variant in recipe['variants'].values():
        variant.pop('scripted', None)
        variant.pop('why_not', None)
    return recipe


def make_spec(with_f01=True, only_a=True):
    """solidworks.json plus F04 and D06 (and F01 when with_f01, else F04 is based on P01a) wherever it lacks them."""
    spec = load('solidworks')
    have = {r['id'] for r in spec['recipes']}
    notes = next(r['app_notes'] for r in spec['recipes'] if r['id'] == 'P01')
    fusion, inventor = load('fusion'), load('inventor')
    if 'F04' not in have:
        if with_f01 and 'F01' not in have:
            spec['recipes'].append(borrowed(fusion, 'F01', notes, only_a))
        f04 = borrowed(fusion, 'F04', notes, only_a)
        if not with_f01 and 'F01' not in have:
            f04['base'] = 'P01a'
        spec['recipes'].append(f04)
    if 'D06' not in have:
        spec['recipes'].append(borrowed(inventor, 'D06', notes, only_a))
    return validate_spec(spec)


def the_designs(spec, ids):
    return {d['id']: d for d in iter_recipes(spec) if d['id'] in ids}


def plate_area():
    """D06a's profile by the shoelace formula, mm2."""
    points = [(0, 0), (60, 0), (60, 20), (40, 40), (0, 40)]
    return abs(sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(points, points[1:] + points[:1]))) / 2


class Base(unittest.TestCase):
    def setUp(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before tests')
        modules = patch.dict(sys.modules, install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)

    def build(self, spec, ids, geometry=None):
        scope, artifacts = runtime(spec)
        scope['DESIGNS'] = [d for d in scope['DESIGNS'] if d['id'] in ids]
        app = Application()
        prepare_topology(scope, app)
        if geometry:
            app.geometry = lambda: geometry
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
        return scope, artifacts, app, {r['id']: r for r in rows}, entries


class ExpectedResults(Base):
    """The answers the recipes carry, against the part worked out from the operations (independent of the mock)."""

    def test_expect_json_and_the_recipes_agree_and_match_the_operations(self):
        by_id = the_designs(make_spec(), IDS)
        self.assertEqual(sorted(by_id), sorted(IDS))
        f04, d06 = by_id['F04a'], by_id['D06a']
        self.assertAlmostEqual(20 * 30 * 10 - math.pi * 2.5 ** 2 * 10, f04['expect']['volume'], delta=0.01)
        self.assertEqual(f04['expect']['bbox'], [[-10, -15, 0], [10, 15, 10]])
        self.assertEqual(plate_area(), 2200)
        self.assertAlmostEqual(plate_area() * 10 - math.pi * 5 ** 2 * 10, d06['expect']['volume'], delta=0.01)
        self.assertEqual(d06['expect']['bbox'], [[0, 0, 0], [60, 40, 10]])
        for design in (f04, d06):
            with self.subTest(design=design['id']):
                self.assertEqual(design['expect']['volume'], EXPECT[design['id']]['volume'])
                self.assertEqual(design['expect']['bbox'], EXPECT[design['id']]['bbox'])
        self.assertEqual([o['type'] for o in f04['ops']], ['sketch', 'extrude', 'hole'])
        self.assertEqual([o['type'] for o in d06['ops']], ['sketch', 'extrude', 'hole'])
        self.assertEqual(f04['ops'][2]['at'], [0, 0, 10])
        self.assertEqual(d06['ops'][2]['at'], [20, 20, 10])
        self.assertLess(20 + 20, 80)  # (20, 20) is on the plate side of the slope line x + y = 80, so the hole is inside the profile
        self.assertTrue(f04['ops'][2]['through_all'] and d06['ops'][2]['through_all'])
        self.assertEqual((f04['ops'][2]['dia'], d06['ops'][2]['dia']), (5, 10))

    def test_the_base_of_f04_may_be_f01a_or_the_p01a_solidworks_already_builds(self):
        if any(r['id'] == 'F04' for r in load('solidworks')['recipes']):
            self.skipTest('the real SolidWorks spec carries F04 already; its own base is used')
        ops = lambda spec: the_designs(spec, ['F04a'])['F04a']['ops']
        # Whichever way the spec goes, F04a is the same plate with the same hole after it.
        self.assertEqual(ops(make_spec(with_f01=True)), ops(make_spec(with_f01=False)))
        self.assertEqual([o['type'] for o in ops(make_spec(with_f01=False))], ['sketch', 'extrude', 'hole'])
        f01 = the_designs(make_spec(with_f01=True), ['F01a', 'P01a'])
        self.assertEqual(f01['F01a']['ops'], f01['P01a']['ops'])
        self.assertEqual(f01['F01a']['expect'], f01['P01a']['expect'])

    def test_a_spec_without_the_base_fails_with_the_unknown_design_name(self):
        spec = load('solidworks')
        if any(r['id'] == 'F04' for r in spec['recipes']):
            self.skipTest('the real SolidWorks spec carries F04 already')
        spec['recipes'].append(borrowed(load('fusion'), 'F04', 'x'))
        with self.assertRaisesRegex(ValueError, 'unknown design: F01a'):
            validate_spec(spec)


class MockAndTwin(Base):
    def test_both_build_through_the_mock_and_save(self):
        _, _, app, rows, _ = self.build(make_spec(), IDS)
        for design_id in IDS:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['files'], [design_id + '.sldprt', design_id + '.step'])
        self.assertEqual([c[1] for c in app.calls if c[0] == 'SaveAs'], ['F04a.sldprt', 'F04a.step', 'D06a.sldprt', 'D06a.step'])

    def test_the_twin_call_sequence_f04a(self):
        _, _, app, rows, _ = self.build(make_spec(), ['F04a'])
        self.assertEqual(rows['F04a']['status'], 'ok')
        names = [c[0] for c in app.calls]
        # The rectangle 20 x 30 with its two dimensions, the 10 mm extrude, then the hole: nothing else changes the model.
        self.assertEqual([n for n in names if n in ('CreateCornerRectangle', 'CreateLine', 'FeatureExtrusion3', 'FeatureCut4', 'HoleWizard5')],
                         ['CreateCornerRectangle', 'FeatureExtrusion3', 'HoleWizard5'])
        self.assertEqual([c[1:] for c in app.calls if c[0] == 'DimensionValue'], [(0.02,), (0.03,)])
        self.assertAlmostEqual(next(c for c in app.calls if c[0] == 'FeatureExtrusion3')[6], 0.01)
        ray = next(c for c in app.calls if c[0] == 'SelectByRay')
        self.assertEqual(ray[1:4], (0.0, 0.0, 0.010001))
        self.assertEqual(ray[4:7], (0, 0, -1))
        hole = next(c for c in app.calls if c[0] == 'HoleWizard5')
        self.assertEqual(hole[1:6], (2, 8, 144, 'M5', 1))   # a simple hole, through all
        self.assertAlmostEqual(hole[6], 0.005)               # 5 mm diameter

    def test_the_twin_call_sequence_d06a(self):
        _, _, app, rows, _ = self.build(make_spec(), ['D06a'])
        self.assertEqual(rows['D06a']['status'], 'ok')
        lines = [c[1:] for c in app.calls if c[0] == 'CreateLine']
        self.assertEqual(len(lines), 5)
        start = (0, 0)
        for line, end in zip(lines, [(60, 0), (60, 20), (40, 40), (0, 40), (0, 0)]):
            self.assertEqual([round(v * 1000, 6) for v in line[:2]], list(start))
            self.assertEqual([round(v * 1000, 6) for v in line[3:5]], list(end))
            self.assertEqual((line[2], line[5]), (0.0, 0.0))
            start = end
        self.assertEqual(start, (0, 0))   # closed: the last line returns to the origin
        names = [c[0] for c in app.calls]
        self.assertEqual([n for n in names if n in ('FeatureExtrusion3', 'FeatureCut4', 'HoleWizard5')], ['FeatureExtrusion3', 'HoleWizard5'])
        self.assertEqual(names.count('AddDimension2'), 5)
        self.assertAlmostEqual(next(c for c in app.calls if c[0] == 'FeatureExtrusion3')[6], 0.01)
        self.assertEqual(next(c for c in app.calls if c[0] == 'SelectByRay')[1:4], (0.02, 0.02, 0.010001))
        hole = next(c for c in app.calls if c[0] == 'HoleWizard5')
        self.assertEqual(hole[1:6], (2, 8, 144, 'M5', 1))
        self.assertAlmostEqual(hole[6], 0.01)                # 10 mm diameter

    def test_the_measured_volume_is_logged_and_checked_against_expect(self):
        _, _, _, rows, entries = self.build(make_spec(), IDS)
        lines = [e['Err.Description'] for e in entries if e['step'] == 'volume']
        self.assertEqual(len(lines), 2, lines)
        for line, design_id in zip(lines, IDS):
            self.assertEqual(rows[design_id]['status'], 'ok')
            value = float(re.match(r'volume route=\S+ value=([\d.]+)', line).group(1))
            self.assertAlmostEqual(value, EXPECT[design_id]['volume'], delta=EXPECT[design_id]['volume'] * 1e-3)

    def test_a_wrong_volume_or_box_fails_the_part_naming_the_design(self):
        spec = make_spec()
        right = {d['id']: d['expect'] for d in the_designs(spec, IDS).values()}
        # F04a without the hole cut and D06a without its hole are the plate's volume; D06a one millimetre short in z is a wrong box.
        for design_id, change in (('F04a', dict(volume=6000.0)), ('D06a', dict(volume=22000.0)),
                                  ('D06a', dict(bbox=[[0, 0, 0], [60, 40, 9]]))):
            with self.subTest(design=design_id, wrong=sorted(change)):
                _, _, _, rows, _ = self.build(spec, [design_id], geometry=dict(right[design_id], **change))
                self.assertEqual(rows[design_id]['status'], 'failed', rows[design_id])
                self.assertTrue(rows[design_id]['error'].startswith(design_id + ': '), rows[design_id]['error'])
                self.assertEqual(rows[design_id]['files'], [])


class Macro(Base):
    def blocks(self, macro, spec, ids):
        """The macro's Build<N> procedure of each design, by the design's place in the spec."""
        order = [d['id'] for d in _designs(spec)]
        result = {}
        for design_id in ids:
            match = re.search(r'Private Sub Build%d\(\)\n(.*?)\nEnd Sub' % order.index(design_id), macro, re.S)
            self.assertIsNotNone(match, design_id)
            result[design_id] = match.group(1)
        return result

    def test_the_macro_lints_and_every_call_is_in_the_documented_api(self):
        _, artifacts = runtime(make_spec())
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        code = [l for l in macro.splitlines() if not l.strip().startswith("'")]
        self.assertEqual([l for l in code if re.search(r'ReDim \w+\(0 To -1\)', l)], [])

    def test_macro_and_twin_make_the_same_feature_calls(self):
        spec = make_spec()
        _, artifacts, app, rows, _ = self.build(spec, IDS)
        blocks = self.blocks(artifacts['builders/dist/solidworks/FixtureBuilder.bas'], spec, IDS)
        sessions = []
        for call in app.calls:   # one list of calls per design, split at each NewDocument
            if call[0] == 'NewDocument':
                sessions.append([])
            elif sessions:
                sessions[-1].append(call)
        self.assertEqual(len(sessions), 2)
        for design_id, calls in zip(IDS, sessions):
            with self.subTest(design=design_id):
                twin = [c for c in calls if c[0] in ('FeatureExtrusion3', 'HoleWizard5')]
                vba = re.findall(r'doc\.FeatureManager\.(FeatureExtrusion3|HoleWizard5)\((.*)\)', blocks[design_id])
                self.assertEqual([n for n, _ in vba], [c[0] for c in twin])
                for (name, text), call in zip(vba, twin):
                    got = [float(t) for t in re.findall(r'(?<![\w."])-?\d+(?:\.\d+)?(?:E-?\d+)?(?=#|,|\)|$)', text)]
                    want = [float(a) for a in call[1:] if isinstance(a, (int, float)) and not isinstance(a, bool)]
                    self.assertEqual(len(got), len(want), (name, text, call))
                    for g, w in zip(got, want):
                        self.assertAlmostEqual(g, w, places=9)
        self.assertEqual(blocks['F04a'].count('SketchManager.CreateCornerRectangle'), 1)
        self.assertEqual(blocks['D06a'].count('SketchManager.CreateLine'), 5)
        self.assertEqual(len(re.findall(r'^\s*(?:\d+\s+)?Dimension ', blocks['D06a'], re.M)), 5)
        self.assertRegex(blocks['F04a'], r'HolePosition support, Array\(0(?:\.0)?#, 0(?:\.0)?#, 0\.01#\), Array\(0, 0, 1\), False')
        self.assertRegex(blocks['D06a'], r'HolePosition support, Array\(0\.02#, 0\.02#, 0\.01#\), Array\(0, 0, 1\), False')

    def test_one_helper_makes_the_hole_arguments_for_both_front_ends(self):
        scope, artifacts = runtime(make_spec())
        self.assertIn('HoleWizard5(*hole_arguments(op))', artifacts['builders/dist/solidworks/build_solidworks.py'])
        for design in scope['DESIGNS']:
            if design['id'] in IDS:
                hole = next(o for o in design['ops'] if o['kind'] == 'hole')
                self.assertEqual(scope['hole_arguments'](hole)[:5], (2, 8, 144, 'M5', 1))


class Knobs(Base):
    """No new knob: the existing hole preflight answers for the shapes F04 and D06 do not use."""

    def test_the_hole_preflight_reasons_are_precise(self):
        scope, _ = runtime(make_spec())
        design = next(d for d in scope['DESIGNS'] if d['id'] == 'F04a')
        hole = next(i for i, o in enumerate(design['ops']) if o['kind'] == 'hole')
        scope['preflight'](design)
        for change, reason in ((dict(hole_type='tapered'), 'unsupported Hole Wizard subtype tapered'),
                               (dict(through_all=False), 'only blind and through-all end conditions'),
                               (dict(tip='cone'), 'unsupported drill tip')):
            with self.subTest(change=change):
                bad = copy.deepcopy(design)
                bad['ops'][hole].update(change)
                with self.assertRaisesRegex(scope['NotScripted'], 'hole: .*' + reason):
                    scope['preflight'](bad)
        bad = copy.deepcopy(design)
        del bad['ops'][hole]['on_face']
        with self.assertRaisesRegex(scope['NotScripted'], 'hole: requires explicit positions, planar support face, type and diameter'):
            scope['preflight'](bad)


class FullF04(Base):
    """F04 variants b (counterbore), c (blind 6 mm, flat tip) and e (blind, 118 degree tip) build by the same path as a, each checked against
    its own expect block; d (Extents To a face) is not in the SolidWorks spec because it has no SolidWorks route. Where the spec carries a
    variant d anyway it must say so precisely."""

    def test_variants_b_c_e_build_and_their_expect_is_checked(self):
        spec = make_spec(only_a=False)
        designs = the_designs(spec, ['F04a', 'F04b', 'F04c', 'F04d', 'F04e'])
        ids = [i for i in ['F04a', 'F04b', 'F04c', 'F04e'] if i in designs]
        self.assertEqual(ids, ['F04a', 'F04b', 'F04c', 'F04e'])
        _, _, app, rows, _ = self.build(spec, ids + (['F04d'] if 'F04d' in designs else []))
        for design_id in ids:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(designs[design_id]['expect']['volume'], EXPECT[design_id]['volume'])
                self.assertEqual(designs[design_id]['expect']['bbox'], EXPECT[design_id]['bbox'])
        if 'F04d' in designs:
            self.assertEqual(rows['F04d']['status'], 'not_scripted')
            self.assertIn('hole: only blind and through-all end conditions are implemented', rows['F04d']['error'])
        holes = [c for c in app.calls if c[0] == 'HoleWizard5']
        self.assertEqual(len(holes), len(ids))
        # a: simple through 5; b: counterbore 9 x 3 on the 5 mm hole; c and e: blind 6 mm; e's tip is the 118 degree one.
        a, b, c, e = holes
        self.assertEqual((a[1], a[5], a[6]), (2, 1, 0.005))                    # simple, through all, 5 mm
        self.assertEqual((b[1], b[5], b[6]), (0, 1, 0.005))                    # counterbore, through all
        self.assertAlmostEqual(b[9], 0.009)                                    # counterbore diameter 9 mm
        self.assertAlmostEqual(b[10], 0.003)                                   # counterbore depth 3 mm
        for blind in (c, e):
            self.assertEqual((blind[1], blind[5]), (2, 0))                     # simple, blind
            self.assertAlmostEqual(blind[7], 0.006)                            # 6 mm deep
        self.assertAlmostEqual(c[10], math.pi)                                 # flat tip
        self.assertAlmostEqual(e[10], math.radians(118))                       # Drill Point Angle 118

    def test_a_wrong_volume_fails_each_variant(self):
        spec = make_spec(only_a=False)
        designs = the_designs(spec, ['F04b', 'F04c', 'F04e'])
        for design_id, design in designs.items():
            with self.subTest(design=design_id):
                _, _, _, rows, _ = self.build(spec, [design_id], geometry=dict(design['expect'], volume=design['expect']['volume'] + 50))
                self.assertEqual(rows[design_id]['status'], 'failed', rows[design_id])
                self.assertIn('volume', rows[design_id]['error'])


if __name__ == '__main__':
    unittest.main()
