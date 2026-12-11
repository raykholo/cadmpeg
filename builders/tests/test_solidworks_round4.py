"""Round 4: sheet metal, expect.json result checks and the round-3 field fixes.

Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed.
The recording mock checks dispatch signatures, enums, selection marks and call
order. It is not a kernel: its geometry is expect.json's (a correct result)
unless a test injects a wrong one.
"""
import json
import math
import os
from pathlib import Path
import sys
import tempfile
import unittest

from builders.gen import emit_solidworks as emitter
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, validate_call
from builders.tests.test_solidworks import runtime, source_spec, lint_vba, GeneratedSolidWorksTests
from builders.tests.test_solidworks_api import validate_vba_dispatch

NEW = ('S01a S01b S02a S02b S02c S02d S02e S02f S02g S02h S04a S04b S04f S04g '
       'S06a S06b S06c S06d S07a S07b S07c S13a S13b S13c S13d').split()
STILL_NOT = {
    'S02i': 'bend-transition member', 'S04c': 'SolidWorks has no Double hem type',
    'S04d': 'hem teardrop', 'S04e': 'hem rolled',
}


class Round4Base(GeneratedSolidWorksTests):
    def setUp(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before tests')
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = self.fresh_runtime()
        self.designs = list(self.scope['DESIGNS'])

    def build(self, ids, revision='26.5.0', geometry=None, setup=None, **flags):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        # Round 11 gave P04d/e probe candidates; the older tests are about the first (legacy) route, so P04d/e run it alone unless
        # a test sets probe_variable_fillet (test_solidworks_round11_fillet.py).
        original = self.scope['probe_candidates']
        probing = getattr(self, 'probe_variable_fillet', False)
        self.scope['probe_candidates'] = lambda design: [] if (not probing and any(o['kind'] == 'fillet_variable' for o in design['ops'])) else original(design)
        self.addCleanup(self.scope.__setitem__, 'probe_candidates', original)
        app = sw.Application(revision)
        # Round 10: the mock builds a several-edge flange one thickness too tall (the 34.4.0 field result) unless told otherwise;
        # the older tests are about the framework and the calls, so they run with the exact flange. test_solidworks_round10_corner.py does not.
        flags.setdefault('multi_edge_flange_exact', True)
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        if geometry:
            correct = app.geometry
            app.geometry = lambda: geometry.get(self.scope['current_identity']) or correct()
        if setup:
            setup(app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = self.scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
            entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            files = sorted(p.name for p in folder.iterdir())
        self.files = files
        return {r['id']: r for r in rows}, app, entries

    @staticmethod
    def calls(app, name):
        return [c for c in app.calls if c[0] == name]


class SheetMetalScriptedTests(Round4Base):
    def test_scripted_set_and_precise_reasons(self):
        by_id = {d['id']: d for d in self.designs}
        for design_id in NEW:
            self.assertTrue(by_id[design_id]['scripted'], design_id)
        for design_id, reason in STILL_NOT.items():
            with self.subTest(design=design_id):
                self.assertFalse(by_id[design_id]['scripted'])
                self.assertIn(reason, by_id[design_id]['why_not'])
                with self.assertRaises(self.scope['NotScripted']):
                    self.scope['preflight'](by_id[design_id])
        # P04f, P04g and P04h moved to scripted feature suppression.
        self.assertEqual(sum(d['scripted'] for d in self.designs), 187)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for index, design in enumerate(self.designs):
            if design['id'] in STILL_NOT:
                self.assertIn('Case %d: Unsupported = %s' % (index, emitter._vb(design['why_not'])), macro)       # 2026.11.27.2: long text in joined pieces

    def test_every_new_recipe_builds_checks_and_saves(self):
        for revision in ('26.5.0', '34.4.0'):
            with self.subTest(revision=revision):
                rows, app, entries = self.build(NEW, revision)
                for design_id in NEW:
                    self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                    self.assertEqual(rows[design_id]['files'], [design_id + '.sldprt', design_id + '.step'])
                    checks = [e for e in entries if e['recipe'] == design_id and e['step'] == 'expect check']
                    # Round 9 probe mode: a recipe with candidates checks once per candidate that got that far.
                    self.assertGreaterEqual(len(checks), 1, design_id)
                    self.assertIn('thickness=', checks[0]['Err.Description'])
                for owner, member, args, access in app.dispatch_calls:
                    if access == 'method':
                        validate_call(owner, member, args)

    def test_base_flange_thickness_radius_k_factor_on_the_sheet_metal_defaults(self):
        rows, app, entries = self.build(('S01a', 'S01b'))
        calls = self.calls(app, 'InsertSheetMetalBaseFlange2')
        self.assertEqual(len(calls), 2)
        for call, thickness in zip(calls, (.002, .0025)):
            self.assertEqual(len(call), 20)
            self.assertEqual(call[1:4], (thickness, False, .001))
            self.assertEqual(call[10], ('KFactor', 2, .44))
            # Round 5: the corrected first call (see test_solidworks_round5).
            self.assertEqual(call[11:13], (True, 1))
            self.assertAlmostEqual(call[13], thickness / 2)
            self.assertEqual(call[15:20], (.5, True, True, False, False))
        check = next(e for e in entries if e['recipe'] == 'S01b' and e['step'] == 'expect check')
        self.assertIn('thickness=2.5', check['Err.Description'])
        self.assertIn('k_factor=0.44', check['Err.Description'])
        self.assertIn('volume=15000.0000', check['Err.Description'])
        names = [c[0] for c in app.calls]
        self.assertLess(names.index('CreateCustomBendAllowance'), names.index('InsertSheetMetalBaseFlange2'))

    def test_wrong_thickness_side_is_undone_and_rebuilt_reversed(self):
        rows, app, entries = self.build(('S01a',), thicken_wrong_first=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual([c[2] for c in self.calls(app, 'InsertSheetMetalBaseFlange2')], [False, True])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)])
        self.assertEqual(rows['S01a']['mitigations']['baseflange-thicken-reverse'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_edge_flange_full_edge_follows_the_documented_profile_workflow(self):
        rows, app, entries = self.build(('S02a', 'S02c'))
        self.assertEqual(rows['S02a']['status'], 'ok')
        sketch = self.calls(app, 'InsertSketchForEdgeFlange')
        self.assertEqual([round(c[2], 9) for c in sketch], [round(math.pi / 2, 9), round(math.pi / 3, 9)])
        self.assertEqual(sketch[0][3], False)
        names = [c[0] for c in app.calls]
        start = names.index('InsertSketchForEdgeFlange')
        sequence = [n for n in names[start:names.index('CreateFeature')] if n in (
            'EditSketch', 'SketchUseEdge3', 'CreateLine', 'InsertSketch', 'CreateDefinition', 'AddEdges')]
        self.assertEqual(sequence, ['EditSketch', 'SketchUseEdge3', 'CreateLine', 'CreateLine', 'CreateLine',
                                    'InsertSketch', 'CreateDefinition', 'AddEdges'])
        self.assertIn(('CreateDefinition', 37), app.calls)
        # Mock profile sketch: x along the edge, y = +Z, origin at the edge point.
        lines = self.calls(app, 'CreateLine')[:3]
        self.assertEqual([tuple(round(v, 9) for v in c[1:]) for c in lines],
                         [(-.05, 0, 0, -.05, .02, 0), (-.05, .02, 0, .05, .02, 0), (.05, .02, 0, .05, 0, 0)])
        settings = dict(self.calls(app, 'CreateFeature')[0][2])
        self.assertEqual(settings['OffsetDistance'], .02)
        self.assertEqual((settings['OffsetType'], settings['OffsetDimType'], settings['PositionType']), (1, 1, 1))
        self.assertAlmostEqual(settings['BendAngle'], math.pi / 2)
        self.assertEqual((settings['UseDefaultBendRadius'], settings['UseDefaultBendRelief'],
                          settings['UseDefaultBendAllowance'], settings['UsePositionOffset']), (True, True, True, False))

    def test_alternative_height_datum_and_bend_position_are_logged(self):
        rows, app, entries = self.build(('S02d', 'S02e'))
        settings = [dict(c[2]) for c in self.calls(app, 'CreateFeature')]
        self.assertEqual([(s['OffsetDimType'], s['PositionType']) for s in settings], [(2, 1), (1, 2)])
        notes = [e['Err.Description'] for e in entries if e['step'] == 'option' and 'flange option' in e['Err.Description']]
        self.assertEqual(notes, ['flange option chosen: length measured to the inner virtual sharp, position material inside',
                                 'flange option chosen: length measured to the outer virtual sharp, position material outside'])

    def test_part_width_flanges_draw_their_span_on_the_edge(self):
        rows, app, entries = self.build(('S02f', 'S02g'))
        self.assertEqual({rows[i]['status'] for i in ('S02f', 'S02g')}, {'ok'})
        self.assertEqual(self.calls(app, 'SketchUseEdge3'), [])
        lines = self.calls(app, 'CreateLine')
        self.assertEqual(len(lines), 8)
        # Edge (0,60,2)-(100,60,2) mm; profile x is measured from its mid point.
        self.assertEqual([round(v, 9) for v in lines[0][1:3]], [-.03, 0])
        self.assertEqual([round(v, 9) for v in lines[2][4:6]], [.02, 0])
        self.assertEqual([round(v, 9) for v in lines[4][1:3]], [-.04, 0])
        self.assertEqual([round(v, 9) for v in lines[3][4:6]], [-.03, 0])  # closed loop

    def test_relief_options_map_to_solidworks_relief_settings(self):
        rows, app, entries = self.build(('S02h', 'S06a', 'S06b', 'S06c', 'S06d'))
        settings = [dict(c[2]) for c in self.calls(app, 'CreateFeature')]
        summary = [(s['UseDefaultBendRelief'], s.get('AutoReliefType'), s.get('UseReliefRatio'),
                    s.get('ReliefRatio'), s.get('ReliefWidth'), s.get('ReliefDepth')) for s in settings]
        self.assertEqual(summary, [
            (False, 1, False, None, .001, .001),   # S02h: Rectangular, ratio off, depth 1 (width 1)
            (False, 3, False, None, .003, .001),   # S06a: round = Obround, width 3
            (False, 1, False, None, .003, .001),   # S06b: straight = Rectangular
            (False, 1, False, None, .003, .001),   # S06c: default shape, width 3
            (False, 3, True, .5, None, None),      # S06d: Obround, default width = ratio 0.5
        ])

    def test_single_hem_candidates(self):
        # Round 9: no in-place Reverse retry any more; each hem recipe is built once per candidate (Reverse False / True on each of two edges).
        rows, app, entries = self.build(('S04a', 'S04f'))
        self.assertEqual(rows['S04a']['status'], 'ok')
        self.assertEqual(rows['S04f']['status'], 'ok')
        hems = self.calls(app, 'InsertSheetMetalHem2')
        self.assertEqual(len(hems), 8)
        self.assertEqual(hems[0][1:6], (0, 0, False, .008, .001))  # Round 8: swHemPositionTypeInside is 0 (1 is Outside)
        self.assertEqual(hems[0][9:13], (None, True, 1, 1))
        self.assertEqual([h[3] for h in hems], [False, True] * 4)
        self.assertEqual(self.calls(app, 'DeleteSelection2'), [])
        for design_id in ('S04a', 'S04f'):
            self.assertNotIn('hem-reverse-retry', rows[design_id]['mitigations'])
        self.assertEqual(rows['S04f']['probe_kept'], 'reverse-false')  # Round 10: the +Y side is Reverse False on the recipe edge (field)

    def test_hem_uses_the_measured_flange_top(self):
        def add_top_edge(app):
            app.bodies[0].edges.append(sw.Edge(app, (.05, .06, .02), (1, 0, 0)))
        geometry = {'S04a': dict(volume=16970.8, bbox=[[0, 0, 0], [100, 60, 20]])}
        rows, app, entries = self.build(('S04a',), geometry=geometry, setup=add_top_edge)
        self.assertEqual(rows['S04a']['status'], 'ok', rows['S04a'])
        self.assertEqual(rows['S04a']['mitigations']['hem-edge-at-flange-top'], {'count': 1})
        note = next(e for e in entries if e['step'] == 'option' and 'hem edge' in e['Err.Description'])
        self.assertIn('Z=20.0000', note['Err.Description'])

    def test_corner_round_is_a_fillet_break_corner_on_thickness_edges(self):
        rows, app, entries = self.build(('S07a', 'S07c'))
        self.assertEqual([c[1:] for c in self.calls(app, 'InsertSheetMetalBreakCorner')], [(0, .003), (0, .003)])  # swBreakCornerTypeFillet is 0 (Round 8: 1 is the chamfer)
        end = max(i for i, c in enumerate(app.calls) if c[0] == 'InsertSheetMetalBreakCorner')
        picks = [c for c in app.calls[:end] if c[0] == 'Select4' and c[1] == 'Edge'][-4:]
        self.assertEqual([(c[2], c[3]) for c in picks], [(False, 0), (True, 0), (True, 0), (True, 0)])

    def test_sheet_metal_holes_patterns_mirror_and_folded_flat_pattern(self):
        rows, app, entries = self.build(('S13a', 'S13b', 'S13c', 'S13d'))
        self.assertTrue(all(r['status'] == 'ok' for r in rows.values()), rows)
        # Flat-Pattern stays last in the tree: new axes, planes and sketches come from position 1.
        self.assertIn(('IsSuppressed2', 1), app.calls)
        self.assertEqual(len(self.calls(app, 'HoleWizard5')), 4)
        self.assertEqual(len(self.calls(app, 'InsertMirrorFeature')), 2)


class ExpectCheckFailureTests(Round4Base):
    def test_wrong_volume_fails_and_saves_nothing(self):
        geometry = {'S01a': dict(volume=12100.0, bbox=[[0, 0, 0], [100, 60, 2]])}
        rows, app, entries = self.build(('S01a',), geometry=geometry)
        row = rows['S01a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        self.assertIn('result differs from expect.json: volume 12100.0000 mm3, expected 12000.00', row['error'])
        self.assertEqual(self.calls(app, 'SaveAs'), [])
        self.assertFalse(any(name.startswith('S01a.') for name in self.files))

    def test_wrong_bbox_and_unchecked_manual_values(self):
        geometry = {'S02a': dict(volume=15428.32, bbox=[[0, 0, 0], [100, 60, 25]])}
        rows, app, entries = self.build(('S02a',), geometry=geometry)
        self.assertEqual(rows['S02a']['status'], 'failed')
        self.assertIn('bbox max Z 25.0000 mm, expected 20', rows['S02a']['error'])
        # S02c is "manual" except its sheet values: any volume passes, the sheet must match.
        geometry = {'S02c': dict(volume=1.0, bbox=[[0, 0, 0], [1, 1, 1]])}
        rows, app, entries = self.build(('S02c',), geometry=geometry)
        self.assertEqual(rows['S02c']['status'], 'ok', rows['S02c'])

    def test_wrong_k_factor_fails(self):
        # A bend allowance that keeps SolidWorks' own K-factor (0.5) whatever is set.
        with patch.object(sw.CustomBendAllowance, '__setattr__', lambda self, name, value: object.__setattr__(self, name, 0.5 if name == 'KFactor' else value)):
            rows, app, entries = self.build(('S01a',))
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('sheet k_factor 0.5, expected 0.44', rows['S01a']['error'])

    def test_thickness_on_neither_side_fails_without_retry(self):
        geometry = {'S01a': dict(volume=12000, bbox=[[0, 0, -1], [100, 60, 2]])}
        rows, app, entries = self.build(('S01a',), geometry=geometry)
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('base flange thickness is not on the +Z side', rows['S01a']['error'])
        self.assertEqual(self.calls(app, 'EditUndo2'), [])

    def test_edge_flange_api_failures_are_reported_with_inputs(self):
        with patch.object(sw.EdgeFlangeFeatureData, 'AddEdges', lambda self, e, s: 5):
            rows, app, entries = self.build(('S02a',))
        self.assertEqual(rows['S02a']['status'], 'failed')
        self.assertIn('AddEdges returned swEdgeFlangeError_e 5', rows['S02a']['error'])
        # Round 21: the older InsertSheetMetalEdgeFlange2 is a third way, so it answers Nothing here too.
        with patch.object(sw.FeatureManager, 'CreateFeature', lambda self, data: None), \
                patch.object(sw.FeatureManager, 'InsertSheetMetalEdgeFlange2', lambda self, *args: None):
            rows, app, entries = self.build(('S02b',))
        self.assertEqual(rows['S02b']['status'], 'failed')
        self.assertIn('CreateFeature(edge flange) returned no feature: OffsetDistance(m)=0.025', rows['S02b']['error'])

    def test_previously_scripted_recipes_still_build(self):
        rows, app, entries = self.build([d['id'] for d in self.designs])
        ok = {i for i, r in rows.items() if r['status'] == 'ok'}
        # Revision 26.5 (this default): the seven Corner Relief recipes are gated to 2022+.
        # P04f, P04g and P04h moved to scripted feature suppression.
        self.assertEqual(len(ok), 180)  # W07a (construction sketch) added
        # P04f, P04g and P04h also join the previously scripted set.
        self.assertEqual(len(ok - set(NEW) - {'W07a'}), 154)
        self.assertFalse([r for r in rows.values() if r['status'] == 'failed'])


class Round3FieldFixTests(Round4Base):
    def test_select4_false_but_selected_never_selects_twice(self):
        ids = ('P04c', 'A02a', 'A03a', 'A04a', 'A05a')
        rows, app, entries = self.build(('P01a', 'P02a', 'P03a', 'P16a') + ids, '34.4.0', select4_false_but_selects=True)
        for design_id in ids:
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            mitigation = rows[design_id]['mitigations']['select4-false-but-selected']
            self.assertEqual(mitigation['primary_failed'], mitigation['fallback_ok'])
            self.assertNotIn('select4->multiselect2', rows[design_id]['mitigations'])
        self.assertEqual(self.calls(app, 'MultiSelect2'), [])

    def test_append_fallback_baseline_is_taken_before_select4(self):
        # Round 3 replay: Select4 returned False yet selected; MultiSelect2 then added nothing.
        rows, app, entries = self.build(('P04c',), '34.4.0', select4_false_but_selects=True)
        self.assertEqual(rows['P04c']['status'], 'ok')
        self.assertNotIn('multiselect2-append-count', rows['P04c']['mitigations'])
        # A selection that really did not happen still uses the fallback and reports three counts.
        with patch.object(sw.Edge, 'Select4', return_value=False):
            rows, app, entries = self.build(('P04c',), '34.4.0')
        self.assertEqual(rows['P04c']['status'], 'ok', rows['P04c'])
        self.assertEqual(rows['P04c']['mitigations']['select4->multiselect2'], {'count': 2, 'primary_failed': 2, 'fallback_ok': 2})

    def test_replacing_select_with_prior_selection_falls_back(self):
        scope = self.scope
        app = sw.Application('34.4.0')
        doc = sw.Document(app)
        app.currentdoc = doc
        app.select4_false_but_selects = True
        first, second = sw.Edge(app, (0, 0, 0)), sw.Edge(app, (1, 0, 0))
        app.selections = [(first, 0)]
        scope['sw_major'] = 34
        scope['mitigations'] = {}
        scope['select'](doc, second, False, 1)
        self.assertEqual(len(app.selections), 1)
        self.assertIn('select4->multiselect2', scope['mitigations'])
        self.assertTrue(scope['select4_grew'](True, 2, 3))
        self.assertFalse(scope['select4_grew'](True, 2, 2))
        self.assertTrue(scope['select4_grew'](False, 0, 1))
        self.assertFalse(scope['select4_grew'](False, 1, 1))

    def test_partly_wrong_transformed_point_uses_the_matrix_and_logs_it(self):
        # Round 3: P09's boss on the +Y end face came out centred at z = 0, no zero detected.
        rows, clean, entries = self.build(('P09a',), '34.4.0')
        expected = self.calls(clean, 'CreateCornerRectangle')
        self.assertNotIn('localpoint-arraydata-mismatch', rows['P09a']['mitigations'])
        rows, app, entries = self.build(('P09a',), '34.4.0', partial_zero_math_points=True)
        self.assertEqual(rows['P09a']['status'], 'ok', rows['P09a'])
        self.assertIn('localpoint-arraydata-mismatch', rows['P09a']['mitigations'])
        self.assertEqual(self.calls(app, 'CreateCornerRectangle'), expected)
        self.assertTrue(any('localpoint-arraydata-mismatch' in json.dumps(e) and 'matrix-result=' in json.dumps(e) for e in entries))

    def test_variable_fillet_retries_in_the_documented_example_shape(self):
        rows, app, entries = self.build(('P04d', 'P04e'), '34.4.0', variable_fillet_rejects_empty=True)
        for design_id in ('P04d', 'P04e'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations']['fillet3-variable-doc-example'],
                             {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        fillets = [c for c in self.calls(app, 'FeatureFillet3') if c[5] == 1]
        self.assertEqual([c[1] for c in fillets], [33, 195, 33, 195])
        self.assertEqual(fillets[1][9:], (0, 0, 0, 0, 0, 0))
        self.assertEqual(fillets[1][8], fillets[0][8])

    def test_variable_fillet_reports_both_attempts_when_both_fail(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', lambda self, *args: None):
            rows, app, entries = self.build(('P04d',), '34.4.0', fillet_featuredata_nothing=True)
        self.assertEqual(rows['P04d']['status'], 'failed')
        self.assertIn('fillet_variable API returned no feature', rows['P04d']['error'])
        self.assertIn('featuredata: Type=VariableRadius', rows['P04d']['error'])
        self.assertIn('first call: options=33 arrays=Empty (selected=1 mark0=0 mark1=1)', rows['P04d']['error'])

    def test_suppression_success_is_swSuppressionChangeOk(self):
        rows, app, entries = self.build(('P01a', 'P02a', 'A01e'))
        self.assertEqual(rows['A01e']['status'], 'ok', rows['A01e'])
        self.assertIn(('SetSuppression2', 'P02a', 0), app.calls)
        rows, app, entries = self.build(('P01a', 'P02a', 'A01e'), suppression_status=3)
        self.assertEqual(rows['A01e']['status'], 'failed')
        self.assertIn('SetSuppression2(0) returned 3', rows['A01e']['error'])


class Round4VbaTests(Round4Base):
    def setUp(self):
        super().setUp()
        self.macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def body(self, design_id):
        index = [d['id'] for d in self.designs].index(design_id)
        return self.macro.split('Private Sub Build%d()\n' % index, 1)[1].split('End Sub', 1)[0]

    def verify_case(self, design_id):
        index = [d['id'] for d in self.designs].index(design_id)
        verify = self.macro.split('Private Sub VerifyDesign(', 1)[1].split('End Sub', 1)[0]
        return verify.split('        Case %d\n' % index, 1)[1].split('        Case ', 1)[0]

    def test_lint_and_independent_dispatch(self):
        lint_vba(self.macro)
        validate_vba_dispatch(self.macro)

    def test_sheet_metal_calls_and_checks_are_emitted(self):
        self.assertIn('Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)', self.body('S01b'))
        self.assertIn('EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0)', self.body('S02a'))
        self.assertIn('span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)', self.body('S02f'))
        self.assertIn('span(0), span(1)', self.body('S02g'))
        self.assertIn('p(2) = FlangeTop(p(2), 2, 1)', self.body('S04a'))
        self.assertIn('HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)', self.body('S04a'))
        self.assertIn('BreakCornerFeature(0.003#)', self.body('S07c'))
        self.assertEqual(self.body('S07c').count('Pick Geom("edge"'), 4)
        self.assertIn('FoldedFlatPattern()', self.body('S13d'))
        case = self.verify_case('S02a')
        self.assertIn('ExpectVolume 15428.32#', case)
        self.assertIn('ExpectBound 2, 1, 20.0#', case)
        self.assertNotIn('ExpectBound 1, 1', case)  # null in expect.json
        self.assertIn('ExpectSheet "k_factor", 0.44#', case)
        run = self.macro.split('Private Sub AttemptDesign(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(run.index('EditRebuild3'), run.index('VerifyDesign index'))
        self.assertLess(run.index('VerifyDesign index'), run.index('BlankProperties'))

    def test_newest_feature_skips_the_flat_pattern(self):
        newest = self.macro.split('Private Function NewestFeature(', 1)[1].split('End Function', 1)[0]
        self.assertNotIn('FeatureByPositionReverse', self.macro.replace(newest, ''))
        self.assertIn('"FlatPattern"', newest)
        self.assertIn('FeatureByPositionReverse(1)', newest)

    def test_round3_fixes_in_vba(self):
        pick = self.macro.split('Private Sub Pick(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(pick.index('before = doc.SelectionManager.GetSelectedObjectCount2(-1)'), pick.index('TryTopologySelect('))
        self.assertLess(pick.index('Select4Grew('), pick.index('MultiSelect2('))
        self.assertIn('AppendCountConfirms(append, before, afterSelect)', pick.replace('appendSelection', 'append'))
        self.assertIn('<> swSuppressionChangeOk Then', self.body('A01e'))
        self.assertIn('If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)', self.body('P04d'))
        self.assertIn('Private Const swSuppressionChangeOk As Long = 2', self.macro)

    def test_round4_members_are_documented_in_the_independent_table(self):
        for owner, member in (('IFeatureManager', 'InsertSheetMetalBaseFlange2'), ('IFeatureManager', 'InsertSheetMetalHem2'),
                              ('IFeatureManager', 'CreateDefinition'), ('IFeatureManager', 'CreateFeature'),
                              ('IModelDoc2', 'InsertSketchForEdgeFlange'), ('IModelDoc2', 'InsertSheetMetalBreakCorner'),
                              ('IEdgeFlangeFeatureData', 'AddEdges'), ('IBody2', 'GetExtremePoint'),
                              ('IBody2', 'GetMassProperties'), ('ISketchManager', 'SketchUseEdge3')):
            self.assertIn(member, METHODS[owner])
        self.assertEqual(len(METHODS['IFeatureManager']['InsertSheetMetalBaseFlange2']), 19)
        self.assertEqual(len(METHODS['IFeatureManager']['InsertSheetMetalHem2']), 16)


if __name__ == '__main__':
    unittest.main()


class SkippedInSolidWorks(Round4Base):
    """S02i (no Bend Transition on an Edge Flange) and S04c (no Double hem, booklet 1.64) are skipped in SolidWorks: the
    reason says no file is needed, so a volunteer does not try to make them by hand."""
    def test_the_two_skipped_recipes_say_no_file_is_needed(self):
        for design_id in ('S02i', 'S04c'):
            reason = next(d['why_not'] for d in self.designs if d['id'] == design_id)
            self.assertTrue(reason.startswith('skipped in SolidWorks, no file needed'), reason)
        for design_id in ('S04d', 'S04e'):
            reason = next(d['why_not'] for d in self.designs if d['id'] == design_id)
            self.assertNotIn('no file needed', reason)
