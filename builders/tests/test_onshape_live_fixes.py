"""Builder rows that failed live on 2026-11-26 and 2026-11-27 (P04d, P04e, P08a, P08b, S02a): what each posts now, and that the mock
refuses the old post."""
import math
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests'))

from test_onshape import SPECS, Recorder, build, build_with, design, params, spec_errors  # noqa: E402,F401


class Without(Recorder):
    """A Recorder that drops the named parameters from every feature of one type before the mock sees it."""

    def __init__(self, design, feature_type, dropped):
        super().__init__(design)
        self.feature_type, self.dropped = feature_type, set(dropped)

    def call(self, method, path, query=None, body=None, raw=False):
        if path.endswith('/features') and method == 'POST' and body['feature']['featureType'] == self.feature_type:
            body['feature']['parameters'] = [p for p in body['feature']['parameters'] if p['parameterId'] not in self.dropped]
        return super().call(method, path, query, body, raw)


class ExtrudeDraftTest(unittest.TestCase):
    def test_negative_recipe_taper_pulls_inward(self):
        # The mock returns answer-key measurements, so assert the posted direction:
        # the old false value produces outward draft even though its status is OK.
        row, client = build('E01f')
        self.assertEqual(row['status'], 'ok', row['error'])
        extrude, = [f for f in client.features if f['featureType'] == 'extrude']
        p = params(extrude)
        self.assertIs(p['hasDraft']['value'], True)
        self.assertIs(p['draftPullDirection']['value'], True)
        self.assertEqual(p['draftAngle']['expression'], '5.0 deg')
        self.assertEqual(p['depth']['expression'], '10.0 mm')
        self.assertEqual(p['endBound']['value'], 'BLIND')
        self.assertEqual(p['operationType']['value'], 'NEW')
        self.assertIs(p['oppositeDirection']['value'], False)

    def test_e01f_volume_from_inward_draft(self):
        # A(z) = (20 - 2*z*tan(5 deg))*(30 - 2*z*tan(5 deg)).
        t = math.tan(math.radians(5))
        inward = 6000 - 5000*t + (4000/3)*t*t
        outward = 6000 + 5000*t + (4000/3)*t*t
        self.assertAlmostEqual(inward, 5572.76, places=2)
        self.assertAlmostEqual(outward, 6447.649005957, places=6)
        self.assertAlmostEqual(outward - inward, 10000*t, places=6)

    def test_other_e01_extents_do_not_enable_draft(self):
        for design_id in ('E01a', 'E01b', 'E01c', 'E01d', 'E01e'):
            row, client = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            extrude, = [f for f in client.features if f['featureType'] == 'extrude']
            self.assertNotIn('hasDraft', params(extrude))


class VariableFilletTest(unittest.TestCase):
    def test_a_variable_fillet_posts_the_radius_blend_and_the_smooth_transition_choice(self):
        for design_id in ('P04d', 'P04e'):
            row, client = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            fillet, = [f for f in client.features if f['featureType'] == 'fillet']
            p = params(fillet)
            self.assertEqual((p['blendControlType']['enumName'], p['blendControlType']['value']), ('BlendControlType', 'RADIUS'))
            self.assertIs(p['smoothTransition']['value'], False)  # the UI's own default for "Smooth radius transition"
            self.assertEqual(p['pointOnEdgeSettings']['items'], [])
            items = p['vertexSettings']['items']
            expected = ('1.0 mm', '3.0 mm') if design_id == 'P04d' else ('3.0 mm', '1.0 mm')
            for item, radius in zip(items, expected):
                v = {x['parameterId']: x for x in item['parameters']}
                self.assertEqual(v['vertexRadius']['expression'], radius)
                self.assertEqual(v['variableMagnitude']['expression'], '0.5')
                self.assertEqual(v['variableRho']['expression'], '0.5')
                self.assertEqual(len(v['vertex']['queries']), 1)
            # The edge radius is the recipe's start radius (P04d starts at 1 mm, P04e at 3 mm).
            self.assertEqual(p['radius']['expression'], {'P04d': '1.0 mm', 'P04e': '3.0 mm'}[design_id])
            self.assertEqual(spec_errors(fillet['parameters'], SPECS['fillet'], design_id), [])

    def test_the_mock_rejects_a_variable_fillet_without_smooth_transition_the_radius_blend_or_the_edge_radius(self):
        for dropped in ('smoothTransition', 'blendControlType', 'radius'):
            row = build_with(Without(design('P04d'), 'fillet', [dropped]), 'P04d')
            self.assertEqual(row['status'], 'failed', dropped)
            self.assertIn('Fillet', row['error'])

    def test_a_constant_fillet_is_unchanged(self):
        row, client = build('P04a')
        self.assertEqual(row['status'], 'ok', row['error'])
        fillet, = [f for f in client.features if f['featureType'] == 'fillet']
        self.assertEqual([p['parameterId'] for p in fillet['parameters']],
                         ['entities', 'filletType', 'crossSection', 'radius', 'tangentPropagation'])


class CircularPatternTest(unittest.TestCase):
    def test_a_full_circle_pattern_spaces_its_instances_equally(self):
        for design_id in ('P08a', 'P08b'):
            row, client = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            pattern, = [f for f in client.features if f['featureType'] == 'circularPattern']
            p = params(pattern)
            self.assertIs(p['equalSpace']['value'], True)
            self.assertIs(p['isCentered']['value'], False)
            self.assertEqual(p['angle']['expression'], '360.0 deg')
            self.assertEqual(spec_errors(pattern['parameters'], SPECS['circularPattern'], design_id), [])

    def test_the_mock_rejects_a_360_degree_pattern_without_equal_spacing(self):
        row = build_with(Without(design('P08a'), 'circularPattern', ['equalSpace']), 'P08a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('Circular pattern', row['error'])


class SheetMetalStartTest(unittest.TestCase):
    UI_PARAMETERS = {'bends', 'flipDirectionUp', 'kFactorRolled', 'clearance', 'bendsIncluded', 'tangentPropagation', 'defaultBendReliefStyle',
                     'defaultBendReliefDepthScale', 'defaultBendReliefScale'}

    def test_the_sheet_metal_model_posts_the_parameters_the_ui_posts(self):
        row, client = build('S02a')
        self.assertEqual(row['status'], 'ok', row['error'])
        start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
        p = params(start)
        self.assertLessEqual(self.UI_PARAMETERS, set(p))
        self.assertEqual(p['minimalClearance']['expression'], '0.5 mm')
        self.assertEqual(p['clearance']['expression'], '0.0 mm')
        self.assertEqual(p['radius']['expression'], '1.0 mm')
        self.assertEqual(p['kFactor']['expression'], '0.44')
        self.assertEqual(p['defaultRoundReliefDiameter']['expression'], '4.0 mm')
        self.assertEqual(p['regions']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')
        self.assertEqual(p['bends']['queries'], [])  # "Edges or cylinders to bend", left empty as in the UI
        self.assertEqual((p['defaultBendReliefStyle']['enumName'], p['defaultBendReliefStyle']['value']), ('SMBendStrategyType', 'OBROUND'))
        self.assertEqual((p['process']['value'], p['thickness']['expression'], p['defaultCornerStyle']['value']), ('THICKEN', '2.0 mm', 'SIZED_ROUND'))
        self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], 'S02a'), [])

    def test_the_mock_rejects_a_sheet_metal_model_without_them(self):
        for dropped in ('kFactorRolled', 'defaultBendReliefStyle', 'bends'):
            row = build_with(Without(design('S02a'), 'sheetMetalStart', [dropped]), 'S02a')
            self.assertEqual(row['status'], 'failed', dropped)
            self.assertIn('Sheet metal model', row['error'])


if __name__ == '__main__':
    unittest.main()
