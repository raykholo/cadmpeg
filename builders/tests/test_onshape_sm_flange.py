"""Pin the first flange's model rule and multi-edge miter parameters offline."""
import json
from pathlib import Path
import unittest

from test_onshape import SPECS, build, params, spec_errors


class FirstFlangeRuleTest(unittest.TestCase):
    def test_corner_rules_and_sizes_are_not_lost(self):
        for recipe, style, size, gap in (
            ('S03a', 'SIZED_ROUND', '4.0 mm', '0.5 mm'),
            ('S03b', 'SIZED_RECTANGLE', '4.0 mm', '0.5 mm'),
            ('S03c', 'SIMPLE', None, '0.5 mm'),
            ('S03d', 'SIZED_ROUND', '5.0 mm', '0.5 mm'),
            ('S03e', 'SIZED_ROUND', '4.0 mm', '0.8 mm'),
        ):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
                p = params(start)
                self.assertEqual(p['defaultCornerStyle']['value'], style)
                self.assertEqual(p['minimalClearance']['expression'], gap)
                if size:
                    key = 'defaultSquareReliefWidth' if style == 'SIZED_RECTANGLE' else 'defaultRoundReliefDiameter'
                    self.assertEqual(p[key]['expression'], size)
                self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], recipe), [])
                flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
                p = params(flange)
                self.assertIs(p['autoMiter']['value'], True)
                self.assertIs(p['holdAdjacentEdges']['value'], False)
                self.assertIs(p['isPartialFlange']['value'], False)
                self.assertEqual(p['distance']['expression'], '20.0 mm')
                self.assertEqual(p['bendAngle']['expression'], '90.0 deg')
                self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], recipe), [])

    def test_single_flange_uses_the_same_explicit_miter_defaults(self):
        row, client = build('S02a')
        self.assertEqual(row['status'], 'ok', row['error'])
        flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
        self.assertIs(params(flange)['autoMiter']['value'], True)

    def test_bend_relief_rule_uses_thickness_scaled_width(self):
        for recipe, style, width in (
            ('S06a', 'OBROUND', '1.5'), ('S06b', 'RECTANGLE', '1.5'),
            ('S06c', 'OBROUND', '1.5'), ('S06d', 'OBROUND', '1.0625'),
            ('S03f', 'OBROUND', '1.0625'),
        ):
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
                p = params(start)
                self.assertEqual(p['defaultBendReliefStyle']['value'], style)
                self.assertEqual(p['defaultBendReliefScale']['expression'], width)
                self.assertEqual(p['defaultBendReliefDepthScale']['expression'], '2.0')
                self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], recipe), [])

    def test_alternative_bend_position_is_explicitly_inner(self):
        row, client = build('S02e')
        self.assertEqual(row['status'], 'ok', row['error'])
        flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
        self.assertEqual(params(flange)['flangeAlignment']['value'], 'INNER')


class RemainingFlangeOptionsTest(unittest.TestCase):
    def test_explicit_bend_relief_depth_is_scaled_by_sheet_thickness(self):
        row, client = build('S02h')
        self.assertEqual(row['status'], 'ok', row['error'])
        payload = [f for f in client.features if f['featureType'] in ('sheetMetalStart', 'sheetMetalFlange')]
        self.assertEqual(payload, json.loads(Path(__file__).with_name('onshape_flange_depth.json').read_text()))
        start = [f for f in client.features if f['featureType'] == 'sheetMetalStart'][-1]
        self.assertEqual(params(start)['defaultBendReliefDepthScale']['expression'], '0.5')
        self.assertEqual(params(start)['defaultBendReliefScale']['expression'], '1.0625')
        self.assertEqual(spec_errors(start['parameters'], SPECS['sheetMetalStart'], 'S02h'), [])
        flange, = [f for f in client.features if f['featureType'] == 'sheetMetalFlange']
        self.assertEqual(params(flange)['flangeAlignment']['value'], 'OUTER')
        self.assertEqual(params(flange)['distance']['expression'], '20.0 mm')
        self.assertEqual(spec_errors(flange['parameters'], SPECS['sheetMetalFlange'], 'S02h'), [])

    def test_unresolved_recipes_have_onshape_spec_evidence(self):
        from test_onshape import design
        for recipe, evidence in (('S02d', 'height-datum'), ('S02f', 'firstBoundOffset'),
                                 ('S02g', 'flipFlangeBounds'), ('S02i', 'sheetMetalStart'),
                                 ('S04c', 'STRAIGHT, ROLLED and TEAR_DROP')):
            with self.subTest(recipe=recipe):
                self.assertIn(evidence, design(recipe)['not_scripted'])
        self.assertEqual(SPECS['sheetMetalHem']['hemType']['options'], ['STRAIGHT', 'ROLLED', 'TEAR_DROP'])
        for name in ('sheetMetalStart', 'sheetMetalFlange'):
            self.assertFalse(any('transition' in key.lower() for key in SPECS[name]))
