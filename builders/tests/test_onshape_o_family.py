import unittest
from unittest.mock import patch
from test_onshape import build, params, runtime


class OFamilyTest(unittest.TestCase):
    def features(self, id):
        # Mock output stays in the lane; production profile validation is unchanged.
        with patch.object(runtime, "require_output_outside_profile"):
            row, client = build(id)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        return client.features

    def test_onshape_app_specific_schema(self):
        import json
        from test_onshape import ROOT, SPEC
        from core import _check
        schema = json.loads((ROOT / 'spec' / 'schema.json').read_text())
        _check(SPEC, schema, schema)

    def test_up_to_next_cut(self):
        f = self.features('O03a')[-1]
        self.assertEqual(f['featureType'], 'extrude')
        p = params(f)
        self.assertEqual(p['endBound']['value'], 'UP_TO_NEXT')
        self.assertEqual(p['operationType']['value'], 'REMOVE')
        self.assertFalse(p['oppositeDirection']['value'])
        self.assertNotIn('depth', p)

    def test_tangent_loop(self):
        fs = [f for f in self.features('O05a') if f['featureType'] == 'fillet']
        self.assertFalse(params(fs[0])['tangentPropagation']['value'])
        self.assertTrue(params(fs[1])['tangentPropagation']['value'])
        self.assertEqual(params(fs[1])['radius']['expression'], '2.0 mm')

    def test_variables_and_both_rectangle_dimensions(self):
        fs = self.features('O07a')
        vs = [params(f) for f in fs if f['featureType'] == 'assignVariable']
        self.assertEqual([(p['name']['value'], p['lengthValue']['expression']) for p in vs],
                         [('len', '80.0 mm'), ('wid', '#len / 2')])
        sk = next(f for f in fs if f['featureType'] == 'newSketch')
        lengths = [params(c)['length']['expression'] for c in sk['constraints'] if c['constraintType'] == 'LENGTH']
        self.assertEqual(lengths, ['#len', '#wid'])
        self.assertEqual(params(fs[-1])['depth']['expression'], '#len / 8')

    def test_blocked_dependencies_have_specific_evidence(self):
        from test_onshape import design
        self.assertNotIn('not_scripted', design('O01a'))

    def test_o01a_spline_is_the_one_sketch(self):
        fs = self.features('O01a')
        self.assertEqual(len([f for f in fs if f['featureType'] == 'newSketch']), 1)
        self.assertEqual(len(fs), 1)
        sk = fs[0]
        splines = [e for e in sk['entities'] if e['geometry']['btType'].startswith('BTCurveGeometryInterpolatedSpline')]
        self.assertEqual(len(splines), 1)
        g = splines[0]['geometry']
        self.assertFalse(g['isPeriodic'])
        self.assertEqual(len(g['interpolationPoints']), 8)
        for got, want in zip(g['interpolationPoints'],
                             [-0.025, 0.005, -0.015, 0.015, -0.005, 0.005, 0.005, 0.015]):
            self.assertAlmostEqual(got, want, places=9)


    def test_o06_full_hole_payloads(self):
        import json
        from pathlib import Path
        from types import SimpleNamespace
        from unittest.mock import Mock
        from test_onshape import design
        self.assertNotIn('not_scripted', design('O06a'))
        ops = [op for op in design('O06a')['ops'] if op['type'] == 'hole']
        self.assertEqual(len(ops), 4)
        expected = json.loads(Path(__file__).with_name('onshape_o06_payloads.json').read_text())
        for op, payload in zip(ops, expected):
            b = object.__new__(runtime.Builder)
            b.features = 0
            b.sketches = [SimpleNamespace(points=['p'])]
            b.sketch = Mock(return_value='sketch')
            b.resolve = Mock(return_value=[{'ids': ['point'], 'at': op['at']}, {'ids': ['body']}])
            b.add = Mock(side_effect=lambda f: f)
            self.assertEqual(b.hole(op), payload)
            self.assertEqual(b.sketch.call_args.args[0]['entities'], [{'type': 'point', 'p': op['at']}])

    def test_incomplete_or_unsupported_taps_are_refused(self):
        from test_onshape import design
        op = design('O06a')['ops'][-1]
        for changes in ({'thread_standard': 'ANSI'}, {'thread_size': 'M8x1'},
                        {'tapped_depth': 13}, {'tapped_depth': 0}, {'through_all': True},
                        {'thread_size': None}, {'dia': 5}):
            with self.subTest(changes=changes), self.assertRaises(runtime.NotScripted):
                object.__new__(runtime.Builder).hole(dict(op, **changes))
