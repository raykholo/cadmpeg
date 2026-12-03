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
        self.assertIn('newSketch feature spec', design('O01a')['not_scripted'])
        self.assertIn('LookupTablePath', design('O06a')['not_scripted'])
