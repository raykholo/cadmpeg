"""Offline FeatureScript budget and pre-change feature payload contracts."""
import json
import unittest
from pathlib import Path

from test_onshape import build, design, runtime
from onshape_com import Application

HERE = Path(__file__).parent


def payload_without_selections(value):
    """Compare the saved feature contract; query predicates have dedicated recipe tests.

    Old transient selector ids and new consuming-feature expressions cannot be
    compared byte for byte. Both still occupy the same typed query slots.
    """
    if isinstance(value, list):
        return [payload_without_selections(v) for v in value]
    if isinstance(value, dict):
        if value.get('btType', '').startswith('BTMIndividual'):
            return {'btType': value['btType']}
        return {k: payload_without_selections(v) for k, v in value.items()}
    return value


class FeatureScriptBudgetTest(unittest.TestCase):
    def test_per_recipe_budget(self):
        counts = json.loads((HERE / 'onshape_featurescript_counts.json').read_text())
        for recipe, expected in counts.items():
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'not_scripted' if design(recipe).get('not_scripted') else 'ok', row['error'])
                self.assertEqual(expected['after'], 0)
                self.assertFalse(any(p.endswith('/featurescript') for _, p in client.log))
                self.assertLessEqual(expected['after'], expected['before'])
        self.assertLess(sum(v['after'] for v in counts.values()),
                        sum(v['before'] for v in counts.values()))

    def test_posted_features_match_pre_change_payloads(self):
        payloads = json.loads((HERE / 'onshape_budget_payloads.json').read_text())
        for recipe, expected in payloads.items():
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertEqual(payload_without_selections(client.features), payload_without_selections(expected))

    def test_plain_extrude_has_no_featurescript(self):
        row, client = build('P01a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(len([p for _, p in client.log if p.endswith("/featurescript")]), 0)

    def test_sheet_direction_uses_the_bounding_box(self):
        """Live: massproperties of a sheet metal Part Studio answered a centroid of (0, 0, 0); the box decides the side."""
        class DownOnly(Application):
            def call(self, method, path, query=None, body=None, raw=False):
                status, out = super().call(method, path, query, body, raw)
                if path.endswith('/boundingboxes'):
                    out['lowZ'], out['highZ'] = -.002, 0.0
                return status, out
        from test_onshape import output_scratch
        with output_scratch() as out:
            [row] = runtime.run(DownOnly(design('S04f')), out, designs=[design('S04f')])
        self.assertEqual(row['status'], 'failed')
        self.assertIn('sheet went neither up nor down', row['error'])
        with output_scratch() as out:
            [row] = runtime.run(Application(design('S04f')), out, designs=[design('S04f')])
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_edge_selection_needs_no_topology_or_script_request(self):
        client = Application(design('P01a'))
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        row, = builder.resolve([('edge', {'through': [0, 0, 0], 'dir': '+X'})])
        self.assertIn('qParallelEdges(', row['ids'][0]['queryString'])
        self.assertEqual(client.log, [])
        self.assertFalse(hasattr(runtime.Builder, 'evaluate'))
        self.assertFalse(hasattr(runtime, 'selector_script'))

    def test_rest_cache_is_isolated_and_invalidated_by_mutations(self):
        client = Application(design('P01a'))
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        first = builder.rest('bodydetails')
        original = list(first['bodies'])
        first['bodies'].clear()
        self.assertEqual(builder.rest('bodydetails')['bodies'], original)
        self.assertEqual(sum(p.endswith('/bodydetails') for _, p in client.log), 1)
        sketch = json.loads((HERE / 'onshape_budget_payloads.json').read_text())['P01a'][0]
        fid = builder.add(sketch)
        builder.rest('bodydetails')
        self.assertEqual(sum(p.endswith('/bodydetails') for _, p in client.log), 2)
        builder.remove(fid)
        builder.rest('bodydetails')
        self.assertEqual(sum(p.endswith('/bodydetails') for _, p in client.log), 3)
