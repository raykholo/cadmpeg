"""Offline FeatureScript budget and pre-change feature payload contracts."""
import json
import unittest
from pathlib import Path

from test_onshape import build, design, runtime
from onshape_com import Application

HERE = Path(__file__).parent


class FeatureScriptBudgetTest(unittest.TestCase):
    def test_per_recipe_budget(self):
        counts = json.loads((HERE / 'onshape_featurescript_counts.json').read_text())
        for recipe, expected in counts.items():
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertEqual(client.featurescript_calls, expected['after'])
                self.assertLessEqual(expected['after'], expected['before'])
        self.assertLess(sum(v['after'] for v in counts.values()),
                        sum(v['before'] for v in counts.values()))

    def test_posted_features_match_pre_change_payloads(self):
        payloads = json.loads((HERE / 'onshape_budget_payloads.json').read_text())
        for recipe, expected in payloads.items():
            with self.subTest(recipe=recipe):
                row, client = build(recipe)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertEqual(client.features, expected)

    def test_sheet_metal_measurement_uses_tight_solid_featurescript(self):
        class TightMeasurementOnly(Application):
            def call(self, method, path, query=None, body=None, raw=False):
                if path.endswith(('/boundingboxes', '/massproperties')):
                    raise AssertionError('measurement must exclude sheet-metal definition bodies')
                if path.endswith('/featurescript') and 'evVolume' in body.get('script', ''):
                    script = body['script']
                    self_test.assertIn('qAllModifiableSolidBodies()', script)
                    self_test.assertIn("'tight': true", script)
                return super().call(method, path, query, body, raw)

        self_test = self
        d = design('S04f')
        client = TightMeasurementOnly(d)
        from test_onshape import output_scratch
        with output_scratch() as out:
            [row] = runtime.run(client, out, designs=[d])
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertGreater(client.featurescript_calls, 0)

    def test_cached_results_are_isolated_and_invalidated_by_mutations(self):
        client = Application(design('P01a'))
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        script = runtime.selector_script([('bodies', {})])
        first, _ = builder.evaluate(script)
        original = list(first[0]['ids'])
        first[0]['ids'].clear()
        second, _ = builder.evaluate(script)
        self.assertEqual(second[0]['ids'], original)
        self.assertEqual(client.featurescript_calls, 1)
        # Use real posted features so both mutation paths exercise the mock API.
        sketch = json.loads((HERE / 'onshape_budget_payloads.json').read_text())['P01a'][0]
        fid = builder.add(sketch)
        builder.evaluate(script)
        self.assertEqual(client.featurescript_calls, 2)
        builder.remove(fid)
        builder.evaluate(script)
        self.assertEqual(client.featurescript_calls, 3)
