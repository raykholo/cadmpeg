"""Offline wire snapshots; no document, exports or output-directory policy involved."""
import json
import unittest
from pathlib import Path
from test_onshape import design, Recorder, runtime

SNAPSHOT = Path(__file__).with_name('onshape_hems.json')


def emitted(recipe):
    d = design(recipe)
    client = Recorder(d)
    builder = runtime.Builder(client, 'd', 'w', 'e', [])
    for op in d['ops']:
        builder.run(op)
    return [f for f in client.features if f["featureType"] in ("sheetMetalHem", "sheetMetalUnfold", "sheetMetalRefold")]


class HemWireTest(unittest.TestCase):
    def test_wire_snapshots(self):
        for recipe, expected in json.loads(SNAPSHOT.read_text()).items():
            with self.subTest(recipe=recipe):
                self.assertNotIn('not_scripted', design(recipe))
                self.assertEqual(emitted(recipe), expected)

    def test_double_has_no_native_type(self):
        self.assertIn('no double hem', design('S04c')['not_scripted'])

    def test_free_edge_coordinates(self):
        for suffix in 'abdefg':
            self.assertEqual(design('S04' + suffix)['ops'][-1]['app']['edge']['edge']['through'], [50, 60, 20])

    def test_refold_spec_accepts_bodies(self):
        features = emitted('S05a')
        self.assertEqual([f['featureType'] for f in features[-2:]], ['sheetMetalUnfold', 'sheetMetalRefold'])
