"""Pin appearance metadata separately from the native modeling feature stream."""
import unittest
from test_onshape import Recorder, build, design, runtime


class AppearanceRecorder(Recorder):
    def __init__(self, row):
        super().__init__(row)
        self.metadata = []
        self.metadata_status = 200

    def call(self, method, path, query=None, body=None, raw=False):
        if method == 'POST' and path.startswith('/metadata/'):
            self.metadata.append((path, body))
            return self.metadata_status, {}
        return super().call(method, path, query, body, raw)


class AppearanceTest(unittest.TestCase):
    def builder(self, recipe):
        client = AppearanceRecorder(design(recipe))
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        builder.resolve = lambda selectors: [{'ids': ['body' if kind == 'bodies' else 'topFace']} for kind, _ in selectors]
        return builder, client

    def test_appearance_recipes_keep_p01a_feature_json(self):
        baseline, original = build('P01a')
        self.assertEqual(baseline['status'], 'ok')
        row, client = build('P15a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(client.features, original.features)

    def test_part_red_metadata(self):
        builder, client = self.builder('P15a')
        self.assertNotIn('not_scripted', design('P15a'))
        builder.app_specific(design('P15a')['ops'][-1])
        self.assertEqual(client.metadata, [('/metadata/d/d/w/w/e/e/p/body', {
            'properties': [{'propertyId': '57f3fb8efa3416c06701d60c', 'value': {
                'color': {'red': 255, 'green': 0, 'blue': 0}, 'opacity': 255}}]})])
        self.assertEqual(client.features, [])

    def test_face_appearance_is_not_scripted_before_any_request(self):
        row = design('P15b')
        reason = ('this builder sets appearance through the part metadata endpoint, which addresses parts only '
                  '(iden p/pi); it writes no face appearance')
        self.assertIn(reason, row['not_scripted'])
        self.assertNotIn('Onshape has no', row['not_scripted'])
        self.assertEqual(row['ops'][-1]['params']['target']['face'], {'contains': [0, 0, 10], 'normal': '+Z'})
        builder, client = self.builder('P15b')
        with self.assertRaisesRegex(runtime.NotScripted, 'part metadata endpoint'):
            builder.app_specific(row['ops'][-1])
        self.assertEqual(client.metadata, [])
        self.assertEqual(client.log, [])

    def test_refused_metadata_fails(self):
        builder, client = self.builder('P15a')
        client.metadata_status = 400
        with self.assertRaisesRegex(RuntimeError, 'setting appearance failed'):
            builder.app_specific(design('P15a')['ops'][-1])

    def test_part_override_refuses_ambiguous_body(self):
        builder, client = self.builder('P15a')
        builder.resolve = lambda selectors: [{'ids': ['a', 'b']}]
        with self.assertRaisesRegex(RuntimeError, 'exactly one body'):
            builder.app_specific(design('P15a')['ops'][-1])
        self.assertEqual(client.metadata, [])
