"""SI REST endpoint contracts and deterministic topology selection, offline."""
import unittest

from test_onshape import runtime, design
from onshape_com import Application


class RestTest(unittest.TestCase):
    def builder(self, model=None):
        client = Application(model or design('P01a'))
        return runtime.Builder(client, 'd', 'w', 'e', []), client

    def test_boundingboxes_are_metres(self):
        b, c = self.builder({'expect': {'bbox': [[-10, 0, 2], [20, 30, 40]]}})
        status, box = c.call('GET', b.base + '/boundingboxes')
        self.assertEqual(status, 200)
        self.assertEqual(box, dict(lowX=-.01, lowY=0, lowZ=.002, highX=.02, highY=.03, highZ=.04))

    def test_massproperties_are_cubic_metres(self):
        b, c = self.builder({'expect': {'volume': 125000}})
        status, mass = c.call('GET', b.base + '/massproperties')
        self.assertEqual(status, 200)
        self.assertEqual(mass['bodies']['-all-']['volume'], [.000125] * 3)
        self.assertAlmostEqual(b.measure()[0]['volume'], 125000)
        self.assertEqual(c.featurescript_calls, 0)

    def test_bodydetails_line_segment_and_vertex_ids(self):
        topology = {'bodies': [{'id': 'solid', 'type': 'SOLID', 'faces': [],
            'vertices': [{'id': 'corner', 'point': {'x': 0, 'y': 0, 'z': .002}}],
            'edges': [{'id': 'upright', 'curve': {'type': 'LINE'}, 'geometry': {
                'startPoint': {'x': 0, 'y': 0, 'z': 0},
                'endPoint': {'x': 0, 'y': 0, 'z': .002}}}]}]}
        b, c = self.builder({'bodydetails': topology})
        self.assertEqual(c.call('GET', b.base + '/bodydetails'), (200, topology))
        self.assertEqual(b.resolve([('edge', {'through': [0, 0, 1], 'dir': 'Z'}),
                                    ('vertex', [0, 0, 2])]),
                         [{'ids': ['upright']}, {'ids': ['corner']}])
        with self.assertRaisesRegex(RuntimeError, 'matched 0'):
            b.resolve([('edge', {'through': [0, 0, 3], 'dir': 'Z'})])
        self.assertEqual(c.featurescript_calls, 0)

    def test_rest_cache_invalidates_on_add_and_remove(self):
        b, c = self.builder()
        first = b.measure()
        first[0]['volume'] = -1
        # REST cache is independent of returned JSON.
        self.assertNotEqual(b.rest('massproperties')['bodies']['-all-']['volume'][0], -1)
        fid = b.add(runtime.feature('extrude', 'Probe', []))
        b.measure()
        b.remove(fid)
        b.measure()
        self.assertEqual(sum(path.endswith('/boundingboxes') for _, path in c.log), 3)
