"""SI REST endpoint contracts and deterministic topology selection, offline."""
import unittest

from test_onshape import runtime, design
from onshape_com import Application


class RestTest(unittest.TestCase):
    def builder(self, model=None):
        client = Application(model or design('P01a'))
        return runtime.Builder(client, 'd', 'w', 'e', []), client

    def test_default_plane_and_origin_are_consuming_feature_queries(self):
        b, c = self.builder()
        rows = b.resolve([('plane', 'Right'), ('origin', None)])
        self.assertEqual(rows[0]['ids'], [runtime.query_string(
            'qCreatedBy(makeId("Right"), EntityType.FACE)')])
        self.assertEqual(rows[1]['ids'], [runtime.query_string(
            'qCreatedBy(makeId("Origin"), EntityType.VERTEX)')])
        self.assertEqual(c.calls, 0)

    def test_offset_plane_frame_follows_definition(self):
        b, c = self.builder()
        fid, ids, plane = b.construction_plane('YZ', 12)
        self.assertEqual(plane, {'origin': [12, 0, 0], 'normal': [1, 0, 0], 'x': [0, 0, 1]})
        self.assertEqual(ids, [runtime.query_string(
            'qCreatedBy(makeId("%s"), EntityType.FACE)' % fid)])
        self.assertFalse(any(path.endswith('/featurescript') for _, path in c.log))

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
        self.assertEqual(len([p for _, p in c.log if p.endswith("/featurescript")]), 0)

    def test_rest_cache_invalidates_on_add_and_remove(self):
        b, c = self.builder()
        first = b.rest('massproperties')
        first['bodies']['-all-']['volume'][0] = -1
        # REST cache is independent of returned JSON.
        self.assertNotEqual(b.rest('massproperties')['bodies']['-all-']['volume'][0], -1)
        fid = b.add(runtime.feature('extrude', 'Probe', []))
        b.rest('massproperties')
        b.remove(fid)
        b.rest('massproperties')
        self.assertEqual(sum(path.endswith('/massproperties') for _, path in c.log), 3)

    def test_measurement_uses_rest_and_caches_centroid(self):
        b, c = self.builder({'expect': {'volume': 125000, 'bbox': [[0, 0, 0], [50, 50, 50]]}})
        measured, library = b.measure()
        self.assertEqual(library, 'REST')
        self.assertEqual(measured['volume'], 125000)
        self.assertEqual(measured['centroid'], [25, 25, 25])
        calls = c.calls
        self.assertEqual(b.measure()[0], measured)
        self.assertEqual(c.calls, calls)
        self.assertEqual(len([p for _, p in c.log if p.endswith("/featurescript")]), 0)

    def test_planar_face_containment_uses_trimmed_boundary(self):
        points = [[0, 0, 0], [.01, 0, 0], [.01, .01, 0], [0, .01, 0]]
        edges = [{'id': str(i), 'curve': {'type': 'LINE'},
                  'geometry': {'startPoint': a, 'endPoint': points[(i+1) % 4]}}
                 for i, a in enumerate(points)]
        face = {'id': 'top', 'surface': {'type': 'PLANE', 'origin': points[0],
                'directionOrientedWithFace': [0, 0, 1]},
                'loops': [{'coedges': [{'edgeId': str(i)} for i in range(4)]}]}
        b, c = self.builder({'bodydetails': {'bodies': [
            {'type': 'SOLID', 'id': 'body', 'faces': [face], 'edges': edges}]}})
        self.assertEqual(b.resolve([('face', {'contains': [5, 5, 0], 'normal': 'Z'})])[0]['ids'], ['top'])
        with self.assertRaisesRegex(RuntimeError, 'matched 0'):
            b.resolve([('face', {'contains': [15, 5, 0], 'normal': 'Z'})])
        self.assertEqual(len([p for _, p in c.log if p.endswith("/featurescript")]), 0)


    def test_feature_queries_preserve_selector_predicates(self):
        b, c = self.builder()
        selectors = [('sketch_edge', ('sk1', 'e2')),
                     ('region', ('sk1', [1, 2, 3])),
                     ('created', ('sweep1', 'EDGE'))]
        rows = b.resolve(selectors)
        queries = [runtime.ids_query(r['ids'])['queryString'] for r in rows]
        self.assertEqual(queries[0], 'query=sketchEntityQuery(makeId("sk1"), EntityType.EDGE, "e2");')
        self.assertEqual(queries[1], 'query=qContainsPoint(qSketchRegion(makeId("sk1")), vector(1.0, 2.0, 3.0) * millimeter);')
        self.assertEqual(queries[2], 'query=qCreatedBy(makeId("sweep1"), EntityType.EDGE);')
        self.assertEqual(len([p for _, p in c.log if p.endswith("/featurescript")]), 0)

    def test_bounds_select_only_solid_parts(self):
        b, c = self.builder({'bodydetails': {'bodies': [
            {'id': 'solid', 'type': 'SOLID'}, {'id': 'flat', 'type': 'SHEET'}]}})
        result, _ = b.measure()
        self.assertFalse(result['tight'])
        paths = [path for _, path in c.log if path.endswith('/boundingboxes')]
        self.assertEqual(paths, ['/parts/d/d/w/w/e/e/partid/solid/boundingboxes'])

    def test_circle_axis_uses_rest_direction_and_original_tolerances(self):
        b, c = self.builder({'bodydetails': {'bodies': [{
            'id': 'solid', 'type': 'SOLID', 'edges': [
                {'id': 'circle', 'curve': {'type': 'CIRCLE',
                 'direction': [0, 0, 1], 'origin': [0, 0, .01]}}]}]}})
        row, = b.resolve([('circle_axis', ([0, 0, 0], [0, 0, 1]))])
        self.assertEqual(row['ids'], ['circle'])
        self.assertEqual(len([p for _, p in c.log if p.endswith("/featurescript")]), 0)
        row, = b.resolve([('circle_axis', ([1, 0, 0], [0, 0, 1]))])
        self.assertEqual(row['ids'], [])
