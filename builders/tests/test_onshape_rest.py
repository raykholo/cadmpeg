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

    def test_edge_and_vertex_predicates_are_consuming_queries(self):
        b, c = self.builder()
        edge, vertex = b.resolve([('edge', {'through': [0, 0, 1], 'dir': 'Z'}),
                                  ('vertex', [0, 0, 2])])
        self.assertEqual(edge['ids'], [runtime.query_string(
            'qContainsPoint(qParallelEdges(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.EDGE), vector(0.0, 0.0, 1.0)), vector(0.0, 0.0, 1.0) * millimeter)')])
        self.assertEqual(vertex['ids'], [runtime.query_string(
            'qContainsPoint(qOwnedByBody(qAllModifiableSolidBodies(), EntityType.VERTEX), vector(0.0, 0.0, 2.0) * millimeter)')])
        self.assertEqual(c.calls, 0)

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

    def test_face_predicate_and_frame_follow_recipe(self):
        b, c = self.builder()
        row, = b.resolve([('face', {'contains': [5, 5, 0], 'normal': 'Z'})])
        self.assertIn('qContainsPoint(qUnion([qParallelPlanes(', row['ids'][0]['queryString'])
        self.assertIn('plane(vector(5.0, 5.0, 0.0) * millimeter, vector(0.0, 0.0, 1.0))', row['ids'][0]['queryString'])
        self.assertEqual(row['plane'], {'origin': [5, 5, 0], 'normal': [0, 0, 1], 'x': [0, 1, 0]})
        self.assertEqual(c.calls, 0)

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

    def test_circle_axis_retains_axis_origin_and_direction(self):
        b, c = self.builder()
        row, = b.resolve([('circle_axis', ([1, 0, 0], [0, 0, 1]))])
        self.assertIn('qCoaxial(qGeometry(', row['ids'][0]['queryString'])
        self.assertIn('line(vector(1.0, 0.0, 0.0) * millimeter, vector(0.0, 0.0, 1.0))', row['ids'][0]['queryString'])
        self.assertEqual(c.calls, 0)

    def test_curved_face_candidates_survive_planar_normal_filter(self):
        b, c = self.builder()
        row, = b.resolve([('face', {'contains': [2.5, 0, 10], 'normal': '+X'})])
        text = row['ids'][0]['queryString']
        self.assertIn('qSubtraction(', text)
        self.assertIn('GeometryType.PLANE', text)
        self.assertIn('vector(2.5, 0.0, 10.0) * millimeter', text)
        self.assertEqual(c.calls, 0)

    def test_circular_edge_pick_retains_point_and_geometry_type(self):
        b, c = self.builder()
        row, = b.resolve([('edge', {'through': [2.5, 0, 10], 'tangent': [0, 1, 0]})])
        self.assertIn('qContainsPoint(qGeometry(', row['ids'][0]['queryString'])
        self.assertIn('GeometryType.CIRCLE', row['ids'][0]['queryString'])
        self.assertIn('vector(2.5, 0.0, 10.0) * millimeter', row['ids'][0]['queryString'])
        self.assertEqual(c.calls, 0)

    def test_rest_singletons_keep_exactly_one_check(self):
        b, c = self.builder()
        b.geometry_selector = lambda kind, sel: {'ids': ['one', 'two']}
        with self.assertRaisesRegex(RuntimeError, 'matched 2 entities'):
            b.resolve([('face', {'contains': [0, 0, 0], 'normal': 'Z'})])
