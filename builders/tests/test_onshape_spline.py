"""Pin the native fit-point sketch and the cached flat-spiral boundary."""
import math
import unittest
from unittest import mock
from test_onshape import Recorder, build, design, params, runtime, SPECS
import onshape_com


class SplineTest(unittest.TestCase):
    def test_closed_fit_points_and_following_extrude(self):
        row = design('X09a')
        self.assertNotIn('not_scripted', row)
        client = Recorder(row)
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        builder.app_specific(row['ops'][0])
        sketch = client.features[0]
        self.assertEqual(sketch, {
            'btType': 'BTMSketch-151', 'featureType': 'newSketch', 'name': 'Spline sketch 1',
            'parameters': [runtime.qlist('sketchPlane', [runtime.ids_query(runtime.PLANE_IDS['XY'])])],
            'entities': [{'btType': 'BTMSketchCurve-4', 'entityId': 'e1', 'geometry': {
                'btType': 'BTCurveGeometryInterpolatedSpline-116',
                'interpolationPoints': [-.02, 0., 0., -.01, .02, 0., 0., .01, -.02, 0.], 'isPeriodic': True}}],
            'constraints': []})
        builder.extrude(row['ops'][1])
        self.assertEqual(client.features[1], {
            'btType': 'BTMFeature-134', 'featureType': 'extrude', 'name': 'Extrude 2',
            'parameters': [runtime.enum('bodyType', 'ExtendedToolBodyType', 'SOLID'),
                           runtime.enum('operationType', 'NewBodyOperationType', 'NEW'),
                           runtime.qlist('entities', [{'btType': 'BTMIndividualSketchRegionQuery-140', 'featureId': 'F1'}]),
                           runtime.enum('endBound', 'BoundingType', 'BLIND'),
                           runtime.boolean('oppositeDirection', False), runtime.qty('depth', '5.0 mm')]})

    def test_closed_spline_builds_with_its_extrude(self):
        row, client = build('X09a')
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertEqual([f['featureType'] for f in client.features], ['newSketch', 'extrude'])

    def test_periodic_spline_with_open_points_forms_no_region(self):
        # The payload Onshape answered with a sketch WARNING and an extrude ERROR: periodic, last point not repeated.
        row = design('X09a')
        client = Recorder(row)
        real = runtime.fit_spline

        def open_points(eid, pts, closed):
            ent = real(eid, pts, closed)
            ent['geometry']['interpolationPoints'] = ent['geometry']['interpolationPoints'][:-2]
            return ent
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        with mock.patch.object(runtime, 'fit_spline', open_points):
            builder.app_specific(row['ops'][0])
        self.assertEqual(client.features[0]['entities'][0]['geometry']['interpolationPoints'],
                         [-.02, 0., 0., -.01, .02, 0., 0., .01])
        self.assertEqual(builder.log[-1]['status'], 'WARNING')
        with self.assertRaisesRegex(RuntimeError, 'ERROR'):
            builder.extrude(row['ops'][1])

    def test_region_needs_a_closed_loop(self):
        def spline(pts, periodic):
            return {'btType': 'BTMSketchCurve-4', 'entityId': 's', 'geometry': {
                'btType': 'BTCurveGeometryInterpolatedSpline-116',
                'interpolationPoints': [c for p in pts for c in p], 'isPeriodic': periodic}}
        a, b, c = (0., 0.), (.01, .01), (.02, 0.)
        self.assertTrue(onshape_com.has_closed_loop([spline([a, b, c, a], True)]))
        self.assertFalse(onshape_com.has_closed_loop([spline([a, b, c], True)]))
        self.assertFalse(onshape_com.has_closed_loop([spline([a, b, c], False)]))
        # An open spline closed by a line between its ends bounds a region; a line that misses an end does not.
        self.assertTrue(onshape_com.has_closed_loop([spline([a, b, c], False), runtime.line('l', (20., 0.), (0., 0.))]))
        self.assertFalse(onshape_com.has_closed_loop([spline([a, b, c], False), runtime.line('l', (20., 0.), (5., 0.))]))

    def test_open_spline_is_posted_as_given(self):
        ent = runtime.fit_spline('e', [(-25., 5.), (-15., 15.), (-5., 5.), (5., 15.)], False)
        self.assertEqual(ent['geometry'], {'btType': 'BTCurveGeometryInterpolatedSpline-116', 'isPeriodic': False,
                                           'interpolationPoints': [-.025, .005, -.015, .015, -.005, .005, .005, .015]})

    def test_spline_sketch_warning_is_accepted_and_recorded(self):
        row = design('X09a')
        client = Recorder(row)
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        builder.app_specific(row['ops'][0])
        self.assertEqual(builder.log[-1]['status'], 'WARNING')
        self.assertEqual(builder.log[-1]['accepted'], 'fit-point spline sketch WARNING')

    def test_a_plain_sketch_warning_still_fails(self):
        client = Recorder(design('P01a'))
        client.status = lambda feat: 'WARNING' if feat.get('featureType') == 'newSketch' else 'OK'
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        with self.assertRaises(RuntimeError):
            builder.run(design('P01a')['ops'][0])

    def test_server_messages_reach_error_and_log(self):
        for status in ('ERROR', 'WARNING'):
            with self.subTest(status=status):
                client = Recorder(design('P01a'))
                client.status = lambda feat: status
                client.feature_state = {'inactive': False, 'message': 'Spline cannot be solved',
                                        'notices': [{'message': 'Coincident fit points'}]}
                builder = runtime.Builder(client, 'd', 'w', 'e', [])
                with self.assertRaises(RuntimeError) as error:
                    builder.run(design('P01a')['ops'][0])
                for message in ('Spline cannot be solved', 'Coincident fit points', 'inactive'):
                    self.assertIn(message, str(error.exception))
                    self.assertIn(message, builder.log[-1]['detail'])
                self.assertTrue(str(error.exception).endswith(builder.log[-1]['detail']))

    def test_accepted_warning_records_server_message(self):
        client = Recorder(design('X09a'))
        client.feature_state = {'message': 'Spline has no region'}
        builder = runtime.Builder(client, 'd', 'w', 'e', [])
        builder.app_specific(design('X09a')['ops'][0])
        self.assertIn('Spline has no region', builder.log[-1]['detail'])
        self.assertEqual(builder.log[-1]['accepted'], 'fit-point spline sketch WARNING')

    def test_diagnostics_include_entity_status_and_are_bounded(self):
        detail = runtime.Builder.regeneration_detail({
            'featureState': {'inactive': False},
            'feature': {'solveStatus': 'FAILED', 'entities': [
                {'entityId': 'e1', 'status': 'ERROR', 'message': 'Bad fit point'}]}})
        for value in ('FAILED', 'e1', 'ERROR', 'Bad fit point'):
            self.assertIn(value, detail)
        self.assertEqual(len(runtime.Builder.regeneration_detail({
            'featureState': {'message': 'x' * 500}})), 400)
        self.assertEqual(runtime.Builder.regeneration_detail({
            'featureState': {'featureStatus': 'OK'}}), '')

    def test_spiral_has_no_cached_native_mode(self):
        # The cached helix spec has no flat path mode, so X10f is drawn as a fit-point spline instead.
        self.assertEqual(SPECS['helix']['pathType']['options'], ['TURNS', 'PITCH', 'TURNS_PITCH'])
        self.assertEqual(SPECS['helix']['endType']['options'], ['HEIGHT', 'END_POINT'])
        self.assertNotIn('not_scripted', design('X10f'))


class FlatSpiralTest(unittest.TestCase):
    """X10f: an Archimedean spiral r = 10 + 5 t / 2pi over 4 turns about +Y, on XZ, swept with the XY circle."""

    @classmethod
    def setUpClass(cls):
        row, cls.client = build('X10f')
        assert row['status'] == 'ok', row['error']

    def test_the_profile_sketch_is_only_the_circle(self):
        sketch = self.client.features[0]
        self.assertEqual(sketch['featureType'], 'newSketch')
        self.assertEqual([e['entityId'] for e in sketch['entities']], ['e1'])
        self.assertEqual(sketch['entities'][0]['geometry']['btType'], 'BTCurveGeometryCircle-115')

    def test_the_spiral_is_513_fit_points_on_xz(self):
        sketch = self.client.features[1]
        self.assertEqual(sketch['name'], 'Spiral sketch 2')
        self.assertEqual(params(sketch)['sketchPlane']['queries'], [runtime.ids_query(runtime.PLANE_IDS['XZ'])])
        entity, = sketch['entities']
        g = entity['geometry']
        self.assertEqual((entity['btType'], g['btType'], g['isPeriodic']),
                         ('BTMSketchCurve-4', 'BTCurveGeometryInterpolatedSpline-116', False))
        pts = g['interpolationPoints']
        self.assertEqual(len(pts), 2 * 513)  # 128 a turn over 4 turns, plus the end point
        # Front plane sketch coordinates (x, z) in meters: start at the circle center (10, 0, 0), end 4 pitches out.
        self.assertEqual(pts[:2], [0.01, 0.0])
        self.assertAlmostEqual(pts[-2], 0.03, places=12)
        self.assertAlmostEqual(pts[-1], 0.0, places=12)
        # Right-handed about +Y: from +X toward -Z first, and a quarter turn in at (0, 0, -11.25).
        self.assertLess(pts[3], 0.0)
        self.assertAlmostEqual(pts[2 * 32], 0.0, places=12)
        self.assertAlmostEqual(pts[2 * 32 + 1], -0.01125, places=12)

    def test_every_chord_stays_within_a_hundredth_of_the_spiral(self):
        pts, plane, bound = runtime.flat_spiral([10, 0, 0], design('X10f')['ops'][1]['params'])
        self.assertEqual((len(pts), plane), (513, 'XZ'))
        self.assertLess(bound, runtime.SPIRAL_CHORD_MM)
        self.assertAlmostEqual(bound, 0.00904, places=5)
        # The polyline through the fit points is within 0.06 mm of the spiral's length, 503.0917 mm.
        length = sum(math.dist(a, b) for a, b in zip(pts, pts[1:]))
        self.assertAlmostEqual(length, 503.04, places=2)

    def test_the_circle_is_swept_along_the_spline(self):
        sweep = self.client.features[2]
        self.assertEqual(sweep['featureType'], 'sweep')
        p = params(sweep)
        self.assertEqual(p['profiles']['queries'], [runtime.region('F1')])
        self.assertEqual(p['path']['queries'][0]['queryString'], 'query=sketchEntityQuery(makeId("F2"), EntityType.EDGE, "e1");')
        self.assertEqual((p['bodyType']['value'], p['operationType']['value']), ('SOLID', 'NEW'))
        self.assertNotIn('profileControl', p)

    def test_no_helix_feature_is_posted(self):
        self.assertEqual([f['featureType'] for f in self.client.features], ['newSketch', 'newSketch', 'sweep'])

    def test_other_x10_rows_keep_the_helix(self):
        for i in 'abcdeg':
            _, client = build('X10' + i)
            self.assertEqual([f['featureType'] for f in client.features], ['newSketch', 'helix', 'sweep'], i)
