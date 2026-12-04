"""Pin the native fit-point sketch and the cached flat-spiral boundary."""
import unittest
from test_onshape import Recorder, design, runtime, SPECS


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
                'interpolationPoints': [-.02, 0., 0., -.01, .02, 0., 0., .01], 'isPeriodic': True}}],
            'constraints': []})
        builder.extrude(row['ops'][1])
        self.assertEqual(client.features[1], {
            'btType': 'BTMFeature-134', 'featureType': 'extrude', 'name': 'Extrude 2',
            'parameters': [runtime.enum('bodyType', 'ExtendedToolBodyType', 'SOLID'),
                           runtime.enum('operationType', 'NewBodyOperationType', 'NEW'),
                           runtime.qlist('entities', [{'btType': 'BTMIndividualSketchRegionQuery-140', 'featureId': 'F1'}]),
                           runtime.enum('endBound', 'BoundingType', 'BLIND'),
                           runtime.boolean('oppositeDirection', False), runtime.qty('depth', '5.0 mm')]})

    def test_spiral_has_no_cached_native_mode(self):
        self.assertEqual(SPECS['helix']['pathType']['options'], ['TURNS', 'PITCH', 'TURNS_PITCH'])
        self.assertEqual(SPECS['helix']['endType']['options'], ['HEIGHT', 'END_POINT'])
        self.assertIn('finite fit-point spline', design('X10f')['not_scripted'])
