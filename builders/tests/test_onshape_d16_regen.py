"""Drawing companions must use the same valid pattern selection as their models."""
import copy
import unittest
from test_onshape import build, params
from test_onshape_drawings import build as drawing_build, design


class PatternRegenerationTest(unittest.TestCase):
    def test_companion_and_standalone_post_the_same_pattern(self):
        row, client = build('P08a')
        self.assertEqual(row['status'], 'ok')
        standalone, = [f for f in client.features if f['featureType'] == 'circularPattern']
        row, drawing, _ = drawing_build(design('D16a'))
        self.assertEqual(row['status'], 'ok')
        companion, = [b['feature'] for m, p, b in drawing.sent
                       if m == 'POST' and p.endswith('/features') and b['feature']['featureType'] == 'circularPattern']
        left, right = copy.deepcopy(standalone['parameters']), copy.deepcopy(companion['parameters'])
        # The drawing creates its tab first, shifting mock feature identifiers.
        for parameters in (left, right):
            seed = next(p for p in parameters if p['parameterId'] == 'instanceFunction')
            self.assertEqual(len(seed['featureIds']), 1)
            seed['featureIds'] = ['seed hole']
        self.assertEqual(left, right)
        axis = params(standalone)['axis']['queries'][0]['queryString']
        self.assertIn('GeometryType.CYLINDER', axis)
        self.assertIn('EntityType.FACE', axis)

    def test_old_circle_axis_is_rejected(self):
        _, client = build('P08a')
        pattern, = [copy.deepcopy(f) for f in client.features if f['featureType'] == 'circularPattern']
        query = params(pattern)['axis']['queries'][0]
        query['queryString'] = query['queryString'].replace('GeometryType.CYLINDER', 'GeometryType.CIRCLE').replace('EntityType.FACE', 'EntityType.EDGE')
        self.assertEqual(client.status(pattern), 'ERROR')
