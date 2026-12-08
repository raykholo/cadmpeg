"""Two-body cuts measured from REST payloads rather than the answer key.

The old XY offset frame maps (x,y) to (y,-x). Posted on Top-aligned
axes, the cut becomes x=15..25, y=-15..15: only the positive block
intersects, by 5*15*10=750. All bodies and second-only therefore both
leave 4000-750=3250. Correct axes remove 5*5*10 per selected block:
4000-500=3500 for a; 4000-250=3750 for b. Scope and direction were
already encoded correctly; it was the profile placement that lost the
observable difference between the variants.
"""
import unittest
from unittest.mock import patch
from test_onshape import build, params, runtime
from test_onshape import SPECS, spec_errors


class P20Test(unittest.TestCase):
    def test_scoped_through_all_cut(self):
        for twin, volume in [('a', 3500), ('b', 3750)]:
            row, client = build('P20' + twin)
            self.assertEqual(row['status'], 'ok', row['error'])
            self.assertAlmostEqual(client.measure()['volume'], volume)
            cut = [f for f in client.features if f['featureType'] == 'extrude'][-1]
            p = params(cut)
            self.assertEqual(p['operationType']['value'], 'REMOVE')
            self.assertEqual(p['endBound']['value'], 'THROUGH_ALL')
            self.assertTrue(p['oppositeDirection']['value'])
            self.assertEqual(p['defaultScope']['value'], twin == 'a')
            self.assertEqual(spec_errors(cut['parameters'], SPECS['extrude'], twin), [])

    def test_old_rotated_offset_frame_removes_750_from_second_block(self):
        original = runtime.Builder.construction_plane

        def old_frame(builder, *args, **kwargs):
            fid, ids, plane = original(builder, *args, **kwargs)
            return fid, ids, dict(plane, x=[0, 1, 0])

        with patch.object(runtime.Builder, 'construction_plane', old_frame):
            for twin in 'ab':
                row, client = build('P20' + twin)
                self.assertAlmostEqual(client.measure()['volume'], 3250)
                self.assertEqual(row['status'], 'failed')
