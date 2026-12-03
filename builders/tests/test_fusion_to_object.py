"""To Object must retain the face entity, direction and component ownership."""
import json
import unittest

import test_fusion as base


class ToObjectTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def test_f45_native_extent_and_component_ownership(self):
        spec = json.loads(base.SPEC.read_text())
        spec['recipes'] = [r for r in spec['recipes'] if r['id'] == 'F45']
        ns, rows, log, _, _ = self.execute(spec)
        self.assertEqual([r['id'] for r in rows], ['F45a', 'F45b'])
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
        extents = [c[1] for c in log if c[0] == 'extent' and isinstance(c[1], tuple) and c[1][0] == 'to']
        self.assertEqual(len(extents), 2)
        self.assertTrue(all(e[2] is False for e in extents))
        self.assertIsInstance(extents[0][1], base.mock.PlanarFace)
        self.assertIsInstance(extents[1][1], base.mock.CylinderFace)
        # Translation must preserve the cross-component face rather than substitute a plane/distance.
        translated = ns['translate'](spec['recipes'][0]['variants']['b']['ops'])
        children = translated['features'] if isinstance(translated, dict) else translated
        source = children[1]['recipe']['features'][-1]
        self.assertEqual(source['extent'], 'to_face')
        self.assertEqual(source['start'], 'profile')
        self.assertEqual(source['to_face']['component'], 'Target')
        self.assertEqual(source['to_face']['face']['normal'], '-X')

    def test_rejects_empty_component_target(self):
        spec = json.loads(base.SPEC.read_text())
        ops = next(r for r in spec['recipes'] if r['id'] == 'F45')['variants']['a']['ops']
        ops[-1]['to_face']['component'] = ''
        ns, _, _, _, _ = self.execute({'recipes': []})
        with self.assertRaises(ns['NotScripted']):
            ns['translate'](ops)
