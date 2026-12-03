"""F46 keeps its attribute edit after the three geometry features."""
import unittest
import test_fusion as base


class BodyAttributeTests(unittest.TestCase):
    def test_f46_translates_in_order(self):
        spec = base.json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'].startswith('F46')]
        self.assertEqual([r['id'] for r in rows], ['F46a', 'F46b', 'F46c'])
        scope = dict(json=base.json, math=base.emitter.math, re=base.emitter.re,
                     COMMON_SOURCE=base.emitter.COMMON_SOURCE,
                     COMMON_ACTIONS=base.emitter.COMMON_ACTIONS,
                     APPEARANCES=base.emitter.APPEARANCES)
        exec(base.emitter.CAM_RUNTIME + base.emitter.RUNTIME_FOOTER.split('\ndef clean_step', 1)[0], scope)
        for row, last in zip(rows, ['Appearance', 'BodyMaterial', 'BodyName']):
            features = scope['translate'](row['ops'])['features']
            # Hole is always placed on a point Sketch of its own (emit_fusion hole translation, unchanged by the merge).
            self.assertEqual([f['type'] for f in features], ['Sketch', 'Extrude', 'Fillet', 'Sketch', 'Hole', last])
        self.assertEqual(features[-1]['value'], 'F46 Body')
