"""W07 mixed construction and normal sketch geometry in both routes."""
import json
import re
from pathlib import Path
from builders.gen import core, emit_solidworks
from builders.tests.test_solidworks_round4 import Round4Base

ROOT = Path(__file__).resolve().parents[2]


class ConstructionGeometry(Round4Base):
    def test_python_controlled_save(self):
        rows, app, entries = self.build(['W07a'], '34.4.0')
        self.assertEqual(rows['W07a']['status'], 'ok', rows)
        records = [c[1:] for c in app.calls if c[0] == 'ConstructionGeometry']
        # The mock records only construction sets: the construction line, circle and arc, never the normal line.
        self.assertEqual(sorted(records), [('Arc', True), ('Circle', True), ('Line', True)])
        self.assertEqual(sum(c[0] == 'CreateLine' for c in app.calls), 2)
        self.assertEqual(sum(c[0] == 'CreateCircleByRadius' for c in app.calls), 1)
        self.assertEqual(sum(c[0] == 'Create3PointArc' for c in app.calls), 1)
        key = json.loads((ROOT / 'expect.json').read_text())['files']['W07a']
        self.assertEqual(key, dict(volume=12000, bbox=[[-20, -15, 0], [20, 15, 10]]))
        design = next(d for d in self.designs if d['id'] == 'W07a')
        self.assertEqual([o['plane'] for o in design['ops'] if o['kind'] == 'sketch'], ['XY', 'XZ'])

    def test_vba(self):
        vb = emit_solidworks.emit(core.load_spec('solidworks'))['builders/dist/solidworks/FixtureBuilder.bas']
        number = re.search(r'Case (\d+): DesignId = "W07a"', vb).group(1)
        body = vb.split('Private Sub Build' + number + '()', 1)[1].split('End Sub', 1)[0]
        lines = [re.sub(r'^\d+ +', '', line.strip()) for line in body.splitlines()]
        assignments = [line for line in lines if line.startswith('segment.ConstructionGeometry = ')]
        self.assertEqual(assignments, ['segment.ConstructionGeometry = True'] * 3 + ['segment.ConstructionGeometry = False'])
        for method in ('CreateLine', 'CreateCircleByRadius', 'Create3PointArc'):
            self.assertIn('doc.SketchManager.' + method + '(', body)
