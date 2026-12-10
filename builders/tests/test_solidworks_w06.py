"""W06 controlled sketch visibility saves and the BlankSketch contract."""
import json
import re
import unittest
from pathlib import Path
from builders.gen import core, emit_solidworks
from builders.tests.test_solidworks_round4 import Round4Base

ROOT = Path(__file__).resolve().parents[2]


class Visibility(Round4Base):
    def test_controlled_saves(self):
        key = json.loads((ROOT / 'expect.json').read_text())['files']
        for letter, names in [('a', []), ('b', ['HiddenSketch']), ('c', ['ShownSketch', 'HiddenSketch'])]:
            rows, app, entries = self.build(['W06' + letter], '34.4.0')
            self.assertEqual(rows['W06' + letter]['status'], 'ok', rows)
            self.assertEqual([c[1] for c in app.calls if c[0] == 'BlankSketch'], names)
            self.assertEqual(key['W06' + letter], key['S02a'])

    def test_missing_or_non_sketch_reference_is_not_scripted(self):
        design = next(d for d in self.designs if d['id'] == 'W06b')
        for name in ('missing', 'base'):
            op = dict(kind='app_specific', app='solidworks', op='hide_sketch', params={'sketch': name})
            with self.assertRaisesRegex(self.scope['NotScripted'], 'earlier sketch'):
                self.scope['preflight'](dict(design, ops=design['ops'][:1] + [op]))

    def test_vba(self):
        vb = emit_solidworks.emit(core.load_spec('solidworks'))['builders/dist/solidworks/FixtureBuilder.bas']
        number = re.search(r'Case (\d+): DesignId = "W06b"', vb).group(1)
        body = vb.split('Private Sub Build' + number + '()', 1)[1].split('End Sub', 1)[0]
        lines = [re.sub(r'^\d+ +', '', line.strip()) for line in body.splitlines()]
        # Every call carries the builder's step label and time-budget check; the order of the calls themselves is what is pinned.
        lines = [line for line in lines if not line.startswith('stepLabel = ') and line != 'BudgetCheck']
        start = lines.index('Set feature = Ref("HiddenSketch")')
        self.assertEqual(lines[start:start+6], ['Set feature = Ref("HiddenSketch")', 'doc.ClearSelection2 True',
            'SelectFeature feature, False, 0, "sketch to hide", "SKETCH"', 'doc.BlankSketch',
            'doc.ClearSelection2 True', 'Set feature = lastFeature'])
