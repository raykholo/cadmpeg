"""CATIA generation and conservative coverage contracts."""
import re
import sys
import unittest
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
import emit_catia
import version_guard


class CatiaTests(unittest.TestCase):
    def test_report_includes_every_design(self):
        rows = emit_catia.results()
        self.assertEqual([d['id'] for d in emit_catia.designs()], [r['id'] for r in rows])
        for d, row in zip(emit_catia.designs(), rows):
            self.assertEqual(row['status'], 'not_scripted' if emit_catia.reason(d) else 'ok')
            if row['status'] == 'not_scripted':
                self.assertTrue(row['error'])

    def test_every_scripted_routine_has_readback(self):
        source = next(iter(emit_catia.emit().values()))
        scripted = [d for d in emit_catia.designs() if not emit_catia.reason(d)]
        routines = re.findall(r'Sub Run_(\w+)\(\)(.*?)End Sub', source, re.S)
        self.assertEqual(len(routines), len(scripted))
        for d in scripted:
            routine = dict(routines)[d['id']]
            call = 'CheckBlock doc, '+str(d['expect']['volume'])+', '+', '.join('Array('+', '.join(map(str, box))+')' for box in d['expect']['bbox'])+', 1'
            self.assertIn(call, routine)
            self.assertLess(routine.index(call), routine.index('doc.SaveAs'))
            self.assertIn('WriteResult "'+d['id']+'", "failed", stage', routine)
        runtime = source.split('Sub Run_')[0]
        self.assertNotRegex(runtime, r'expected(?:Lo|Hi)\s*=\s*Array\(')
        for token in ('measured.Volume', 'Bodies.Count <> bodies', 'measured.GetPoint',
                      'Bounding box mismatch', 'Volume mismatch', 'Body count mismatch',
                      'fs.CreateFolder output', 'fs.FileExists(output)', 'results.json'):
            self.assertIn(token, runtime)
        self.assertNotIn('must be empty', source)

    def test_expectations_come_from_recipe(self):
        d = deepcopy(emit_catia.designs()[0])
        d['expect'] = {'volume': 1234, 'bbox': [[-2, -3, -4], [8, 9, 10]]}
        with patch.object(emit_catia, 'designs', return_value=[d]):
            source = next(iter(emit_catia.emit().values()))
        self.assertIn('CheckBlock doc, 1234, Array(-2, -3, -4), Array(8, 9, 10), 1', source)

    def test_fillet_selection(self):
        source = next(iter(emit_catia.emit().values()))
        self.assertIn('matches <> 1 Then Err.Raise', source)
        self.assertIn('m.GetPointsOnCurve coords', source)
        self.assertIn('(coords(k)+coords(k+6))/2', source)   # straightness from the curve's own points
        self.assertNotIn('m.Length', source)
        for d in emit_catia.designs():
            if not emit_catia.reason(d) and any(o['type'] == 'fillet' for o in d['ops']):
                routine = source.split('Sub Run_'+d['id']+'()')[1].split('End Sub')[0]
                self.assertIn('FindEdge(doc, Array(', routine)
                self.assertIn('AddNewEdgeFilletWithConstantRadius', routine)

    def test_version_and_determinism(self):
        version_guard.parse_version(emit_catia.BUILDER_VERSION)
        self.assertEqual(emit_catia.emit(), emit_catia.emit())
        self.assertIn(emit_catia.BUILDER_VERSION, next(iter(emit_catia.emit().values())))
