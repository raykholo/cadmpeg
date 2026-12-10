"""Creo-only placement controls, without CAD execution."""
import json
import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
import core
import emit_creo


class CreoControlledSaves(unittest.TestCase):
    def test_geometry_and_edits(self):
        spec = core.load_spec(core.BUILDERS/'spec/recipes/creo.json')
        rows = list(core.iter_recipes(spec))
        keys = json.loads((core.BUILDERS.parent/'expect.json').read_text())['files']
        # recipes.html, Creo tool table: XY / XZ / YZ = FRONT / TOP / RIGHT.
        bounds = [([-20,-15,10],[20,15,20]), ([-20,-15,20],[20,15,30]),
                  ([-15,-20,10],[15,20,20]), ([-20,0,-15],[20,10,15]),
                  ([-20,0,-15],[20,10,15]), ([-15,0,-20],[15,10,20])]
        self.assertEqual([r['id'] for r in rows], ['R01a','R01b','R01c','R02a','R02b','R02c'])
        for r, box in zip(rows, bounds):
            self.assertEqual(r['expect'], keys[r['id']])
            self.assertEqual(r['expect']['bbox'], list(box))
            self.assertEqual(r['expect']['volume'], 40*30*10)
        for start, changed, expected in [(0,1,{'offset'}),(0,2,{'orientation_reference','direction'}),
                                          (3,4,{'delete_TOP'}),(3,5,{'section_rotation'})]:
            a, b = (rows[i]['ops'][0]['params'] for i in (start,changed))
            self.assertEqual({k for k in a if a[k]!=b[k]}, expected)

    def test_manual_kit_and_app_isolation(self):
        rows = [r for r in emit_creo.designs() if r['id'].startswith('R')]
        self.assertEqual(len(rows), 6)
        for row in rows:
            self.assertFalse(row['scripted'])
            self.assertEqual(row['why_not'], 'datum plane and orientation reference edits are made by hand in Creo; the builder records them as controlled saves')
            self.assertNotIn('single_change', row)
        for app in core.APPS:
            self.assertFalse(any(r['id'].startswith('R') for r in core.iter_recipes(core.load_spec(app))))
