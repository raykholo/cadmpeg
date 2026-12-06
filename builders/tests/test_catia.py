"""CATIA first-run macro generation and conservative coverage contracts."""
import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
import emit_catia
import version_guard


class CatiaTests(unittest.TestCase):
    def test_report_includes_every_design(self):
        rows = emit_catia.results()
        self.assertEqual([d['id'] for d in emit_catia.designs()], [r['id'] for r in rows])
        self.assertTrue(all(r['status'] == 'not_scripted' and r['error'] for r in rows))

    def test_guarded_geometry_and_readback(self):
        source = next(iter(emit_catia.emit().values()))
        for did in ('P01a', 'P01b'):
            self.assertIn('Sub Run_'+did+'()', source)
            self.assertIn('WriteResult "'+did+'", "failed", stage', source)
        for token in ('Documents.Add("Part")', 'Factory2D', 'AddNewPad',
                      'measured.Volume', 'Bodies.Count', 'Topology.Face',
                      'Topology.Vertex', 'measured.GetPoint', 'Bounding box mismatch',
                      'results.json', 'Err.Description'):
            self.assertIn(token, source)
        self.assertEqual(source.count('Set edge = factory.CreateLine('), 8)
        self.assertIn('CheckBlock doc, 6000, 10', source)
        self.assertIn('CheckBlock doc, 7200, 12', source)

    def test_version_and_determinism(self):
        version_guard.parse_version(emit_catia.BUILDER_VERSION)
        self.assertEqual(emit_catia.emit(), emit_catia.emit())
        self.assertIn(emit_catia.BUILDER_VERSION, next(iter(emit_catia.emit().values())))
