"""Guarded mapkey generation and page orchestration contracts."""
import unittest
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'gen'))
import emit_creo

class MapkeyTest(unittest.TestCase):
    def test_generated_step_handshake_and_guards(self):
        page = emit_creo.emit()['builders/dist/creo/build_creo.html']
        self.assertNotIn('__MAPKEYS__', page)
        self.assertIn('await CreoJS.mapkeyStep', page)
        self.assertIn('state.model.Regenerate', page)
        self.assertIn('faces !== 6', page)
        self.assertIn('rectangle dimensions not confirmed', page)
        self.assertIn('opts.mapkeyFailed', page)
        self.assertIn("writeFileAsString('probe-results.json'", page)
        self.assertIn('scripted (unverified: first Creo run reports what failed)', page)

    def test_candidate_table_is_single_source(self):
        self.assertEqual(set(emit_creo.MAPKEYS), {'sketch', 'rectangle', 'extrude'})
        page = emit_creo.emit()['builders/dist/creo/build_creo.html']
        for command in emit_creo.MAPKEYS.values():
            self.assertIn(command, page)
