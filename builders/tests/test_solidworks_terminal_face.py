"""A terminal face must stay selected as an end reference, never become a blind depth."""
import unittest
from builders.tests.test_solidworks import source_spec, runtime, lint_vba


class TerminalFaceTests(unittest.TestCase):
    def test_p19_keeps_native_terminal_reference(self):
        scope, artifacts = runtime(source_spec())
        design = next(d for d in scope['DESIGNS'] if d['id'] == 'P19a')
        scope['preflight'](design)
        self.assertEqual(design['ops'][-1]['extent'], 'to_face')
        self.assertNotIn('distance', design['ops'][-1])
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('FeatureCut4(True, False, False, 4, 0,', macro)
        self.assertIn("resolve(doc, op['to_face']), True, 1", artifacts['builders/dist/solidworks/build_solidworks.py'])
        lint_vba(macro)
