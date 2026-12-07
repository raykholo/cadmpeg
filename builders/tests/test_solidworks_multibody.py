"""Scope flags must change the target bodies without changing the cut extent."""
import re
import unittest
from types import SimpleNamespace
from builders.gen import core, emit_solidworks


class MultiBodyCutTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.outputs = emit_solidworks.emit(core.load_spec('solidworks'))
        cls.runtime = {'__name__': 'scope_test'}
        exec(cls.outputs['builders/dist/solidworks/build_solidworks.py'], cls.runtime)

    def test_scope_flags_and_body_selection(self):
        for scope, flags in [('all', (False, True)), ('second', (True, False))]:
            with self.subTest(scope=scope):
                calls, selections = [], []
                body = SimpleNamespace(Select2=lambda append, data: selections.append((append, data.Mark)) or True)
                profile = SimpleNamespace(Select2=lambda *args: True)
                second = SimpleNamespace(GetFaces=lambda: [SimpleNamespace(GetBody=lambda: body)])
                doc = SimpleNamespace(
                    ClearSelection2=lambda *args: None,
                    FeatureManager=SimpleNamespace(FeatureCut4=lambda *args: calls.append(args) or profile),
                    SelectionManager=SimpleNamespace(CreateSelectData=lambda: SimpleNamespace(Mark=0)))
                builder = self.runtime['Builder'](None, doc)
                builder.last = profile
                builder.refs['second'] = second
                builder.apply(dict(kind='extrude', op='cut', extent='through_all', direction='-', body_scope=scope))
                self.assertEqual(calls[0][3], 1)  # swEndCondThroughAll
                self.assertEqual(calls[0][18:20], flags)
                self.assertEqual(selections, [(True, 8)] if scope == 'second' else [])

    def test_twins_have_distinct_analytic_answers(self):
        designs = {d['id']: d for d in core.iter_recipes(core.load_spec('solidworks'))}
        for twin, volume, faces in [('a', 3500, 16), ('b', 3750, 14)]:
            d = designs['P20'+twin]
            self.assertEqual(d['expect']['volume'], volume)
            self.assertEqual(d['expect']['faces'], faces)
            self.assertEqual(d['expect']['solids'], 2)
            self.assertEqual(d['ops'][3]['op'], 'new')
        vb = self.outputs['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('SelectCutBody Ref("second")', vb)
        self.assertIn('selection.Mark = 8', vb)

    def test_cut_direction_follows_the_recipe_against_featurecut4s_default(self):
        """FeatureCut4 cuts against the sketch normal unless reversed: '-' keeps the default, '+' reverses.

        P18a and P20a/P20b sent the reversed flag for '-' and SolidWorks 2027 returned no feature (batch 60):
        their profiles sit on the top face, so a reversed cut found no material.
        """
        for direction, reverse in [('-', False), ('+', True)]:
            with self.subTest(direction=direction):
                calls = []
                profile = SimpleNamespace(Select2=lambda *args: True)
                doc = SimpleNamespace(
                    ClearSelection2=lambda *args: None,
                    FeatureManager=SimpleNamespace(FeatureCut4=lambda *args: calls.append(args) or profile))
                builder = self.runtime['Builder'](None, doc)
                builder.last = profile
                builder.apply(dict(kind='extrude', op='cut', extent='distance', distance=5, direction=direction))
                self.assertIs(calls[0][2], reverse)
        vb = self.outputs['builders/dist/solidworks/FixtureBuilder.bas']
        for design in ('P18a', 'P20a', 'P20b', 'W02f', 'W02g'):
            with self.subTest(design=design):
                number = re.search(r'Case (\d+): DesignId = "' + design + '"', vb).group(1)
                body = vb.split('Private Sub Build' + number + '()', 1)[1].split('End Sub', 1)[0]
                self.assertRegex(body, r'FeatureCut4\(True, False, False, ')
