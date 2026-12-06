"""Scope flags must change the target bodies without changing the cut extent."""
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
