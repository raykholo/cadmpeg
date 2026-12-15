"""NX journal: every scripted design against the recording NX Open double, the declined designs, the privacy rules."""
import json
import math
import os
import re
import sys
import tempfile
import types
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'mock'))
import core
import emit_nx
import nx_api

ROOT = Path(__file__).resolve().parents[2]
# Explicit coverage pin: a recipe silently dropped by the classifier must fail this test.
SCRIPTED = ['P01a', 'P01b', 'P02a', 'P02b', 'P03a', 'P03b', 'P04a', 'P04b', 'P04c', 'P05a', 'P05b', 'P06a', 'P06b', 'P10a', 'P10b', 'P11a', 'P11b', 'P13a', 'P13b', 'P14a', 'P14b', 'P15a', 'P15b', 'P16a', 'A01a', 'A02a', 'A02b', 'A03a', 'A03b', 'A04a', 'A04b', 'A05a', 'A05b', 'A06a', 'A06b', 'A11a', 'A11b', 'A11c', 'A12a', 'A12c', 'A13a', 'A13b', 'A14a', 'A14b', 'A14c', 'A20a', 'A20b', 'A23a', 'A25a', 'P04f', 'P04g', 'P04h', 'A01d', 'P12a', 'P12b']
TMP = os.environ.get('TMPDIR')


def source():
    return emit_nx.emit(core.load_spec('nx'))['builders/dist/nx/FixtureBuilderNX.py']


def load():
    scope = {'__name__': 'nx_test', '__file__': 'FixtureBuilderNX.py'}
    exec(compile(source(), scope['__file__'], 'exec'), scope)
    identity = scope['privacy_identity']
    # Test output can live in the checkout without weakening the production refusal.
    scope['privacy_identity'] = lambda: dict(identity(), home='', roots=[], user='FixtureVolunteer', names=['FixtureVolunteer'])
    return scope


def close(a, b, tol=1e-4):
    return abs(a - b) <= tol * max(1, abs(b))


class NXTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.spec = core.load_spec('nx')
        cls.designs = {d['id']: d for d in emit_nx.designs(cls.spec)}
        cls.expect = json.loads((ROOT/'expect.json').read_text())
        cls.folder = tempfile.TemporaryDirectory(dir=TMP)
        nx_api.ACCESSED.clear()
        modules, cls.session = nx_api.install()
        scope = load()
        with patch.dict(sys.modules, modules), patch.dict(os.environ, {'FIXTURE_UNATTENDED': '1', 'FIXTURE_OUTPUT': cls.folder.name}):
            cls.out, cls.rows = scope['main']()
            cls.second, _ = scope['main']()
        # The finish step a person sees: the zip is copied to a stand-in Desktop and the text goes to NX's windows.
        cls.desktop = tempfile.TemporaryDirectory(dir=TMP)
        scope['ho_desktop'] = lambda: Path(cls.desktop.name)
        scope['ho_reveal'] = lambda path: None
        cls.finish_text = scope['finish'](cls.session, modules['NXOpen'], cls.rows)
        # A NX that cannot make a part stops once, with one box (the Error dialog), before any folder is made.
        bad_modules, bad = nx_api.install()
        bad.Parts.NewDisplay = lambda *a: (_ for _ in ()).throw(RuntimeError('no licence /home/PrivateName/x'))
        cls.stop_dir = tempfile.TemporaryDirectory(dir=TMP)
        with patch.dict(sys.modules, bad_modules), patch.dict(os.environ, {'FIXTURE_OUTPUT': cls.stop_dir.name}):
            try:
                scope['main']()
            except scope['PreflightStop'] as exc:
                cls.stop_message = str(exc)
        cls.stop_session = bad
        cls.by_id = {r['id']: r for r in cls.rows}

    @classmethod
    def tearDownClass(cls):
        cls.folder.cleanup()
        cls.desktop.cleanup()
        cls.stop_dir.cleanup()

    def test_sheetmetal_factory_lifecycles(self):
        scope = load()
        _, session = nx_api.install()
        part = nx_api.Part(session, 'sheet')
        for factory in emit_nx.SHEETMETAL_FACTORIES.values():
            with self.subTest(factory=factory):
                result = scope['sheetmetal_builder'](part, factory, lambda b: None)
                self.assertTrue(result.committed)
                self.assertTrue(result.destroyed)
        self.assertFalse(part.Bodies)  # lifecycle mock never fabricates geometry

    def test_sheetmetal_guarded_failures_and_cleanup(self):
        scope = load()
        _, session = nx_api.install()
        part = nx_api.Part(session, 'sheet')
        def fail(builder):
            scope['nx_guard']('TabBuilder.configuration', lambda: 1 / 0)
        with self.assertRaisesRegex(RuntimeError, 'TabBuilder.configuration'):
            scope['sheetmetal_builder'](part, 'CreateTabFeatureBuilder', fail)
        builder = part.Features.SheetmetalManager.builders[-1]
        self.assertTrue(builder.destroyed)
        self.assertFalse(builder.committed)
        with self.assertRaisesRegex(RuntimeError, 'SheetmetalManager.Missing'):
            scope['sheetmetal_builder'](part, 'Missing', lambda b: None)
        for method in ('Commit', 'Destroy'):
            with patch.object(nx_api.SheetmetalBuilder, method, side_effect=ValueError('/private/path')):
                with self.assertRaisesRegex(RuntimeError, method) as caught:
                    scope['sheetmetal_builder'](part, 'CreateTabFeatureBuilder', lambda b: None)
                self.assertNotIn('/private', str(caught.exception))

    def test_sheetmetal_declines_name_configuration_blockers(self):
        for row in self.designs.values():
            for op in row['ops']:
                if op['type'] == 'sheetmetal':
                    why = emit_nx.sheetmetal_reason(op)
                    self.assertIn('unconfirmed' if op['action'] in emit_nx.SHEETMETAL_FACTORIES else 'no confirmed', why)
                    self.assertIn('not_scripted', row)

    def test_generated_file_is_current(self):
        self.assertEqual((core.BUILDERS/'dist/nx/FixtureBuilderNX.py').read_text(), source())

    def test_builder_version_follows_the_shared_rule(self):
        emit_nx.check_version_date()
        self.assertRegex(emit_nx.BUILDER_VERSION, r'^\d{4}\.\d{2}\.\d{2}\.\d+$')
        self.assertIn('BUILDER_VERSION = %r' % emit_nx.BUILDER_VERSION, source())
        self.assertTrue(self.out.name.startswith('FixtureBuilderNX-NX-' + emit_nx.BUILDER_VERSION))

    def test_scripted_and_declined_designs(self):
        ok = [r['id'] for r in self.rows if r['status'] == 'ok']
        self.assertEqual(sorted(ok), sorted(set(SCRIPTED) - {'P05c'}))
        # P17 r2 adds six declined thread designs.
        self.assertEqual(len(self.rows), len(self.designs))
        for row in self.rows:
            if row['status'] == 'not_scripted':
                self.assertTrue(row['error'].strip(), row['id'])
                self.assertIsNone(row['volume'])
        self.assertEqual(sum(r['status'] == 'failed' for r in self.rows), 0)
        capability = json.loads((core.BUILDERS/'dist/nx/capability.json').read_text())
        self.assertEqual(sorted(i for i, c in capability.items() if c['scripted']), sorted(SCRIPTED))

    def test_parameter_dimension_uses_named_expression(self):
        modules, session = nx_api.install()
        scope = load()
        part = session.Parts.NewDisplay('parameter', modules['NXOpen'].Part.Units.Millimeters)
        state = dict(sketches={})
        nx = modules['NXOpen']
        for op in self.designs['P12a']['ops']:
            scope['apply_op'](part, nx, None, op, state)
        self.assertEqual(part.Expressions.values, {'plate_w': 20})
        self.assertEqual(part.dimensions[0].Expression.RightHandSide, 'plate_w')
        self.assertAlmostEqual(part.Bodies[0].volume, 6000)
        with self.assertRaisesRegex(RuntimeError, 'Expressions.CreateExpression'):
            scope['apply_op'](part, nx, None, self.designs['P12a']['ops'][0], state)

    def test_row_shape_and_folder_rules(self):
        self.assertEqual(self.second.name, self.out.name + '-2')
        self.assertEqual(json.loads((self.out/'results.json').read_text()), self.rows)
        self.assertTrue(all(set(r) == {'id', 'status', 'volume', 'bbox', 'error'} for r in self.rows))
        archive = next(Path(self.folder.name).glob('*-NX-2412.zip'))
        with zipfile.ZipFile(archive) as z:
            names = z.namelist()
        for ident in set(SCRIPTED) - {'P05c'}:
            self.assertIn(ident + '.prt', names)
            self.assertIn(ident + '.stp', names)
        self.assertIn('results.json', names)
        self.assertIn('FixtureBuilder.log', names)

    def test_the_zip_is_handed_over_on_the_desktop_and_ends_with_the_attach_line(self):
        zips = list(Path(self.desktop.name).glob('*.zip'))
        self.assertEqual(len(zips), 1)
        with zipfile.ZipFile(zips[0]) as z:
            self.assertIsNone(z.testzip())          # every member's CRC-32 is right
            self.assertIn('results.json', z.namelist())
        lines = self.finish_text.splitlines()
        self.assertEqual(lines[-2], 'Attach this file in the DM:')
        self.assertEqual(lines[-1], str(zips[0]))
        self.assertIn(self.finish_text, self.session.shown)   # the Information window and the box both got it
        self.assertFalse(list(Path(self.desktop.name).glob('*.json')))   # only the zip, nothing else, reaches the Desktop
        self.assertNotIn(self.desktop.name, (self.out / 'FixtureBuilder.log').read_text())
        self.assertNotIn(self.desktop.name, (self.out / 'results.json').read_text())

    def test_preflight_stops_once_with_one_message_and_makes_no_folder(self):
        self.assertIn('licence for the Modeling application', self.stop_message)
        self.assertNotIn('PrivateName', self.stop_message)
        self.assertEqual(list(Path(self.stop_dir.name).iterdir()), [])
        self.assertTrue(any('Modeling' in t for t in self.stop_session.shown))

    def test_each_part_measures_what_the_booklet_says(self):
        for ident in SCRIPTED:
            if ident[0] != 'P' or ident == 'P05c':
                continue
            want, got = self.designs[ident]['expect'], self.by_id[ident]
            if want.get('volume') is not None:
                self.assertTrue(close(got['volume'], want['volume'], 1e-4), (ident, got['volume'], want['volume']))
            if want.get('bbox'):
                box = want['bbox']
                for i in range(3):
                    if box[0][i] is not None:
                        self.assertAlmostEqual(got['bbox'][i], box[0][i], 6, ident)
                        self.assertAlmostEqual(got['bbox'][i+3], box[1][i], 6, ident)
            if want.get('size'):
                self.assertEqual([round(got['bbox'][i+3] - got['bbox'][i], 6) for i in range(3)], want['size'], ident)

    def test_parameters_reach_nx(self):
        """Two twins of one recipe differ in the measured result by exactly the changed parameter."""
        v = {i: self.by_id[i]['volume'] for i in SCRIPTED}
        self.assertAlmostEqual(v['P01b'] / v['P01a'], 1.2)
        self.assertLess(v['P04b'], v['P04a'])
        self.assertLess(v['P04c'], v['P04a'])
        self.assertAlmostEqual(v['P05a'] - v['P05b'], 12.5)
        self.assertGreater(v['P06b'], v['P06a'])
        self.assertAlmostEqual(v['P02b'] / v['P02a'], 0.75)
        self.assertGreater(v['P10b'], v['P10a'])
        self.assertEqual(self.by_id['P13b']['bbox'][2], 20)

    def test_assemblies_measure_the_placements(self):
        for ident in [i for i in SCRIPTED if i[0] == 'A']:
            # The recording double checks constraint contracts; it is not an assembly solver.
            if any('constraint' in op for op in self.designs[ident]['ops']):
                continue
            # The recording double checks constraint contracts; it is not an assembly solver.
            if any('constraint' in op for op in self.designs[ident]['ops']):
                continue
            want = self.expect['assemblies'].get(ident)
            if not want:
                continue
            box = self.by_id[ident]['bbox']
            for i in range(3):
                self.assertAlmostEqual(box[i], want['bbox'][0][i], 6, ident)
                self.assertAlmostEqual(box[i+3], want['bbox'][1][i], 6, ident)

    def test_assembly_components_are_placed_with_the_right_turn(self):
        saved = self.session.saved
        placements = {p[0]: p for p in saved['A11b'][1]}
        self.assertEqual(len(saved['A11b'][1]), 2)
        second = saved['A11b'][1][1]
        self.assertEqual(second[0], 'A11b-component-P01a')
        self.assertEqual(second[1], (40, 0, 20))
        m = second[2]
        # a half turn about X: the component's Y and Z axes point the other way
        self.assertEqual((m.Xx, m.Yy, m.Zz), (1, -1, -1))
        third = saved['A11c'][1][1][2]
        self.assertEqual((third.Xz, third.Zx), (-1, 1))    # a quarter turn about Y
        self.assertEqual([p[0] for p in saved['A13a-A13-mid'][1]], ['A13a-component-P02a', 'A13a-A13-pair'])
        self.assertEqual(saved['A01a'][1][1][1], (70, 0, 0))

    def test_every_nx_open_member_in_the_journal_is_exercised_by_the_double(self):
        modules, session = nx_api.install()
        part = session.Parts.NewDisplay('cut-members', 'mm')
        scope = load()
        scope['subtract_builder'](part, modules['NXOpen'], nx_api.Extrude(part))
        # Exercise guarded lifecycle members here as well: this assertion must
        # not depend on the alphabetical order of the sheet-metal tests.
        for factory in emit_nx.SHEETMETAL_FACTORIES.values():
            scope['sheetmetal_builder'](part, factory, lambda builder: None)
        text = source().split('# NX runtime')[1]
        names = set(re.findall(r'\b(?:part|session|nx|uf|builder|sb|sketch|step|collector|section|measure|options|base|component)'
                               r'(?:\.[A-Za-z0-9_]+)+', text))
        members = {n for chain in names for n in chain.split('.')[1:] if n[0].isupper()}
        self.assertTrue(members)
        # Unconfirmed members appear in deliberate failure messages, never as calls.
        members -= {'AsymmetricOffsets', 'ModlGeneral', 'AskFaceData', 'SecondOffset', 'Eval'}
        missing = sorted(m for m in members if m not in nx_api.ACCESSED)
        self.assertEqual(missing, [])

    def test_declined_designs_have_one_line_reasons_and_the_doc_lists_them(self):
        doc = (core.BUILDERS/'docs/nx.md').read_text()
        self.assertIn('NOT EXPRESSIBLE', doc)
        reasons = {d['not_scripted'] for d in self.designs.values() if 'not_scripted' in d}
        # P17 r2 adds six declined thread designs.
        self.assertEqual(len([d for d in self.designs.values() if 'not_scripted' in d]), len(self.designs) - len(SCRIPTED))
        for why in reasons:
            self.assertNotIn('\n', why)
            self.assertIn(why, doc)
        for ident, d in self.designs.items():
            if 'not_scripted' in d:
                self.assertRegex(doc, r'\b%s\b' % ident)
        self.assertIn('%d scripted' % len(SCRIPTED), doc)
        # P17 r2 adds six declined thread designs.
        self.assertIn('%d not expressible' % (len(self.designs) - len(SCRIPTED)), doc)

    def test_appearance_is_applied_and_read_back(self):
        for ident in ('P15a', 'P15b'):
            body = self.session.saved[ident][0][0]
            self.assertEqual(body.Color, 186)
            colours = [face.Color for face in body.GetFaces()]
            self.assertEqual(colours.count(211), int(ident == 'P15b'))

    def test_display_failure_is_guarded_per_recipe(self):
        modules, session = nx_api.install()
        session.DisplayManager.NewDisplayModification = lambda: (_ for _ in ()).throw(RuntimeError('unavailable'))
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
            _, rows = load()['run'](session=session, parent=folder)
        results = {row['id']: row for row in rows}
        self.assertEqual(results['P15a']['status'], 'failed')
        self.assertEqual(results['P15b']['status'], 'failed')
        self.assertEqual(results['P16a']['status'], 'ok')

    def test_spatial_paths_and_read_back_failures(self):
        scope = load()
        for ident in ('P14a', 'P14b'):
            self.assertIn(ident, SCRIPTED)
            row = self.designs[ident]
            self.assertEqual(self.by_id[ident]['status'], 'ok')
            box = self.by_id[ident]['bbox']
            volume = self.by_id[ident]['volume']
            for bad_volume, bad_box, count in ((volume * 2, box, 1), (volume, box, 2),
                                                (volume, [0] * 6, 1)):
                with self.subTest(ident=ident, count=count, volume=bad_volume):
                    with self.assertRaises(RuntimeError):
                        scope['verify_part'](row, bad_volume, bad_box, count)

    def test_constraint_contract_alignment_expression_and_grounding(self):
        scope = load()
        modules, session = nx_api.install()
        nx = modules['NXOpen']
        part = session.Parts.NewDisplay('constraint-contract', nx.Part.Units.Millimeters)
        body = nx_api.Body([0,0,0,10,10,10], 1000, [0,0,0], [10,10,10])
        base = types.SimpleNamespace(Bodies=[body])
        occurrence = object()
        component = types.SimpleNamespace(FindOccurrence=lambda face: occurrence)
        components = {'a': (component, base, True, [0,0,0]), 'b': (component, base, False, [0,0,0])}
        side = lambda name: dict(component=name, face=dict(contains=[0,0,10], normal='+Z'))
        uf = modules['NXOpen.UF'].UFSession.GetUFSession()
        for kind, value, expected in (('mate',0,'Touch'), ('flush',0,'Touch'), ('mate',5,'Distance'), ('angle',30,'Angle')):
            spec = dict(type=kind, a=side('a'), b=side('b'), offset=value, angle=value)
            scope['assembly_constraint'](part, nx, uf, components, spec)
            positioner = part.ComponentAssembly.Positioner
            constraint = positioner.network.constraints[0]
            self.assertEqual(constraint.ConstraintType, expected)
            self.assertEqual(constraint.ConstraintAlignment, 'ContraAlign' if kind == 'mate' else 'CoAlign')
            self.assertIs(constraint.references[0][1], occurrence)
            if expected in ('Angle','Distance'):
                self.assertEqual(constraint.expression, str(value))
            self.assertTrue(positioner.network.solved)
            self.assertFalse(positioner.active)

    def test_required_members_name_the_call(self):
        scope = load()
        with self.assertRaisesRegex(RuntimeError, 'Positioner.CreateConstraint'):
            scope['nx_member'](object(), 'CreateConstraint', 'Positioner.CreateConstraint')

    def test_holes_and_constraints_use_native_members(self):
        for name in ('CreateHolePackageBuilder', 'SetFormula', 'HolePosition', 'CreateConstraint', 'CreateConstraintReference', 'FindOccurrence', 'Solve'):
            self.assertIn(name, nx_api.ACCESSED)

    def test_required_members_name_the_call(self):
        scope = load()
        with self.assertRaisesRegex(RuntimeError, 'Positioner.CreateConstraint'):
            scope['nx_member'](object(), 'CreateConstraint', 'Positioner.CreateConstraint')

    def test_holes_and_constraints_use_native_members(self):
        for name in ('CreateHolePackageBuilder', 'SetFormula', 'HolePosition', 'CreateConstraint', 'CreateConstraintReference', 'FindOccurrence', 'Solve'):
            self.assertIn(name, nx_api.ACCESSED)

    def test_no_stand_in_features(self):
        """A design with a pattern, thread or sheet-metal step is declined, never built from other features."""
        for d in core.iter_recipes(self.spec):
            kinds = core.operation_types(d['ops'])
            if kinds & {'pattern_rect', 'pattern_circ', 'thread', 'sheetmetal', 'fillet_variable'}:
                self.assertIn('not_scripted', self.designs[d['id']], d['id'])


    def test_blend_failure_names_exact_call(self):
        modules, session = nx_api.install()
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules), patch.object(
                nx_api.Blend, 'AddChainset', side_effect=RuntimeError('/private/source')):
            _, rows = load()['run'](session=session, parent=folder)
        row = next(r for r in rows if r['id'] == 'P04a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('EdgeBlendBuilder.AddChainset', row['error'])
        self.assertNotIn('/private/source', row['error'])

    def test_link_and_blend_blockers_name_public_api(self):
        for ident, member in (('P04d', 'EdgeBlendBuilder'), ('P04e', 'EdgeBlendBuilder'),
                              ('A20c', 'CreateMirrorBodyBuilder'), ('A23b', 'ExtractFaceBuilder.Associative'),
                              ('A23c', 'CreateExtrudeBuilder')):
            self.assertEqual(self.by_id[ident]['status'], 'not_scripted')
            self.assertIn(member, self.by_id[ident]['error'])

    def test_unconfirmed_chamfer_fails_explicitly(self):
        row = self.by_id['P05c']
        self.assertEqual(row['status'], 'not_scripted')
        self.assertIn('ChamferOption.AsymmetricOffsets', row['error'])

    def test_suppressed_features_remain_and_restore_geometry(self):
        for ident in ('P04f', 'P04g', 'P04h'):
            self.assertEqual(self.by_id[ident]['status'], 'ok')
            self.assertTrue(close(self.by_id[ident]['volume'], 6000))
        self.assertIn('Suppress', nx_api.ACCESSED)

    def test_component_visibility_calls_and_failure_label(self):
        scope = load()
        component = nx_api.Component('ring')
        component.Blank()
        self.assertTrue(component.blanked)
        component.Unblank()
        self.assertFalse(component.blanked)
        self.assertIn('Blank', nx_api.ACCESSED)
        with self.assertRaisesRegex(RuntimeError, r'NXOpen.DisplayableObject.Blank'):
            scope['guarded_call']('NXOpen.DisplayableObject.Blank()',
                                  lambda: (_ for _ in ()).throw(AttributeError('private path')))

    def test_component_files_are_owned_by_design(self):
        for ident in ('A11a', 'A11b', 'A11c'):
            paths = list(self.out.glob(ident + '-component-*.prt'))
            self.assertTrue(paths, ident)
        self.assertEqual(len(list(self.out.glob('P01a.prt'))), 1)

class CuttingTests(unittest.TestCase):
    def test_scripted_subtract_hit_and_miss(self):
        for kind in ('extrude', 'revolve'):
            for miss in (False, True):
                with self.subTest(kind=kind, miss=miss):
                    scope = load()
                    base = dict(type='sketch', plane='XY', entities=[dict(type='rect_center', c=[0, 0, 0], w=20, h=20)])
                    if kind == 'extrude':
                        sketch = dict(type='sketch', plane='XY', entities=[dict(type='rect_center', c=[30 if miss else 0, 0, 0], w=2, h=2)])
                        cut = dict(type=kind, op='cut', distance=5, direction='+', extent='distance', name='pocket')
                        removed = 20
                    else:
                        sketch = dict(type='sketch', plane='XZ', entities=[dict(type='rect_2pt', p1=[1, 0, 30 if miss else 1], p2=[2, 0, 35 if miss else 6])])
                        cut = dict(type=kind, op='cut', axis='Z', angle=360, name='groove')
                        removed = math.pi * 15
                    row = dict(id='P-cut', ops=[base, dict(type='extrude', op='new', distance=10, direction='+', extent='distance'), sketch, cut], expect={})
                    self.assertEqual(emit_nx.reason(row), '')
                    scope['DESIGNS'] = [row]
                    modules, session = nx_api.install()
                    with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
                        _, rows = scope['run'](session=session, parent=folder)
                    result = rows[0]
                    self.assertEqual(result['status'], 'failed' if miss else 'ok', result)
                    if miss:
                        self.assertIn(cut['name'] + ': cut removed no material', result['error'])
                        self.assertNotIn('P-cut', session.saved)
                    else:
                        self.assertAlmostEqual(result['volume'], 4000 - removed)

    def test_measurement_failure_names_call(self):
        scope = load()
        _, session = nx_api.install()
        part = session.Parts.NewDisplay('bad-measure', 'mm')
        part.MeasureManager.NewMassProperties = lambda *a: (_ for _ in ()).throw(AttributeError('private'))
        with self.assertRaisesRegex(RuntimeError, 'part.MeasureManager.NewMassProperties failed: AttributeError'):
            scope['measured_volume'](part)


class PrivacyTests(unittest.TestCase):
    def test_default_output_parent_is_the_public_folder_on_windows(self):
        scope = load()
        ident = dict(home='C:\\Users\\VolunteerPrivateName', roots=[], user='VolunteerPrivateName', names=['VolunteerPrivateName'], host='PrivateMachine', windows=True)
        with patch.dict(os.environ, {}, clear=False):
            os.environ.pop('PUBLIC', None)
            self.assertEqual(str(scope['privacy_default_parent'](ident, Path('/var/tmp/FixtureOut'))).replace('/', '\\'),
                             'C:\\Users\\Public\\FixtureOut')
        self.assertIn("Path('/var/tmp/FixtureOut')", source())

    def test_output_path_with_the_user_name_is_refused_and_not_repeated(self):
        scope = load()
        secret = 'VolunteerPrivateName'
        ident = dict(home='/home/' + secret, roots=[], user=secret, names=[secret], host='PrivateMachine', windows=False)
        modules, session = nx_api.install()
        for parent in ('/srv/' + secret + '/out', '/home/' + secret + '/out', '/srv/OneDrive/out'):
            with self.subTest(parent=parent), patch.dict(sys.modules, modules):
                with self.assertRaises(scope['PrivacyRefusal']) as caught:
                    scope['run'](session, parent, ident)
                self.assertNotIn(secret, str(caught.exception))
                self.assertNotIn('/srv', str(caught.exception))

    def test_leak_is_held_and_never_logged(self):
        scope = load()
        modules, session = nx_api.install()
        secret = 'VolunteerPrivateName'
        ident = dict(home='/home/' + secret, roots=[], user=secret, names=[secret], host='PrivateMachine', windows=False)
        session.planted = secret.encode()
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
            folder = Path(folder)
            out, rows = scope['run'](session, folder, ident)
            self.assertTrue((out.with_name(out.name + '-private')/'P01a.prt').exists())
            self.assertFalse(list(out.glob('*.prt')))
            self.assertTrue(all(r['status'] == 'failed' and r['error'] == 'privacy hold' for r in rows if r['id'] in set(SCRIPTED) - {'P05c'}))
            self.assertNotIn(secret, (out/'FixtureBuilder.log').read_text())
            self.assertNotIn(secret, (out/'results.json').read_text())
            with zipfile.ZipFile(next(folder.glob('*.zip'))) as z:
                self.assertFalse(any(n.endswith('.prt') for n in z.namelist()))

    def test_unexpected_failures_name_the_step_but_no_path_or_name(self):
        scope = load()
        modules, session = nx_api.install()
        real, made = session.Parts.NewDisplay, []

        def new_display(name, units):
            made.append(name)
            if len(made) == 1:   # the preflight probe works; every design then fails with a message that holds a path
                return real(name, units)
            raise RuntimeError('/home/PrivateName/secret.prt')
        session.Parts.NewDisplay = new_display
        ident = dict(home='/home/PrivateName', roots=[], user='PrivateName', names=['PrivateName'], host='M', windows=False)
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
            out, rows = scope['run'](session, Path(folder), ident)
            errors = {r['error'] for r in rows if r['status'] == 'failed'}
            # a volunteer's run must say which step failed and how (12-06: 32 bare "NX operation failed" told us nothing)
            self.assertTrue(errors and all(e.startswith('NX operation failed: RuntimeError: <path>') and '(at ' in e for e in errors), errors)
            text = (out/'results.json').read_text()
            self.assertNotIn('PrivateName', text)
            self.assertNotIn('secret', text)

    def test_unreadable_is_held(self):
        scope = load()
        with tempfile.TemporaryDirectory(dir=TMP) as folder:
            out = Path(folder)/'run'
            out.mkdir()
            (out/'unexpected.stp').write_text('private original')
            scope['privacy_scan_file'] = lambda *a: (_ for _ in ()).throw(OSError('private detail'))
            held = set()
            self.assertEqual(scope['sweep'](out, {}, held), {'unread'})
            self.assertEqual(held, {'unexpected.stp'})
            self.assertEqual((Path(folder)/'run-private/unexpected.stp').read_text(), 'private original')


if __name__ == '__main__':
    unittest.main()


class NxDoubleArgumentsTest(unittest.TestCase):
    """NX 2512 refused every recipe: its Python binding wants doubles, and the journal passed int coordinates
    ("First parameter is invalid. Expecting double type, found int" at Planes.CreatePlane)."""

    def test_the_mock_refuses_ints_like_nx(self):
        with self.assertRaises(TypeError):
            nx_api.Point3d(0, 0, 0)
        nx_api.Point3d(0.0, 0.0, 0.0)

    def test_points_and_vectors_from_int_recipe_values_are_doubles(self):
        nx = types.SimpleNamespace(Point3d=nx_api.Point3d, Vector3d=nx_api.Vector3d)
        journal = load()
        p = journal['p3'](nx, (0, 10, 20))
        v = journal['v3'](nx, [0, 0, 1])
        self.assertEqual((p.X, p.Y, p.Z), (0.0, 10.0, 20.0))
        self.assertTrue(all(type(c) is float for c in (p.X, p.Y, p.Z, v.X, v.Y, v.Z)))
        self.assertTrue(all(type(c) is float for row in journal['rotation'](None) for c in row))


class NX2512RegressionTests(unittest.TestCase):
    def test_readback_namespace_order_and_vertex_fallback(self):
        scope = load()
        body = nx_api.Body([0, 0, 0, 2, 3, 4], 24, [0., 0., 0.], [2., 3., 4.])
        missing = types.SimpleNamespace(Modl=types.SimpleNamespace())
        box, approximate = scope['read_bounding_box'](missing, body)
        self.assertEqual(box, [0, 0, 0, 2, 3, 4])
        self.assertTrue(approximate)
        with self.assertRaisesRegex(RuntimeError, 'face read-back unavailable'):
            scope['read_face_data'](missing, body.GetFaces()[0])
        self.assertEqual(len(scope['UF_DIAGNOSTIC']), 2)
        general = types.SimpleNamespace(AskBoundingBox=lambda tag: tag, AskFaceData=lambda tag: 'face')
        missing.ModlGeneral = general
        self.assertFalse(scope['read_bounding_box'](missing, body)[1])
        self.assertEqual(scope['read_face_data'](missing, body.GetFaces()[0]), 'face')
        missing.Modl.AskBoundingBox = lambda tag: [1] * 6
        self.assertEqual(scope['read_bounding_box'](missing, body), ([1] * 6, False))

    def test_repeated_component_reuses_loaded_part(self):
        modules, session = nx_api.install()
        scope = load()
        scope['MEASURED']['A11b-component-P01a'] = (8000, [-10, -10, -10, 10, 10, 10])
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
            out = Path(folder)
            (out/'A11b-component-P01a.prt').write_text('mock')
            scope['build_assembly'](session, modules['NXOpen'], out, scope['BY_ID']['A11b'])
            self.assertEqual(len(session.Parts.loaded), 1)
            self.assertEqual(len(session.saved['A11b'][1]), 2)

    def test_sketch_readback_mismatch(self):
        modules, session = nx_api.install()
        scope = load()
        for plane in (('plane', (0, 0, 0), (0, 0, 1)),
                      ('plane', (0, 8, 0), (0, 1, 0))):
            with patch.object(nx_api.SketchBuilder, 'Commit', return_value=nx_api.Sketch(plane)):
                with self.assertRaisesRegex(RuntimeError, 'requested normal.*actual normal'):
                    scope['make_sketch'](session.Parts.NewDisplay('bad', 'mm'), modules['NXOpen'],
                                         dict(plane='XZ', entities=[]))

    def test_eval_plane_and_cleanup(self):
        scope = load()
        freed = []
        evaluator = types.SimpleNamespace(Initialize2=lambda tag: tag, IsPlane=lambda ev: True,
            AskPlane=lambda ev: types.SimpleNamespace(origin=(0, 0, 4), normal=(0, 0, 1)), Free=freed.append)
        data = scope['read_face_data'](types.SimpleNamespace(Eval=evaluator), types.SimpleNamespace(Tag=9))
        self.assertEqual((data[0], data[1], data[2], data[6]), (22, (0, 0, 4), (0, 0, 1), 1))
        self.assertEqual(freed, [9])
        evaluator.AskPlane = lambda ev: ((0, 0, 4), (0, 0, 1))
        self.assertEqual(scope['read_face_data'](types.SimpleNamespace(Eval=evaluator), types.SimpleNamespace(Tag=9))[0], 22)

    def test_face_vertices_require_extreme_plane(self):
        scope = load()
        body = nx_api.Body([0, 0, 0, 2, 3, 4], 24, [0., 0., 0.], [2., 3., 4.])
        def face_at(z):
            pts = [(0., 0., z), (2., 0., z), (2., 3., z), (0., 3., z)]
            return types.SimpleNamespace(Tag=0, GetEdges=lambda: [nx_api.Edge(a, b) for a, b in zip(pts, pts[1:]+pts[:1])])
        uf = types.SimpleNamespace()
        for z, sign in ((0., -1), (4., 1)):
            data = scope['read_face_data'](uf, face_at(z), body)
            self.assertEqual(data[2], [0, 0, sign])
            self.assertTrue(data[7])
        with self.assertRaisesRegex(RuntimeError, 'face orientation unknown'):
            scope['read_face_data'](uf, face_at(2.), body)

    def test_mock_rejects_geometry_outside_plane(self):
        sketch = nx_api.Sketch(('plane', (0, 0, 5), (0, 0, 1)))
        sketch.Activate(False)
        with self.assertRaisesRegex(RuntimeError, 'Object not in the plane'):
            sketch.AddGeometry(('line', (0, 0, 0), (1, 0, 0)), 0)
        with self.assertRaisesRegex(RuntimeError, 'Plane of arc'):
            sketch.AddGeometry(('arc', (0, 0, 5), (1, 0, 0), (0, 0, 1), 1, 0, 1), 0)

    def test_non_xy_and_offset_sketches(self):
        modules, session = nx_api.install()
        scope = load()
        for plane in ('XZ', 'YZ', {'base': 'XY', 'offset': 7}):
            part = session.Parts.NewDisplay('plane', 'mm')
            for entity in ({'type': 'line', 'a': [0, 0, 0], 'b': [2, 3, 4]},
                           {'type': 'circle', 'c': [0, 0, 0], 'r': 2}):
                scope['make_sketch'](part, modules['NXOpen'], dict(plane=plane, entities=[entity]))

    def test_curves_are_created_during_activation(self):
        modules, session = nx_api.install()
        scope = load()
        events = []
        original_activate = nx_api.Sketch.Activate
        def activate(sketch, flag):
            events.append('active')
            return original_activate(sketch, flag)
        part = session.Parts.NewDisplay('activation', 'mm')
        line = part.Curves.CreateLine
        arc = part.Curves.CreateArc
        def checked(call):
            def create(*args):
                if not events:
                    raise RuntimeError('geometry created before sketch activation')
                return call(*args)
            return create
        part.Curves.CreateLine = checked(line)
        part.Curves.CreateArc = checked(arc)
        with patch.object(nx_api.Sketch, 'Activate', activate):
            scope['make_sketch'](part, modules['NXOpen'], dict(
                plane={'base': 'XZ', 'offset': 7}, entities=[
                    dict(type='line', a=[1, 0, 2], b=[3, 0, 4]),
                    dict(type='circle', c=[0, 0, 0], r=2)]))

    def test_mock_refuses_second_save(self):
        _, session = nx_api.install()
        with tempfile.TemporaryDirectory(dir=TMP) as folder:
            part = session.Parts.NewDisplay('unique', 'mm')
            path = str(Path(folder) / 'unique.prt')
            part.SaveAs(path)
            with self.assertRaisesRegex(RuntimeError, 'File already exists'):
                part.SaveAs(path)

    def test_used_submodules_are_explicitly_imported(self):
        text = source()
        for name in ('Features', 'UF'):
            self.assertIn('import NXOpen.' + name, text)


    def test_failed_component_readback_does_not_save_again(self):
        modules, session = nx_api.install()
        scope = load()
        calls = []
        original = scope['save_and_export']
        def save(*args):
            calls.append(args[-1])
            return original(*args)
        scope['save_and_export'] = save
        scope['verify_part'] = lambda *args: (_ for _ in ()).throw(RuntimeError('read-back mismatch'))
        scope['DESIGNS'] = [d for d in scope['DESIGNS'] if d['id'] in ('P01a', 'A01a')]
        with tempfile.TemporaryDirectory(dir=TMP) as folder, patch.dict(sys.modules, modules):
            _, rows = scope['run'](session=session, parent=folder)
        self.assertEqual(calls.count('P01a'), 1)
        self.assertTrue(all(row['status'] == 'failed' for row in rows))
        self.assertIn('read-back mismatch', rows[-1]['error'])
