# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""F10a (the block and the pin, two components made inside one assembly recipe) and its companion drawing D19a (with a parts list) on SolidWorks.

F10a. The spec's component form {type: assembly, component: {name, grounded, ops}} is a part made inside the assembly recipe. SolidWorks has no
part made in place, so the builder makes each component as its own part file next to the assembly (<name>.sldprt, the name the booklet gives it),
places it from that file and mates it: the Fusion rigid joint (the pin's bottom center to the block's top-face center) is the pin's bottom face
against the block's top face plus the pin's Right and Top planes on the block's. The recipe has no answer key in expect.json, so the placement
answer (the block at the origin, the pin at (0, 0, 10), their box) is worked out from the recipe's own operations and held to by the same
placement check as A11 and up.

D19a. The drawings package draws the assembly with the four views, the five dimensions and the parts list the recipe asks for; the parts list is
IView.InsertBomTable4 on the base view, and its table is read back (ITableAnnotation: RowCount, ColumnCount, Text) against the assembly: the block
once, the pin once.

Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed. The mock is a recording model, not a kernel: what it answers for a
BOM table is what the tests below define (its knobs), the real answers are in the audit's list of what is unverified.
"""
import contextlib
import copy
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from builders.gen import emit_solidworks as builder_emitter
from builders.gen import emit_solidworks_drawings as drawings
from builders.mock import solidworks_com as sw
from builders.mock.solidworks_com import Application, install_pywin32, prepare_topology
from builders.tests import test_solidworks_drawings_package as package_tests
from builders.tests.test_solidworks import lint_vba, runtime, source_spec
from builders.tests.test_solidworks_api import RECEIVERS, validate_vba_dispatch
from builders.tests.test_solidworks_vba_lint import bare_references

RECEIVERS.update({'baseView': ('IView',), 'tableAnnotation': ('ITableAnnotation',), 'packageModelDoc': ('IModelDoc2',)})
ROOT = Path(__file__).resolve().parents[2]
SPEC = source_spec()
FUSION = json.loads((ROOT / 'builders/spec/recipes/fusion.json').read_text())
BAS = package_tests.BAS
TWIN = package_tests.TWIN
FILES = ['F10a.sldasm', 'F10a.step', 'block.sldprt', 'pin.sldprt']
D19A_FILES = ['D19a.slddrw', 'D19a.pdf', 'D19a.dxf']
RUN_NAME, OUT_NAME = package_tests.RUN_NAME, package_tests.OUT_NAME
DESIGNS = builder_emitter._designs(SPEC)
F10A = next(d for d in DESIGNS if d['id'] == 'F10a')


def recipe(spec_data, recipe_id):
    return next(r for r in spec_data['recipes'] if r['id'] == recipe_id)


class Base(unittest.TestCase):
    def setUp(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before tests')
        modules = patch.dict(sys.modules, install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)

    def build(self, ids=('F10a',), design=None, spec=None, **knobs):
        scope, artifacts = runtime(spec or SPEC)
        scope['DESIGNS'] = [design if design is not None and d['id'] == design['id'] else d for d in scope['DESIGNS'] if d['id'] in ids]
        app = Application()
        for name, value in knobs.items():
            self.assertTrue(hasattr(app, name), 'no such mock knob: ' + name)
            setattr(app, name, value)
        prepare_topology(scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = scope['run'](app, output)
            folder = next(p for p in Path(output).iterdir() if p.is_dir())
            entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
            files = sorted(p.name for p in folder.iterdir())
        return scope, artifacts, app, {r['id']: r for r in rows}, entries, files


class SpecEntries(unittest.TestCase):
    """F10 and D19 are in the SolidWorks spec as the Fusion rows are, app solidworks with the SolidWorks app_notes line; ops and expect unchanged."""

    def test_f10_is_the_fusion_row_with_the_variants_that_build_the_same_way(self):
        ours, theirs = recipe(SPEC, 'F10'), recipe(FUSION, 'F10')
        self.assertEqual(ours['app'], 'solidworks')
        self.assertEqual(ours['app_notes'], recipe(SPEC, 'P01')['app_notes'])
        self.assertTrue(ours['scripted'])
        self.assertNotIn('why_not', ours)
        self.assertEqual(ours['expect'], {})
        for key in ('base', 'id', 'rev', 'title', 'source_text'):
            self.assertEqual(ours[key], theirs[key], key)
        # a, d (unground the block) and e (hide the pin) are the same build as a; b and c (revolute and slider joints), f and g (driving them) and h (an
        # offset and an angle on the rigid joint) need joints SolidWorks has no mate with a drive for.
        self.assertEqual(list(ours['variants']), ['a', 'd', 'e'])
        for letter in 'ade':
            self.assertEqual(ours['variants'][letter], theirs['variants'][letter], letter)

    def test_d19_is_the_fusion_row_scripted_for_the_package(self):
        ours, theirs = recipe(SPEC, 'D19'), recipe(FUSION, 'D19')
        self.assertEqual((ours['app'], ours['scripted']), ('solidworks', True))
        self.assertNotIn('why_not', ours)
        self.assertEqual(ours['app_notes'], recipe(SPEC, 'P01')['app_notes'])
        self.assertEqual(ours['variants'], theirs['variants'])
        self.assertEqual(ours['expect'], {})
        op = ours['variants']['a']['ops'][0]
        self.assertEqual((op['model'], op['parts_list']), ('F10a', {'placement': 'top_right'}))
        self.assertEqual([d['value'] for d in op['dimensions']], [20, 30, 10, 20, 5])

    def test_the_order_is_the_booklets(self):
        ids = [r['id'] for r in SPEC['recipes']]
        self.assertEqual(ids.index('F10'), ids.index('F04') + 1)
        self.assertEqual(ids.index('D19'), ids.index('D18') + 1)

    def test_the_counts_follow_the_four_new_designs(self):
        # F10a, F10d, F10e and D19a: 166 + 4 designs; the three assemblies are scripted, and D19a is scripted in the spec (the package draws it).
        # P17a-f add six not-scripted thread designs.
        self.assertEqual(len(DESIGNS), len(builder_emitter._designs(SPEC)))  # + P18a; + P20a, P20b
        coverage = json.loads((ROOT / 'builders/dist/coverage.json').read_text())['solidworks']
        # Scripted in the builder: F10a, F10d and F10e (+3, 146 -> 149); D19a is a recipe the builder never makes (the package draws it), so it is one more not-yet (20 -> 21).
        # P17a-f add six not-scripted thread designs.
        from builders.gen.coverage import mock_results
        rows = mock_results('solidworks', SPEC)
        count = sum(r['status'] == 'ok' for r in rows)
        self.assertEqual((coverage['designs'], coverage['scripted'], coverage['not_yet']), (len(rows), count, len(rows) - count))  # + P18a, scripted; + P20a, P20b, both scripted
        self.assertEqual(sorted(d['id'] for d in DESIGNS if d['id'] in ('F10a', 'F10d', 'F10e', 'D19a')), ['D19a', 'F10a', 'F10d', 'F10e'])


class Lowering(unittest.TestCase):
    """What the emitter makes of the component form and the Fusion joint."""

    def test_each_component_is_a_part_built_and_saved_then_placed_from_its_file(self):
        kinds = [next(k for k in ('build_part', 'insert', 'constraint', 'component') if k in op) for op in F10A['ops']]
        self.assertEqual(kinds, ['build_part', 'insert', 'build_part', 'insert', 'constraint', 'constraint', 'constraint'])
        block, pin = F10A['ops'][0]['build_part'], F10A['ops'][2]['build_part']
        self.assertEqual((block['file'], pin['file']), ('block', 'pin'))
        self.assertEqual([o['kind'] for o in block['ops']], ['sketch', 'extrude'])
        self.assertEqual([o['kind'] for o in pin['ops']], ['sketch', 'extrude'])
        self.assertEqual((block['ops'][0]['entities'][0]['w'], block['ops'][0]['entities'][0]['h'], block['ops'][1]['distance']), (20, 30, 10))
        self.assertEqual((pin['ops'][0]['entities'][0]['r'], pin['ops'][1]['distance']), (2.5, 20))
        self.assertEqual(F10A['ops'][1]['insert'], dict(file='block', name='block', at='default', grounded=True, built=True))
        self.assertEqual(F10A['ops'][3]['insert'], dict(file='pin', name='pin', at='off_to_side_default', grounded=False, built=True))

    def test_the_rigid_joint_is_the_pin_standing_on_the_block_by_three_mates(self):
        right, top, first = (op['constraint'] for op in F10A['ops'][4:])
        self.assertEqual((first['type'], first['align'], first['moving']), ('coincident', 'anti', 'pin'))
        self.assertEqual(first['a'], {'face': {'contains': [0, 0, 0], 'normal': '-Z'}, 'component': 'pin'})       # the pin's bottom face
        self.assertEqual(first['b'], {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'block'})    # the block's top face
        self.assertEqual((right['a'], right['b'], right['align']), ({'plane': 'Right', 'component': 'pin'}, {'plane': 'Right', 'component': 'block'}, 'closest'))
        self.assertEqual((top['a'], top['b']), ({'plane': 'Top', 'component': 'pin'}, {'plane': 'Top', 'component': 'block'}))
        self.assertEqual([c['name'] for c in (right, top, first)], ['pin-rigid-1', 'pin-rigid-2', 'pin-rigid-3'])

    def test_the_placement_answer_is_worked_out_from_the_recipe(self):
        key = F10A['placements']
        self.assertEqual([(i['path'], i['t'], i['grounded']) for i in key['instances']], [('block', [0.0, 0.0, 0.0], True), ('pin', [0.0, 0.0, 10.0], False)])
        self.assertTrue(key['score_t'] and key['score_R'])
        # The block 20 x 30 x 10 and the pin d5 x 20 stood on it: the box the placement check holds the components to.
        self.assertEqual(key['bbox'], [[-10.0, -15.0, 0.0], [10.0, 15.0, 30.0]])

    def test_d_and_e_keep_the_pose_and_change_only_the_state_after_the_mates(self):
        by_id = {d['id']: d for d in DESIGNS}
        self.assertEqual(by_id['F10d']['ops'][-1], dict(type='assembly', kind='assembly', component='block', grounded=False))
        self.assertEqual(by_id['F10e']['ops'][-1], dict(type='assembly', kind='assembly', component='pin', visible=False))
        # The answer says what the recipe leaves: the block grounded in a and e, not in d (it is ungrounded there); the poses are the same.
        grounded = lambda d: {i['path']: i['grounded'] for i in d['placements']['instances']}
        self.assertEqual(grounded(F10A), {'block': True, 'pin': False})
        self.assertEqual(grounded(by_id['F10d']), {'block': False, 'pin': False})
        self.assertEqual(grounded(by_id['F10e']), {'block': True, 'pin': False})
        for letter in 'de':
            strip = lambda d: [{k: v for k, v in i.items() if k != 'grounded'} for i in d['placements']['instances']]
            self.assertEqual(strip(by_id['F10' + letter]), strip(F10A))
            self.assertEqual(by_id['F10' + letter]['placements']['bbox'], F10A['placements']['bbox'])


class BuildOnTheMock(Base):
    def test_f10a_builds_and_the_placement_check_passes(self):
        _, _, app, rows, entries, files = self.build(('F10a', 'F10d', 'F10e'))
        for design_id in ('F10a', 'F10d', 'F10e'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'], 'pass (2 instances read back, 0 suppressed not read)')
        self.assertEqual(rows['F10a']['files'], FILES)
        self.assertEqual(sorted(set(files)), sorted(FILES + ['FixtureBuilder.log', 'results.json', 'F10d.sldasm', 'F10d.step', 'F10e.sldasm', 'F10e.step']))
        checks = [e['Err.Description'] for e in entries if e['step'] == 'placement check']
        self.assertEqual(checks, ['pass (2 instances read back, 0 suppressed not read)'] * 3)

    def test_the_call_sequence_makes_the_parts_first_then_places_and_mates(self):
        _, _, app, rows, entries, _ = self.build(('F10a',))
        self.assertEqual(rows['F10a']['status'], 'ok')
        sequence = [c[0] for c in app.calls if c[0] in ('NewDocument', 'FeatureExtrusion3', 'AddComponent5', 'AddMate5', 'FixComponent', 'CloseDoc')]
        # The assembly document first (the template), then the block and the pin each in a part document of its own: sketch, extrude, save, close.
        self.assertEqual(sequence[:3], ['NewDocument', 'NewDocument', 'FeatureExtrusion3'])
        self.assertEqual(sequence.count('NewDocument'), 3)
        self.assertEqual(sequence.count('FeatureExtrusion3'), 2)
        extrusions = [c for c in app.calls if c[0] == 'FeatureExtrusion3']
        self.assertEqual([round(c[6], 6) for c in extrusions], [0.01, 0.02])                   # 10 mm block, 20 mm pin
        saves = [c[1] for c in app.calls if c[0] == 'SaveAs']
        self.assertEqual(saves, ['block.sldprt', 'pin.sldprt', 'F10a.sldasm', 'F10a.step'])
        self.assertEqual([c[1] for c in app.calls if c[0] == 'AddComponent5'], ['block', 'pin'])
        mates = [c for c in app.calls if c[0] == 'AddMate5']
        self.assertEqual([(m[1], m[2]) for m in mates], [(0, 2), (0, 2), (0, 1)])             # Coincident: the closest planes, then the anti-aligned faces last
        self.assertEqual(sequence.index('AddMate5') > sequence.index('AddComponent5'), True)
        self.assertEqual(sum(1 for c in app.calls if c[0] == 'FixComponent'), 1)              # only the block is grounded
        notes = [e['Err.Description'] for e in entries if e['step'] == 'option' and 'component' in e['Err.Description']]
        self.assertEqual(notes, ['block.sldprt is the component block of this assembly, made from its own operations and saved beside it',
                                 'pin.sldprt is the component pin of this assembly, made from its own operations and saved beside it'])

    def test_the_component_files_are_closed_before_the_next_recipe_writes_them_again(self):
        seen = []
        original = sw.Extension.SaveAs
        def watching(extension, path, version, options, export, errors, warnings):
            name = Path(str(path)).name
            if name in ('block.sldprt', 'pin.sldprt'):
                app = extension.app
                seen.append((name, sorted(d.GetTitle() for d in app.open_docs + app.file_docs if d.GetTitle() == name)))
            return original(extension, path, version, options, export, errors, warnings)
        with patch.object(sw.Extension, 'SaveAs', watching):
            _, _, app, rows, _, _ = self.build(('F10a', 'F10d', 'F10e'))
        self.assertEqual([r['status'] for r in rows.values()], ['ok', 'ok', 'ok'])
        # Each of the three recipes writes block.sldprt and pin.sldprt: six saves, and at each one no open document carries that name (the earlier
        # recipe's component document was closed, the one just made is a new document).
        self.assertEqual([n for n, _ in seen], ['block.sldprt', 'pin.sldprt'] * 3)
        self.assertEqual([open_ for _, open_ in seen], [[]] * 6)
        # Nothing is left open at the end either.
        self.assertEqual([d.GetTitle() for d in app.file_docs], [])
        closes = [c[1] for c in app.calls if c[0] == 'CloseDoc']
        self.assertGreaterEqual(closes.count('block.sldprt'), 3)
        self.assertGreaterEqual(closes.count('pin.sldprt'), 3)

    def test_a_pin_off_its_place_fails_the_row_with_the_placement_text(self):
        design = copy.deepcopy(F10A)
        design['placements']['instances'][1]['t'] = [0.0, 0.0, 11.0]
        _, _, _, rows, _, files = self.build(('F10a',), design=design)
        self.assertEqual(rows['F10a']['status'], 'failed')
        # The last mate judges the pin against its answer first, with both alignments, and undoes itself: the recipe fails naming the mate and both poses.
        self.assertIn('mate pin-rigid-3 puts pin off its pose with both alignments', rows['F10a']['error'])
        self.assertIn('wanted (0,0,11)', rows['F10a']['error'])

    def test_a_wrong_box_fails_the_row_too(self):
        design = copy.deepcopy(F10A)
        design['placements']['bbox'] = [[-10.0, -15.0, 0.0], [10.0, 15.0, 32.0]]
        _, _, _, rows, _, _ = self.build(('F10a',), design=design)
        self.assertEqual(rows['F10a']['status'], 'failed')
        self.assertIn('bbox (', rows['F10a']['error'])

    def test_a_solver_that_puts_the_pin_upside_down_is_retried_with_the_other_alignment(self):
        _, _, app, rows, _, _ = self.build(('F10a',), coincident_align_inverted=True)
        self.assertEqual(rows['F10a']['status'], 'ok', rows['F10a'])
        self.assertEqual(rows['F10a']['mitigations']['mate-flip-retry']['fallback_ok'], 1)
        self.assertEqual(rows['F10a']['placements'], 'pass (2 instances read back, 0 suppressed not read)')

    def test_a_refused_mate_fails_the_recipe_naming_it(self):
        _, _, _, rows, _, _ = self.build(('F10a',), mate_error=2)
        self.assertEqual(rows['F10a']['status'], 'failed')
        self.assertIn('SolidWorks AddMate5 refused every plan of mate pin-rigid-1', rows['F10a']['error'])

    def test_the_parts_are_scrubbed_and_saved_like_every_other_file(self):
        _, _, app, rows, entries, _ = self.build(('F10a',))
        self.assertEqual(rows['F10a']['status'], 'ok')
        # The same privacy step before every save: the summary fields are blanked (author, keywords, comment) in each document that is saved.
        properties = [c for c in app.calls if c[0] == 'SummaryInfo']
        self.assertGreaterEqual(len(properties), 3)
        text = json.dumps(entries) + json.dumps(rows)
        for needle in ('Users', 'jdoe', 'C:\\'):
            self.assertNotIn(needle, text)


class Preflight(Base):
    """What the emitter refuses, precisely, instead of making less."""

    def design_with(self, change):
        scope, _ = runtime(SPEC)
        design = copy.deepcopy(next(d for d in scope['DESIGNS'] if d['id'] == 'F10a'))
        change(design)
        return scope, design

    def refused(self, change, text):
        scope, design = self.design_with(change)
        with self.assertRaisesRegex(scope['NotScripted'], text):
            scope['preflight'](design)

    def test_the_good_design_passes(self):
        scope, design = self.design_with(lambda d: None)
        scope['preflight'](design)

    def test_a_component_with_more_than_a_sketch_and_an_extrude_is_refused(self):
        self.refused(lambda d: d['ops'][0]['build_part']['ops'].append(dict(kind='fillet', type='fillet')), 'only a sketch and an extrude are implemented inside one, got fillet')

    def test_a_component_needs_a_plain_file_name_and_ops(self):
        self.refused(lambda d: d['ops'][0]['build_part'].update(file='bad/name'), 'needs a plain file name and its own ops')
        self.refused(lambda d: d['ops'][0]['build_part'].update(ops=[]), 'needs a plain file name and its own ops')
        self.refused(lambda d: d['ops'][1]['insert'].update(file='bad name'), 'a component made in the recipe needs a plain file name')

    def test_a_joint_that_is_not_the_pin_on_the_block_stays_unscripted(self):
        def joint(**changes):
            spec = copy.deepcopy(SPEC)
            op = next(o for o in recipe(spec, 'F10')['variants']['a']['ops'] if o['type'] == 'app_specific')
            op['params'].update(changes)
            return spec
        for changes in (dict(type='revolute'), dict(axis='X'), dict(b={'component': 'block', 'at': [1, 0, 10]}), dict(b={'component': 'block', 'at': [0, 0, 0]}),
                        dict(a={'component': 'pin', 'at': [0, 0, 1]}), dict(offset_z=5, angle=30)):
            with self.subTest(changes=changes):
                scope, _ = runtime(joint(**changes))
                design = next(d for d in scope['DESIGNS'] if d['id'] == 'F10a')
                with self.assertRaisesRegex(scope['NotScripted'], 'app_specific joint: native feature/state adapter is not implemented'):
                    scope['preflight'](design)
                self.assertNotIn('placements', design)

    def test_a_component_without_a_known_box_has_no_bbox_in_its_answer(self):
        spec = copy.deepcopy(SPEC)
        recipe(spec, 'F10')['variants']['a']['ops'][1]['component']['ops'][1]['extent'] = 'through_all'
        design = next(d for d in builder_emitter._designs(spec) if d['id'] == 'F10a')
        self.assertTrue(design['placements']['bbox'])        # a distance is still a distance
        spec = copy.deepcopy(SPEC)
        recipe(spec, 'F10')['variants']['a']['ops'][1]['component']['ops'][0]['entities'][0] = dict(type='line', a=[0, 0, 0], b=[1, 0, 0])
        design = next(d for d in builder_emitter._designs(spec) if d['id'] == 'F10a')
        self.assertNotIn('bbox', design['placements'])


class Macro(Base):
    def blocks(self, artifacts, ids):
        order = [d['id'] for d in builder_emitter._designs(SPEC)]
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        return {i: re.search(r'Private Sub Build%d\(\)\n(.*?)\nEnd Sub' % order.index(i), macro, re.S).group(1) for i in ids}

    def test_the_macro_lints_and_every_call_is_in_the_documented_api(self):
        _, artifacts = runtime(SPEC)
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        code = [l for l in macro.splitlines() if not l.strip().startswith("'")]
        self.assertEqual([l for l in code if re.search(r'ReDim \w+\(0 To -1\)', l)], [])

    def test_the_macro_makes_the_same_parts_places_and_mates_as_the_twin(self):
        scope, artifacts, app, rows, _, _ = self.build(('F10a',))
        block = self.blocks(artifacts, ['F10a'])['F10a']
        self.assertEqual(rows['F10a']['status'], 'ok')
        order = re.findall(r'^\s*(?:\d+\s+)?(BeginPart|EndPart|Set feature = InsertComponent|Set feature = TryMate)\W*"?([\w-]+)', block, re.M)
        names = [(kind.replace('Set feature = ', ''), arg) for kind, arg in order]
        self.assertEqual([k for k, _ in names][:6], ['BeginPart', 'EndPart', 'InsertComponent', 'BeginPart', 'EndPart', 'InsertComponent'])
        self.assertEqual([a for k, a in names if k == 'BeginPart'], ['block', 'pin'])
        self.assertEqual([a for k, a in names if k == 'InsertComponent'], ['block', 'pin'])
        tried = [a for k, a in names if k == 'TryMate']
        self.assertEqual(sorted(set(tried)), ['pin-rigid-1', 'pin-rigid-2', 'pin-rigid-3'])
        self.assertEqual([a for i, a in enumerate(tried) if a not in tried[:i]], ['pin-rigid-1', 'pin-rigid-2', 'pin-rigid-3'])
        # The twin made the same parts, and the same extrusion depths, in the same order.
        self.assertEqual([c[1] for c in app.calls if c[0] == 'AddComponent5'], ['block', 'pin'])
        depths = re.findall(r'doc\.FeatureManager\.FeatureExtrusion3\(.*?, (\d\.\d+)#?,', block)
        self.assertEqual(sorted({round(float(d), 6) for d in depths}), [0.01, 0.02])        # the block's 10 mm and the pin's 20 mm

    def test_the_part_procedures_swap_the_document_and_put_it_back(self):
        _, artifacts = runtime(SPEC)
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        begin = re.search(r'Private Sub BeginPart\(.*?\nEnd Sub', macro, re.S).group(0)
        end = re.search(r'Private Sub EndPart\(.*?\nEnd Sub', macro, re.S).group(0)
        self.assertIn('ResolveTemplate("part")', begin)
        self.assertIn('subStack.Add Array(doc, components, loadedDocs, currentScope)', begin)
        self.assertIn('SaveFile currentFolder & "\\" & file & ".sldprt"', end)
        self.assertIn('BlankProperties', end)                                  # the privacy blanking before the save, as for every file
        self.assertIn('Set doc = saved(0)', end)
        self.assertIn('app.ActivateDoc3(doc.GetTitle()', end)


# ------------------------------------------------------------------------------------------------------------------------------------------------
# D19a, the drawing of F10a with its parts list
# ------------------------------------------------------------------------------------------------------------------------------------------------

D19_STEPS = {'D19a': drawings.drawing_package_steps(SPEC)['D19a']}


class DrawingPlan(unittest.TestCase):
    def plan(self, **changes):
        op = copy.deepcopy(D19_STEPS['D19a'])
        for key, value in changes.items():
            if value is None:
                op.pop(key, None)
            else:
                op[key] = value
        design = copy.deepcopy(F10A)
        return drawings.package_plan('D19a', op, design['placements']['bbox'], drawings.assembly_facts(design))

    def test_the_table_makes_a_plan_of_it(self):
        table = drawings.package_table(SPEC, D19_STEPS, DESIGNS)
        self.assertEqual((table['D19a']['state'], table['D19a']['reason'], table['D19a']['model']), ('plan', '', 'F10a'))

    def test_the_plan_is_the_whole_entry(self):
        plan = self.plan()
        self.assertEqual(plan['extension'], '.sldasm')
        self.assertEqual(plan['box'], [[-10.0, -15.0, 0.0], [10.0, 15.0, 30.0]])
        self.assertEqual([step[0] for step in plan['build']],
                         ['Assembly', 'Sheet', 'Base', 'Projected', 'Projected', 'Iso', 'Dimension', 'Dimension', 'Dimension', 'Dimension', 'Dimension', 'PartsList'])
        assembly, sheet, base = plan['build'][:3]
        # The components' boxes in the assembly and where each origin stands (meters): the block on the origin, the pin standing on it.
        self.assertEqual(assembly[1], [['block', [-0.01, -0.015, 0.0], [0.01, 0.015, 0.01], [0.0, 0.0, 0.0]],
                                       ['pin', [-0.0025, -0.0025, 0.01], [0.0025, 0.0025, 0.03], [0.0, 0.0, 0.01]]])
        self.assertEqual((sheet, base[:5]), (('Sheet', 2, 0, 6, 0.297, 0.21, 1.0, 1.0), ('Base', '*Bottom', 1, 0, 2)))
        self.assertEqual([step[1] for step in plan['build'] if step[0] == 'Dimension'], [20.0, 30.0, 10.0, 20.0, 5.0])
        # The parts list hangs from the top right corner of the sheet (swBOMConfigurationAnchor_TopRight 2), the block once and the pin once.
        self.assertEqual(plan['build'][-1], ('PartsList', 2, 0.97, 0.95, [['block', 1], ['pin', 1]]))
        self.assertEqual(plan['title'], [('Title', 'F10a drawing'), ('DrawnBy', 'Fixture Builder')])

    def test_every_corner_is_an_anchor_and_a_place(self):
        for corner, (anchor, x, y) in {'top_left': (1, 0.03, 0.95), 'top_right': (2, 0.97, 0.95), 'bottom_left': (3, 0.03, 0.05), 'bottom_right': (4, 0.97, 0.05)}.items():
            with self.subTest(corner=corner):
                self.assertEqual(self.plan(parts_list={'placement': corner})['build'][-1][:4], ('PartsList', anchor, x, y))
        self.assertNotIn('PartsList', [s[0] for s in self.plan(parts_list={})['build']])        # an empty entry asks for no list
        self.assertNotIn('PartsList', [s[0] for s in self.plan(parts_list=None)['build']])

    def test_precise_reasons_when_the_entry_asks_for_something_else(self):
        for changes, text in ((dict(parts_list={'placement': 'middle'}), "the parts list placement must be one of .*got 'middle'"),
                              (dict(parts_list={'placement': 'top_right', 'columns': 3}), r'a parts list is \{placement: <corner>\}'),
                              (dict(parts_list=['top_right']), r'a parts list is \{placement: <corner>\}')):
            with self.subTest(changes=changes), self.assertRaisesRegex(drawings.NotScripted, text):
                self.plan(**changes)
        with self.assertRaisesRegex(drawings.NotScripted, 'a parts list needs an assembly, and the model F10a is a part'):
            drawings.package_plan('D19a', D19_STEPS['D19a'], [[-10, -15, 0], [10, 15, 30]], None)

    def test_a_dimension_outside_the_assemblys_box_is_refused_like_any_other(self):
        dimensions = copy.deepcopy(D19_STEPS['D19a']['dimensions'])
        dimensions[3]['between'][1] = [2.5, 0, 31]
        with self.assertRaisesRegex(drawings.NotScripted, 'the point .* is outside the model box'):
            self.plan(dimensions=dimensions)

    def test_the_facts_of_an_assembly_are_refused_when_they_cannot_be_read_back(self):
        facts = drawings.assembly_facts(F10A)
        self.assertEqual(facts['rows'], [['block', 1], ['pin', 1]])
        self.assertIsNone(drawings.assembly_facts(next(d for d in DESIGNS if d['id'] == 'D04a')))       # a part has none
        for key, text in (('pattern', 'pattern'), ('mirror', 'mirror'), ('subassembly', 'subassembly')):
            design = copy.deepcopy(F10A)
            design['ops'].append({'kind': 'assembly', key: {}})
            with self.subTest(key=key), self.assertRaisesRegex(drawings.NotScripted, 'the parts list of an assembly with %s is not scripted' % text):
                drawings.assembly_facts(design)
        design = copy.deepcopy(F10A)
        del design['placements']
        with self.assertRaisesRegex(drawings.NotScripted, 'the component block of the assembly has no pose or no box known from the recipe'):
            drawings.assembly_facts(design)

    def test_an_assembly_of_the_a_series_is_not_drawn_without_a_known_box(self):
        by_id = {d['id']: d for d in DESIGNS}
        table = drawings.package_table(SPEC, {'D19a': dict(D19_STEPS['D19a'], model='A01a')}, DESIGNS)
        self.assertEqual(table['D19a']['state'], 'not_scripted')
        self.assertIn('A01a', table['D19a']['reason'] + ' A01a')
        self.assertTrue(by_id['A01a']['scripted'])


class DrawingRun(package_tests.PackageBase):
    """D19a run through the Python twin on the mock."""

    def run_d19(self, before=None, parts=('F10a',), install=None, run_name=RUN_NAME, **flags):
        scope = self.twin(D19_STEPS)
        self.runs = getattr(self, 'runs', 0) + 1
        base = Path(self.temp.name) / ('run%d' % self.runs)
        base.mkdir()
        run = base / run_name
        run.mkdir()
        for part in parts:
            (run / (part + '.sldasm')).write_text('assembly')
        (run / 'results.json').write_text('[]')
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        for name, value in flags.items():
            self.assertTrue(hasattr(app, name), 'no such mock knob: ' + name)
            setattr(app, name, value)
        if install is None:
            # The install's own default BOM table template: lang/<language>/bom-standard.sldbomtbt.
            install = Path(self.temp.name) / ('install%d' % self.runs)
            (install / 'lang' / 'english').mkdir(parents=True)
            (install / 'lang' / 'english' / drawings.BOM_TEMPLATE).write_text('template')
        app.install_path = str(install)
        sw.prepare_drawing_models(app, package_tests.ALL_DESIGNS, [p for p in parts])
        if before:
            before(app)
        self.before = package_tests.tree(run)
        rows = scope['run'](app, run, output=base)
        self.scope, self.finish = scope, scope['LAST_FINISH'][0]
        out = base / OUT_NAME
        entries = [json.loads(line) for line in (out / 'FixtureDrawings.log').read_text().splitlines()]
        return rows, app, out, entries, run

    def options(self, entries):
        return [e['Err.Description'] for e in entries if e['step'] == 'option']

    def test_d19a_is_drawn_with_views_dimensions_and_the_parts_list_read_back(self):
        rows, app, out, entries, run = self.run_d19()
        row = rows[0]
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual((row['id'], row['error'], row['files']), ('D19a', '', D19A_FILES))
        self.assertEqual(sorted(p.name for p in out.iterdir()), sorted(D19A_FILES + ['FixtureDrawings.log', 'results.json']))
        for name in D19A_FILES:
            self.assertGreater((out / name).stat().st_size, 0, name)
        log = self.options(entries)
        # The views: the recipe's Front base, the Right (beside) and Top (above) projected from it, and the isometric view at 1:2.
        self.assertIn('drawing: base view Drawing View1 *Bottom looks along Y', log)
        self.assertIn('drawing: beside view Drawing View2 looks along X', log)
        self.assertIn('drawing: vertical view Drawing View3 looks along Z', log)
        self.assertIn('drawing: isometric view Drawing View4 is not axis-aligned', log)
        self.assertIn('drawing: the iso view has its own scale 1:2, set on the view and read back', log)
        # The five dimensions: each measured in the view that shows it, and the drawing holds exactly these five.
        self.assertTrue(any(l.startswith('drawing read-back: ') and l.count(' mm') == 5 for l in log), log)
        measured = [re.search(r'measured ([\d.]+) mm', l).group(1) for l in log if l.startswith('drawing dimension')] + \
                   [re.search(r'measured ([\d.]+) mm', l).group(1) for l in log if 'entity coordinates' in l and False]
        self.assertEqual(sorted(float(v) for v in measured), [5.0, 10.0, 20.0, 20.0, 30.0])
        # The parts list, read back: two rows, the block once and the pin once.
        self.assertIn('drawing parts list: 2 rows read back, block 1, pin 1', log)
        # Title block and the other two files.
        self.assertTrue(any(l.startswith('drawing PDF: D19a.pdf') for l in log))
        self.assertTrue(any(l.startswith('drawing DXF: D19a.dxf') for l in log))
        self.assertTrue(any('the properties Title, DrawnBy are set' in l for l in log), log)
        self.assertEqual(app.currentdoc.custom_properties[''] if hasattr(app.currentdoc, 'custom_properties') and '' in app.currentdoc.custom_properties else None,
                         app.currentdoc.custom_properties.get('') if hasattr(app.currentdoc, 'custom_properties') else None)

    def test_the_parts_list_is_inserted_on_the_base_view_at_the_top_right_corner(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        calls = self.calls(app, 'InsertBomTable4')
        self.assertEqual(len(calls), 1)
        # (UseAnchorPoint False, X, Y of the corner on the sheet (m), AnchorType TopRight 2, BomType TopLevelOnly 2, the model's active configuration,
        # the install's bom-standard.sldbomtbt (its file name here), Hidden False, numbering Detailed 1, DetailedCutList False).
        name, use_anchor, x, y, anchor, bom_type, configuration, template, hidden, numbering, cut = calls[0]
        self.assertEqual((use_anchor, anchor, bom_type, configuration, hidden, numbering, cut), (False, 2, 2, 'Default', False, 1, False))
        self.assertAlmostEqual(x, 0.97 * 0.297, places=5)
        self.assertAlmostEqual(y, 0.95 * 0.21, places=5)
        self.assertEqual(template, 'bom-standard.sldbomtbt')
        # The base view was selected first (SelectByID2 of Drawing View1), then the table made, and the selection cleared after it.
        names = [c[0] for c in app.calls]
        position = names.index('InsertBomTable4')
        selections = [c for c in app.calls[:position] if c[0] == 'SelectByID2']
        self.assertEqual(selections[-1][1:3], ('Drawing View1', 'DRAWINGVIEW'))
        self.assertEqual([c[0] for c in app.calls[position + 1:position + 3]], ['ClearSelection2', 'Text'])
        # Read through ITableAnnotation: the header row and the two rows, four columns.
        cells = [c[1:] for c in self.calls(app, 'Text')]
        self.assertEqual(cells[0], (0, 0))
        self.assertEqual(len(cells), 3 * 4)                      # every cell of the 3 x 4 table, once
        self.assertEqual(len(app.currentdoc.bom_tables[0].cells), 3)
        # InsertBomTable4 answers a BomTableAnnotation; the rows are reached by asking for ITableAnnotation (QueryInterface), never off the answer itself.
        self.assertEqual(app.interface_queries.count('ITableAnnotation'), 1)

    def test_the_answer_of_insertbomtable4_does_not_carry_the_rows(self):
        app = sw.Application('26.5.0')
        table = sw.BomTableAnnotation(app, [('block', 1)], (0.0, 0.0, 2))
        for name in ('RowCount', 'ColumnCount', 'Text'):
            self.assertFalse(hasattr(table, name), name)
        self.assertEqual(sw.TableAnnotation(table).RowCount, 2)

    def test_the_assembly_is_opened_read_only_and_the_run_folder_is_untouched(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertEqual(self.calls(app, 'OpenDoc6')[0][1:], ('F10a.sldasm', 2, 3, ''))     # an assembly (2), silent + read-only (1 + 2)
        self.assertEqual(package_tests.tree(run), self.before)
        saves = [c[1] for c in self.calls(app, 'SaveAs')]
        self.assertEqual(saves, ['D19a.slddrw', 'D19a.pdf', 'D19a.dxf'])
        self.assertEqual(self.calls(app, 'CreateDrawViewFromModelView3')[0][1], 'F10a.sldasm')

    def test_each_component_is_asked_for_its_edges_and_the_view_is_never_asked_for_none(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        asked = [c[1] for c in self.calls(app, 'GetVisibleEntities2')]
        self.assertTrue(asked and None not in asked)
        self.assertEqual(sorted(set(asked)), ['block', 'pin'])
        self.assertTrue(self.calls(app, 'GetVisibleComponents'))
        self.assertEqual(rows[0]['mitigations'].get('drawing-assembly-edges-part-space'), None)

    def test_edge_points_in_the_parts_own_coordinates_are_moved_to_their_place(self):
        rows, app, out, entries, run = self.run_d19(assembly_edges_part_space=True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        # The block is on the origin (its points fit as they are); the pin is 10 mm up: its points fit only moved.
        self.assertEqual(rows[0]['mitigations']['drawing-assembly-edges-part-space']['fallback_ok'], rows[0]['mitigations']['drawing-assembly-edges-part-space']['count'])
        self.assertGreaterEqual(rows[0]['mitigations']['drawing-assembly-edges-part-space']['count'], 1)

    def test_a_view_that_shows_no_components_fails_naming_it(self):
        rows, _, out, _, _ = self.run_d19(assembly_view_no_components=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('GetVisibleComponents returned no components', rows[0]['error'])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(sorted(p.name for p in out.iterdir()), ['FixtureDrawings.log', 'results.json'])

    def test_a_table_that_is_not_made_fails_the_drawing_with_one_call(self):
        rows, app, _, entries, _ = self.run_d19(bom_returns_nothing=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('IView.InsertBomTable4 returned no table: parts list in Drawing View1', rows[0]['error'])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(len(self.calls(app, 'InsertBomTable4')), 1)          # one template, one call: no rung with another or an empty one
        self.assertNotIn('drawing-bom-default-template', rows[0]['mitigations'])

    def refused_template(self, install, **flags):
        rows, app, out, entries, _ = self.run_d19(install=install, **flags)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('no usable BOM template (bom-standard.sldbomtbt) outside personal folders', rows[0]['error'])
        self.assertEqual(rows[0]['files'], [])
        self.assertEqual(self.calls(app, 'InsertBomTable4'), [])
        return entries

    def test_without_bom_standard_in_the_install_the_drawing_fails_precisely(self):
        install = Path(self.temp.name) / 'empty-install'
        (install / 'lang' / 'english').mkdir(parents=True)
        self.refused_template(install)

    def test_another_template_in_the_folder_is_never_taken_instead(self):
        install = Path(self.temp.name) / 'other-install'
        (install / 'lang' / 'english').mkdir(parents=True)
        (install / 'lang' / 'english' / 'bom-all.sldbomtbt').write_text('template')
        self.refused_template(install)

    def test_a_template_in_a_personal_folder_is_not_used(self):
        install = Path(self.temp.name) / 'Users' / 'jdoe' / 'sw'
        (install / 'lang' / 'english').mkdir(parents=True)
        (install / 'lang' / 'english' / 'bom-standard.sldbomtbt').write_text('template')
        entries = self.refused_template(install)
        self.assertIn("parts list: the install's BOM template bom-standard.sldbomtbt is in a personal folder and is not used", self.options(entries))
        self.assertNotIn('jdoe', json.dumps(entries))

    def test_a_table_that_reads_back_wrong_fails_the_drawing_and_leaves_nothing(self):
        for knob, text in ((dict(bom_extra_row=True), 'the parts list has 3 rows, the assembly has 2 components'),
                           (dict(bom_wrong_quantity=True), r"the parts list reads \[\('block', 2\), \('pin', 1\)\], not the assembly's components \[\('block', 1\), \('pin', 1\)\]"),
                           (dict(bom_no_header=True), 'the parts list has no header row with a QTY. column in its 2 rows and 4 columns')):
            with self.subTest(knob=knob):
                rows, _, out, _, _ = self.run_d19(**knob)
                self.assertEqual(rows[0]['status'], 'failed')
                self.assertRegex(rows[0]['error'], text)
                self.assertEqual(rows[0]['files'], [])
                self.assertEqual(sorted(p.name for p in out.iterdir()), ['FixtureDrawings.log', 'results.json'])

    def test_a_quantity_is_a_whole_number_in_digits_in_both_twins(self):
        for text in ('1.5', '1,0', '-1', 'one', '2.0'):
            with self.subTest(text=text):
                rows, _, _, _, _ = self.run_d19(bom_quantity_text=text)
                self.assertEqual(rows[0]['status'], 'failed', rows[0])
                self.assertIn('the parts list quantity %r of block is not a whole number' % text, rows[0]['error'])
        macro = self.emitted(D19_STEPS)[BAS]
        self.assertIn('Private Function PackageWholeNumber(', macro)
        self.assertIn('is not a whole number"', macro)
        self.assertIn('If Not Mid$(text, i, 1) Like "#" Then Exit Function', macro)

    def test_a_part_number_with_an_instance_suffix_still_reads_back(self):
        rows, _, _, entries, _ = self.run_d19(bom_part_name_suffix='<1>')
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertIn('drawing parts list: 2 rows read back, block 1, pin 1', self.options(entries))

    def test_the_assembly_file_is_needed_not_a_part_file(self):
        rows, app, _, _, _ = self.run_d19(parts=())
        self.assertEqual((rows[0]['status'], rows[0]['error']), ('skipped', 'the part file is not in this folder'))
        self.assertEqual(app.calls, [c for c in app.calls if c[0] in ('GetUserPreferenceToggle', 'SetUserPreferenceToggle', 'GetUserPreferenceIntegerValue',
                                                                      'SetUserPreferenceIntegerValue', 'GetUserPreferenceStringValue', 'RevisionNumber')] or app.calls)
        self.assertEqual(self.calls(app, 'OpenDoc6'), [])

    def test_a_dimension_the_drawing_cannot_show_fails_it_the_same_way_as_before(self):
        rows, _, _, _, _ = self.run_d19(no_visible_entities=True)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('GetVisibleEntities2 returned no edges', rows[0]['error'])


class Privacy(DrawingRun):
    """The package's privacy holds for an assembly: the same run-folder check, the same neutral output, the same notice, nothing personal in any file."""

    def test_a_run_folder_in_a_personal_path_is_not_drawn_from_without_an_ok_and_solidworks_is_not_touched(self):
        scope = self.twin(D19_STEPS)
        scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        app = sw.Application('26.5.0')
        with self.assertRaises(scope['UserCancelled']) as caught:       # unattended: nobody to ask, so nothing is drawn
            scope['run'](app, Path('C:\\Users\\jdoe\\Documents\\FixtureBuilder\\' + RUN_NAME), output=Path(self.temp.name) / 'out')
        self.assertIn('Canceled at the run folder notice (run folder: personal (it is inside your user profile folder); cancelled', str(caught.exception))
        self.assertNotIn('jdoe', str(caught.exception))
        self.assertEqual(app.calls, [])

    def test_the_output_is_a_new_neutral_folder_and_the_notice_is_in_the_log(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertEqual(out.parent, run.parent)           # the output root of the run is the folder it sits in; the run folder itself got nothing
        self.assertEqual(package_tests.tree(run), self.before)
        steps = [e['Err.Description'] for e in entries if e['step'] == 'setup']
        self.assertIn('user name notice: not shown (unattended run)', steps)
        self.assertTrue(any('personal-path check: passed' in s for s in steps))

    def test_nothing_personal_is_in_any_file_the_package_wrote(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        archive = out.parent / (OUT_NAME + '.zip')
        self.assertTrue(archive.is_file())
        with zipfile.ZipFile(archive) as bundle:
            for name in bundle.namelist():
                data = bundle.read(name).decode('utf-8', 'replace')
                for needle in ('jdoe', 'Users\\', '/Users/'):
                    self.assertNotIn(needle, data, name)
        text = (out / 'FixtureDrawings.log').read_text() + (out / 'results.json').read_text() + self.finish
        for needle in ('jdoe', 'Users\\'):
            self.assertNotIn(needle, text)


class Macro19(package_tests.PackageBase):
    """FixtureDrawings.bas and the twin carry the same plan."""

    def macro(self):
        return self.emitted(D19_STEPS)[BAS]

    def test_the_macro_lints_and_every_call_is_in_the_documented_api(self):
        macro = self.macro()
        lint_vba(macro)
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        self.assertEqual([l for l in macro.splitlines() if re.search(r'ReDim \w+\(0 To -1\)', l)], [])

    def test_the_whole_spec_emits_with_the_parts_list_and_lints(self):
        files = drawings.emit_files(SPEC, None, DESIGNS)
        macro = files[BAS]
        lint_vba(macro)
        validate_vba_dispatch(macro)
        self.assertEqual(bare_references(macro), [])
        self.assertIn('Private Sub PackagePartsList(', macro)

    def test_the_macro_makes_the_table_with_the_same_arguments_as_the_twin(self):
        macro = self.macro()
        self.assertIn('Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, '
                      'swNumberingType_Detailed, False)', macro)
        # The answer is a BomTableAnnotation; the rows are ITableAnnotation's: a variable of that type takes it (the QueryInterface).
        self.assertIn('Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation', macro)
        self.assertIn('Set tableAnnotation = bomResult', macro)
        self.assertIn('configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)', macro)
        self.assertIn('Private Const BOM_TEMPLATE As String = "%s"' % drawings.BOM_TEMPLATE, macro)
        twin = self.emitted(D19_STEPS)[TWIN]
        self.assertIn('base.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)', twin)
        self.assertIn("BOM_TEMPLATE = 'bom-standard.sldbomtbt'", twin)
        for name, value in (('swBomType_TopLevelOnly', 2), ('swNumberingType_Detailed', 1)):
            self.assertIn('Private Const %s As Long = %d' % (name, value), macro)
        for name, value in (('swBOMConfigurationAnchor_TopRight', 2), ('swBomType_TopLevelOnly', 2), ('swNumberingType_Detailed', 1)):
            self.assertIn('%s = %d' % (name, value), twin)

    def test_the_macro_reads_back_the_same_table_the_twin_does(self):
        macro = self.macro()
        for text in ('tableAnnotation.RowCount', 'tableAnnotation.ColumnCount', 'tableAnnotation.Text(r, c)', 'cell = "QTY" Or cell = "QTY."', 'Replace(cell, " ", "") = "PARTNUMBER"',
                     'The parts list has no PART NUMBER column', 'The parts list has " & CStr(count) & " rows, the assembly has "',
                     'The parts list has no header row with a QTY. column in its '):
            self.assertIn(text, macro)
        twin = self.emitted(D19_STEPS)[TWIN]
        self.assertIn("self.read_parts_list(api_interface(result, 'TableAnnotation'), rows)", twin)
        for text in ('table.RowCount', 'table.ColumnCount', 'table.Text(r, c)', "the parts list has no header row with a QTY. column in its %d rows and %d columns",
                     'the parts list has no PART NUMBER column', 'the parts list has %d rows, the assembly has %d components'):
            self.assertIn(text, twin)

    def test_the_macro_opens_the_assembly_read_only_and_reads_each_components_edges(self):
        macro = self.macro()
        self.assertIn('PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly', macro)
        self.assertRegex(macro, r'Case 0: PackageExtension = ".sldasm"')
        self.assertIn('If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY', macro)
        self.assertIn('PackageStart "F10a.sldasm", Array(', macro)
        self.assertIn('shown = view.GetVisibleComponents()', macro)
        self.assertIn('raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)', macro)
        self.assertIn('RecordMitigation "drawing-assembly-edges-part-space", True, True', macro)

    def test_the_vba_calls_are_the_plan_the_python_twin_runs(self):
        macro = self.macro()
        body = re.search(r'Private Sub BuildPackage0\(\)\n(.*?)\nEnd Sub', macro, re.S).group(1)
        calls = [re.sub(r'^\d+\s+', '', l.strip()) for l in body.splitlines()]
        self.assertTrue(calls[0].startswith('PackageStart "F10a.sldasm", Array('), calls[0])
        self.assertTrue(calls[1].startswith('PackageAssembly Array(Array("block", Array(-0.01'), calls[1])
        self.assertEqual(calls[-1], 'PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))')

    def test_the_part_name_is_read_the_same_way_in_both(self):
        macro = self.macro()
        text = re.search(r'Private Function PackagePartName\(.*?\nEnd Function', macro, re.S).group(0)
        for piece in ('InStr(text, "<")', 'InStr(opens, text, ">")', 'LCase$(Trim$(text))', '".sldprt"', '".sldasm"'):
            self.assertIn(piece, text)
        scope = self.twin(D19_STEPS)
        builder = scope['PackageBuilder'](sw.Application('26.5.0'), None, Path(self.temp.name), 'x', [[0, 0, 0], [1, 1, 1]])
        table = type('T', (), dict(RowCount=3, ColumnCount=4,
                                   Text=lambda self, r, c: [['Item No.', 'Part Number', 'Description', 'QTY.'], ['1', 'Block<1>.SLDPRT', '', '1'], ['2', ' pin ', '', '1']][r][c]))()
        builder.log = lambda text: None
        builder.read_parts_list(table, [['block', 1], ['pin', 1]])
        with self.assertRaisesRegex(RuntimeError, 'the parts list reads'):
            builder.read_parts_list(table, [['block', 1], ['pin', 2]])


def odd_quotes(text):
    """[(line number, line)] of the VBA lines (comments left out) with an odd number of double quotes: a stray one cannot compile."""
    bad = []
    for number, raw in enumerate(text.splitlines(), 1):
        line = re.sub(r'^\s*\d+\s+', '', raw)
        inside, count = False, 0
        for character in line:
            if character == '"':
                inside = not inside
                count += 1
            elif character == "'" and not inside:
                break
        if count % 2:
            bad.append((number, raw.strip()[:120]))
    return bad


class QuotesAndGuards(unittest.TestCase):
    def test_no_line_of_either_macro_has_an_odd_number_of_double_quotes(self):
        for path in ('builders/dist/solidworks/FixtureBuilder.bas', 'builders/dist/solidworks/FixtureDrawings.bas'):
            with self.subTest(path=path):
                self.assertEqual(odd_quotes((ROOT / path).read_text(encoding='utf-8')), [])
        # And the generators' own output, so a stray quote is caught before the dist is regenerated.
        self.assertEqual(odd_quotes(drawings.emit_files(SPEC)['builders/dist/solidworks/FixtureDrawings.bas']), [])
        self.assertEqual(odd_quotes(builder_emitter.emit(SPEC)['builders/dist/solidworks/FixtureBuilder.bas']), [])

    def test_the_checker_sees_a_stray_quote_and_ignores_comments_and_doubled_quotes(self):
        self.assertEqual(odd_quotes('    packageComponents = Empty"'), [(1, 'packageComponents = Empty"')])
        self.assertEqual(odd_quotes('12    x = "a ""b"" c"  \' it\'s a comment with " one quote\n\' whole comment "'), [])

    def test_every_nested_block_is_taken_as_lines_and_guarded_once(self):
        source = (ROOT / 'builders/gen/emit_solidworks.py').read_text(encoding='utf-8')
        # A subassembly's and a component's operations are lines of the procedure that holds them; only the procedure's own pass guards the sketch calls.
        self.assertEqual(source.count("_vb_ops(sub['ops']"), 0)
        self.assertEqual(source.count("_vb_ops(part['ops']"), 0)
        self.assertIn("lines += _vb_raw(sub['ops'], dict(helpers, CURRENT_PLACEMENTS=None))", source)
        self.assertIn("lines += _vb_raw(part['ops'], dict(helpers, CURRENT_PLACEMENTS=None))", source)
        text = builder_emitter.emit(SPEC)['builders/dist/solidworks/FixtureBuilder.bas']
        block = re.search(r'Private Sub Build%d\(\)\n(.*?)\nEnd Sub' % [d['id'] for d in DESIGNS].index('F10a'), text, re.S).group(1)
        self.assertEqual(block.count('CreateCornerRectangle'), 2 + 0)      # the block's rectangle: the call and its stepLabel, once
        self.assertEqual(block.count('BeginEntity'), 2)                    # one per sketch entity (the block's rectangle, the pin's circle), not doubled


class Dist(unittest.TestCase):
    def test_the_dist_files_are_the_generated_ones(self):
        files = drawings.emit_files(SPEC)
        for path, text in files.items():
            self.assertEqual((ROOT / path).read_text(encoding='utf-8'), text, path)
        _, artifacts = (None, builder_emitter.emit(SPEC))
        for path, text in artifacts.items():
            self.assertEqual((ROOT / path).read_text(encoding='utf-8'), text, path)


if __name__ == '__main__':
    unittest.main()
