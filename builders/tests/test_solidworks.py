"""Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed."""
from builders.gen.emit_solidworks import BUILDER_VERSION
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from builders.gen.emit_solidworks import emit, SUPPORTED_OPS, _designs
from builders.mock.solidworks_com import Application, Body, Edge, Face, Document, install_pywin32, prepare_topology


def source_spec():
    real = ROOT / 'builders/spec/recipes/solidworks.json'
    return json.loads((real if real.exists() else Path(__file__).with_name('fixtures_solidworks_sample.json')).read_text())


def runtime(spec):
    artifacts = emit(spec)
    scope = {'__name__': 'solidworks_under_test'}
    text = artifacts['builders/dist/solidworks/build_solidworks.py']
    compile(text, '<generated SolidWorks Python>', 'exec')
    exec(text, scope)
    return scope, artifacts


class GeneratedSolidWorksTests(unittest.TestCase):
    """Generate immutable source once per class; execute with fresh globals per test."""
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.prepare_runtime()

    @classmethod
    def prepare_runtime(cls):
        cls.generated_artifacts = emit(source_spec())
        cls.generated_code = compile(
            cls.generated_artifacts['builders/dist/solidworks/build_solidworks.py'],
            '<generated SolidWorks Python>', 'exec')

    @classmethod
    def tearDownClass(cls):
        for name in ('generated_code', 'generated_artifacts'):
            if name in vars(cls):
                delattr(cls, name)
        super().tearDownClass()

    def fresh_runtime(self):
        if 'generated_code' not in vars(type(self)):
            type(self).prepare_runtime()
        scope = {'__name__': 'solidworks_under_test'}
        exec(self.generated_code, scope)
        return scope, dict(self.generated_artifacts)


def lint_vba(text):
    """VBA-aware block lint (VB.NET's vbnc cannot compile COM VBA modules)."""
    if 'Option Explicit' not in text:
        raise AssertionError('Option Explicit missing')
    if '\t' in text:
        raise AssertionError('tabs in generated macro')
    stack = []
    procedure = []
    continuation = ''
    for number, raw in enumerate(text.splitlines(), 1):
        line = re.sub(r'^\s*\d+\s+', '', raw).strip()
        if not line or line.startswith("'"):
            continue
        # Ignore strings and comments when recognizing syntax.
        clean = re.sub(r'"(?:[^"]|"")*"', '""', line)
        clean = clean.split("'", 1)[0].strip()
        continuation += ' ' + clean.rstrip('_').strip()
        if clean.endswith('_'):
            continue
        clean, continuation = continuation.strip(), ''
        lower = clean.lower()
        if re.match(r'(public |private )?(sub|function) ', lower):
            stack.append('function' if 'function ' in lower else 'sub')
            procedure = []
        if stack:
            procedure.append(clean)
        closing = {'end sub':'sub', 'end function':'function', 'end if':'if',
                   'end select':'select', 'end with':'with'}
        token = closing.get(lower)
        if lower.startswith('next'):
            token = 'for'
        if lower.startswith('loop'):
            token = 'do'
        if token:
            if not stack or stack.pop() != token:
                raise AssertionError('unbalanced VBA at line %d: %s' % (number, raw))
            if token in ('sub', 'function'):
                joined = '\n'.join(procedure)
                for declaration in re.findall(r'(?im)^dim (.+)', joined):
                    for name in re.findall(r'(?:^|,)\s*(\w+)\s+as\b', declaration, re.I):
                        if len(re.findall(r'\b' + name + r'\b', joined, re.I)) < 2:
                            raise AssertionError('unused Dim ' + name)
        elif re.match(r'if .+ then$', lower):
            stack.append('if')
        elif lower.startswith('for '):
            stack.append('for')
        elif lower.startswith('do ') or lower == 'do':
            stack.append('do')
        elif lower.startswith('select case '):
            stack.append('select')
        elif lower.startswith('with '):
            stack.append('with')
    if stack or continuation:
        raise AssertionError('unclosed VBA blocks: ' + repr(stack))


class SolidWorksTests(unittest.TestCase):
    def setUp(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before tests')
        self.temp = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.temp.cleanup)
        self.modules = patch.dict(sys.modules, install_pywin32())
        self.modules.start()
        self.addCleanup(self.modules.stop)

    def run_mock(self, spec=None, app=None):
        scope, artifacts = runtime(spec or source_spec())
        app = app or Application()
        prepare_topology(scope, app)
        rows = scope['run'](app, self.temp.name)
        return scope, artifacts, app, rows

    def test_suppressed_fillets_remain_in_tree_and_restore_block(self):
        scope, artifacts = runtime(source_spec())
        scope['DESIGNS'] = [d for d in scope['DESIGNS'] if d['id'] in ('P04f', 'P04g', 'P04h')]
        app = Application()
        prepare_topology(scope, app)
        apply = scope['Builder'].apply
        checked = []

        def capture(builder, op):
            feature = apply(builder, op)
            if op.get('suppressed_in_tree'):
                self.assertIs(feature, builder.last)
                self.assertIs(feature, builder.doc.p04_fillet)
                self.assertIn(feature, builder.doc.tree)
                self.assertTrue(feature.IsSuppressed2(1, None)[0])
                self.assertEqual(feature.fillet_edges, 2 if app.current_identity() == 'P04h' else 1)
                body = app.bodies[0]
                body.app = app
                self.assertAlmostEqual(body.volume_m3() * 1e9, 6000)
                feature.SetSuppression2(1, 1, None)
                self.assertLess(body.volume_m3() * 1e9, 6000)
                feature.SetSuppression2(0, 1, None)
                self.assertAlmostEqual(body.volume_m3() * 1e9, 6000)
                checked.append(app.current_identity())
            return feature

        with patch.object(scope['Builder'], 'apply', capture):
            rows = scope['run'](app, self.temp.name, previous=[])
        self.assertEqual([r['status'] for r in rows], ['ok'] * 3, rows)
        self.assertEqual(checked, ['P04f', 'P04g', 'P04h'])
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('CheckFeatureSuppression feature', macro)
        self.assertIn('Feature suppression read-back failed', macro)
        lint_vba(macro)

        # P04f-h must fail closed when suppression fails or its read-back disagrees.
        from builders.mock.solidworks_com import Feature
        for fault in ('write', 'read'):
            app = Application()
            prepare_topology(scope, app)
            app.feature_suppression_fails = fault == 'write'
            with patch.object(Feature, 'IsSuppressed2', return_value=(False,)):
                rows = scope['run'](app, self.temp.name, previous=[])
            self.assertEqual([r['status'] for r in rows], ['failed'] * 3, rows)

    def test_every_recipe_and_twin_call_sequence(self):
        scope, artifacts, app, rows = self.run_mock()
        self.assertEqual([d['id'] for d in scope['DESIGNS']], [r['id'] for r in rows])
        cursor = 0
        for design, row in zip(scope['DESIGNS'], rows):
            with self.subTest(design=design['id']):
                try:
                    scope['preflight'](design)
                    # Round 5: revision 26 (this default mock) is older than the Corner Relief feature.
                    if scope['version_gate'](design):
                        raise scope['NotScripted'](scope['version_gate'](design)[1])
                except scope['NotScripted']:
                    self.assertEqual(row['status'], 'not_scripted', row)
                    self.assertTrue(row['error'])
                    self.assertEqual(row['files'], [])
                    continue
                self.assertEqual(row['status'], 'ok', row)
                while app.calls[cursor][0] != 'NewDocument':
                    cursor += 1
                # Round 9 probe mode: a recipe with candidates has one NewDocument .. CloseDoc window per candidate; the one that saves is checked.
                windows = []
                for _ in range(max(1, len(scope['probe_candidates'](design)))):
                    while app.calls[cursor][0] != 'NewDocument':
                        cursor += 1
                    end = next(i for i in range(cursor, len(app.calls)) if app.calls[i][0] == 'CloseDoc')
                    if any(o['kind'] == 'assembly' and any(k in o for k in ('subassembly', 'copy_part', 'part_configuration', 'build_part')) for o in design['ops']):
                        # Round 19: a subassembly is built and closed (its own NewDocument .. SaveAs .. CloseDoc) inside the top
                        # recipe's window; the window ends at the first CloseDoc after the top assembly is saved. Round 19b: so is a
                        # copy of a part (A23c, A26: OpenDoc6 .. SaveAs .. CloseDoc) made before the parts are placed. F10a: each component made in
                        # the recipe is a part document (NewDocument .. SaveAs .. CloseDoc) inside the top recipe's window too.
                        saved = next(i for i in range(cursor, len(app.calls)) if app.calls[i][:2] == ('SaveAs', design['id'] + '.sldasm'))
                        end = next(i for i in range(saved, len(app.calls)) if app.calls[i][0] == 'CloseDoc')
                    windows.append(app.calls[cursor:end])
                    cursor = end + 1
                calls = next((w for w in windows if any(c[0] == 'SaveAs' for c in w)), windows[0])
                is_assembly = any(o['kind'] == 'assembly' for o in design['ops'])
                is_drawing = any(o['kind'] == 'drawing' for o in design['ops'])
                feature_names = {'extrude':'FeatureExtrusion3', 'revolve':'FeatureRevolve2',
                    'fillet':'FeatureFillet3', 'chamfer':'InsertFeatureChamfer', 'shell':'InsertFeatureShell',
                    'loft':'InsertProtrusionBlend2', 'sweep':'InsertProtrusionSwept3',
                    'hole':'HoleWizard5', 'fillet_variable':'FeatureFillet3',
                    'pattern_rect':'FeatureLinearPattern3', 'pattern_circ':'FeatureCircularPattern4',
                    'app_specific':'InsertMirrorFeature', 'assembly':'AddComponent5'}
                sheet_names = {'base_flange':'InsertSheetMetalBaseFlange2', 'flange':'CreateFeature',
                    'hem':'InsertSheetMetalHem2', 'corner_round':'InsertSheetMetalBreakCorner'}
                feature_names_set_extra = set(sheet_names.values())
                expected = []
                feature_names_set = set(feature_names.values()) | {'FeatureCut4', 'AddMate5', 'MaterialPropertyValues', 'FeatureCircularPattern5', 'InsertWrapFeature2', 'InsertPart3'} | feature_names_set_extra
                feature_ops = []
                for op in design['ops']:
                    kind = op['kind']
                    if kind == 'sketch' or (kind == 'app_specific' and op['op'] in ('sketch3d', 'work_plane', 'parameter', 'configuration', 'display_state', 'helix_spiral', 'plane_normal_to_curve', 'world_axis', 'hide_sketch')):
                        continue
                    if kind == 'sheetmetal':
                        if op['action'] == 'flat_pattern':
                            continue
                        name = sheet_names[op['action']]
                        expected.append(name)
                        feature_ops.append(op)
                        continue
                    if kind == 'drawing':
                        continue  # the drawing's own call sequence is tested in test_solidworks_round7
                    name = feature_names[kind]
                    if kind == 'app_specific' and op['op'] == 'appearance':
                        name = 'MaterialPropertyValues'
                    if kind == 'app_specific' and op['op'] == 'wrap':
                        name = 'InsertWrapFeature2'
                    if kind == 'app_specific' and op['op'] == 'insert_part':
                        name = 'InsertPart3'
                    if kind == 'assembly':
                        if 'constraint' in op:
                            if op['constraint']['type'] == 'insert':
                                expected.append('AddMate5')
                                feature_ops.append(op)
                            name = 'AddMate5'
                        elif 'pattern' in op:
                            # Round 19b: a circular component pattern is FeatureCircularPattern5 (the part pattern is FeatureCircularPattern4).
                            name = 'FeatureCircularPattern5' if 'circular' in op['pattern'] else 'FeatureLinearPattern3'
                        elif 'subassembly' in op:
                            # Round 19: the subassembly's own parts go in first (one AddComponent5 per insert), then it is saved.
                            # Round 19b: a mate inside it (A24's pin to the block) is one AddMate5 in order.
                            sub_ops = [o for o in op['subassembly']['ops'] if 'insert' in o or 'constraint' in o]
                            expected += ['AddComponent5' if 'insert' in o else 'AddMate5' for o in sub_ops]
                            feature_ops += sub_ops
                            continue
                        elif 'build_part' in op:
                            # F10a: a component made in the recipe: its extrude is built in a part document of its own, before the component is placed.
                            inner = [o for o in op['build_part']['ops'] if o['kind'] == 'extrude']
                            expected += ['FeatureExtrusion3'] * len(inner)
                            feature_ops += inner
                            continue
                        elif 'move' in op:
                            # Round 23: the default mock has no drag operator (GetDragOperator answers Nothing), so each move of a part of a flexible
                            # subassembly goes on to the temporary Concentric mate (flexible-move-temporary-mate): one AddMate5 per move, before any
                            # SetTransformAndSolve2.
                            expected.append('AddMate5')
                            feature_ops.append(op)
                            continue
                        elif 'insert' not in op:
                            continue
                    feature_ops.append(op)
                    if kind == 'extrude' and scope['operation'](op) == 'cut':
                        name = 'FeatureCut4'
                    expected.append(name)
                self.assertEqual([c[0] for c in calls if c[0] in feature_names_set], expected)
                for op, call in zip(feature_ops, [c for c in calls if c[0] in feature_names_set]):
                    if op['kind'] == 'extrude':
                        if op.get('extent') == 'to_face':
                            self.assertEqual(call[4], 4)  # swEndCondUpToSurface
                        else:
                            self.assertAlmostEqual(call[6], op['distance']*.001)
                    elif op['kind'] == 'fillet':
                        self.assertAlmostEqual(call[2], op['r']*.001)
                    elif op['kind'] == 'shell':
                        self.assertAlmostEqual(call[1], op['thickness']*.001)
                    elif op['kind'] == 'chamfer':
                        self.assertAlmostEqual(call[6 if op['mode'] in ('two_distances', 'vertex') else 3], op['d1']*.001)
                        self.assertEqual(call[1], 0 if op['mode'] == 'vertex' else 4 | (1 if op.get('flip') else 0))
                    elif op['kind'] == 'revolve':
                        self.assertAlmostEqual(call[9],op.get('angle',360)*3.141592653589793/180)
                saves = [i for i,c in enumerate(calls) if c[0] == 'SaveAs']
                sub_files = [o['subassembly']['file'] + '.sldasm' for o in design['ops'] if o['kind'] == 'assembly' and 'subassembly' in o]
                # Round 19b: a copy of a part is saved once when it is made (A23c) and, with a configuration added, once more (A26); A23c saves it again after the edit.
                part_saves = [o['copy_part']['file'] + '.sldprt' for o in design['ops'] if o['kind'] == 'assembly' and 'copy_part' in o]
                part_saves += [o['part_configuration']['file'] + '.sldprt' for o in design['ops'] if o['kind'] == 'assembly' and 'part_configuration' in o] * 2
                # Round 19c: the edited source part is saved by the builder after the rebuild (A23c), before the assembly is.
                part_saves += [o['source_edit']['file'] + '.sldprt' for o in design['ops'] if o['kind'] == 'assembly' and 'source_edit' in o]
                # F10a: the components made in the recipe are saved (name.sldprt) in the order they are built, before the assembly.
                part_saves = [o['build_part']['file'] + '.sldprt' for o in design['ops'] if o['kind'] == 'assembly' and 'build_part' in o] + part_saves
                sub_files = part_saves + sub_files
                self.assertEqual([calls[i][1] for i in saves], sub_files + [design['id']+('.slddrw' if is_drawing else '.sldasm' if is_assembly else '.sldprt'),
                                                                design['id']+('.dxf' if is_drawing else '.step')])
                start = 0
                # A drawing is saved once with its properties blanked, then copied out as DXF.
                for save in (saves[:1] if is_drawing else saves):
                    before = calls[start:save]
                    self.assertEqual([c[1:] for c in before if c[0] == 'SummaryInfo'], [(2,'Fixture Builder'),(3,''),(4,''),(5,'Fixture Builder')])   # the neutral name in author and saved-by (2026.11.25.3)
                    # Every configuration is blanked, including the second one of the round-6 configuration recipes.
                    configs = ('', 'Default') + (('second',) if any(o.get('op') == 'configuration' for o in design['ops']) else ())
                    # Round 19b: the copy of the part has its Tall configuration from the second save on (A26).
                    if any('part_configuration' in o for o in design['ops']) and calls[save][1].endswith('-P01a.sldprt') and start > 0:
                        configs += (next(o['part_configuration']['name'] for o in design['ops'] if 'part_configuration' in o),)
                    self.assertEqual([(c[1],c[2],c[4]) for c in before if c[0]=='Add3'],
                        [(config,name,'') for config in configs for name in ('Author','Company','DrawnBy','CheckedBy')])
                    start = save+1
                # W05a is an inserted part alone: no sketch, so no dimension to read back.
                if not is_assembly and not is_drawing and any(o['kind'] == 'sketch' for o in design['ops']):
                    self.assertTrue(any(c[0]=='DimensionValue' for c in calls))
        self.assertEqual(app.preferences[78],203)
        self.assertEqual(app.calls[0], ('GetUserPreferenceToggle', 10))
        archive = next(Path(self.temp.name).glob('*.zip'))
        self.assertEqual(archive.name, f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}.zip')
        with zipfile.ZipFile(archive) as bundle:
            names = bundle.namelist()
            for row in rows:
                self.assertEqual(row['version'], '2018')
                self.assertEqual(row['build'], '5-0')
                for name in row['files']:
                    self.assertIn(f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}/'+name,names)
            stored = json.loads(bundle.read(f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}/results.json'))
            self.assertEqual(stored, rows)
            self.assertIn(f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}/FixtureBuilder.log', names)
            # A subassembly file (A12-sub.sldasm) is listed by every recipe that builds it and zipped once.
            self.assertEqual(len(names),2+len({name for r in rows for name in r['files']}))
        self.assertTrue(artifacts['builders/dist/solidworks/FixtureBuilder.bas'].startswith('Attribute VB_Name'))

    def test_dimension_prompt_guard_and_restore_on_recipe_error(self):
        spec = json.loads(Path(__file__).with_name('fixtures_solidworks_sample.json').read_text())
        for original in (True, False):
            for fail in (False, True):
                with self.subTest(original=original, fail=fail):
                    scope, artifacts = runtime(spec)
                    app = Application()
                    app.toggles[10] = original
                    prepare_topology(scope, app)
                    apply = scope['Builder'].apply

                    def apply_checked(builder, op):
                        self.assertFalse(app.toggles[10])
                        self.assertFalse(app.toggles[77])
                        self.assertFalse(app.toggles[329])
                        self.assertEqual(app.preferences[306], 1)
                        self.assertFalse(builder.doc.ShowFeatureErrorDialog)
                        result = apply(builder, op)
                        if fail:
                            raise RuntimeError('injected recipe failure')
                        return result

                    with tempfile.TemporaryDirectory(dir=self.temp.name) as output:
                        with patch.object(scope['Builder'], 'apply', apply_checked):
                            rows = scope['run'](app, output)
                    self.assertTrue(any(c[0] == 'AddDimension2' for c in app.calls))
                    self.assertEqual(rows[0]['status'], 'failed' if fail else 'ok')
                    self.assertIs(app.toggles[10], original)
                    self.assertTrue(app.toggles[77])
                    self.assertTrue(app.toggles[329])
                    self.assertEqual(app.preferences[306], 3)
                    self.assertTrue(app.currentdoc.ShowFeatureErrorDialog)
                    self.assertEqual(app.calls[:2], [('GetUserPreferenceToggle', 10),
                                                     ('SetUserPreferenceToggle', 10, False)])
                    self.assertEqual(app.calls[-1], ('SetUserPreferenceToggle', 10, original))

    def test_dimension_prompt_guard_restores_after_setup_error(self):
        scope, _ = runtime(source_spec())
        app = Application()
        app.toggles[10] = True
        with patch.object(app, 'RevisionNumber', side_effect=RuntimeError('setup failed')):
            with self.assertRaisesRegex(RuntimeError, 'setup failed'):
                scope['run'](app, self.temp.name)
        self.assertTrue(app.toggles[10])
        self.assertTrue(app.toggles[77])

    def test_mock_rejects_interactive_dimension(self):
        app = Application()
        app.SetUserPreferenceToggle(10, True)
        with self.assertRaisesRegex(RuntimeError, 'Modify dialog'):
            Document(app).AddDimension2(0, 0, 0)

    def test_vba_prompt_guard_covers_defaults_success_and_error(self):
        _, artifacts = runtime(source_spec())
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        main = macro.split('Public Sub main()', 1)[1].split('End Sub', 1)[0]
        self.assertIn('Private Const swInputDimValOnCreate As Long = 10', macro)
        self.assertLess(main.index('app.SetUserPreferenceToggle swInputDimValOnCreate, False'),
                        main.index('revision = app.RevisionNumber()'))
        self.assertIn('On Error GoTo Fatal', main)
        # The default output root is Public\Documents\FixtureBuilder (a folder with no user name in it), no longer the user's Documents.
        self.assertIn('If Len(target) = 0 Then target = DefaultOutputRoot()', main)
        self.assertNotIn('SpecialFolders("MyDocuments"), "FixtureBuilder")', macro)
        self.assertNotIn('CurDir', main)
        self.assertNotIn('InputBox(', main)
        self.assertIn('Resume Cleanup', main)
        self.assertIn('GoTo Cleanup', main)
        self.assertNotIn('Exit Sub', main)
        cleanup = main.split('Cleanup:', 1)[1]
        self.assertIn('If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput', cleanup)
        self.assertLess(cleanup.index('swInputDimValOnCreate, oldInput'), cleanup.index('MsgBox'))
        self.assertIn('app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)', macro)
        self.assertIn('doc.ShowFeatureErrorDialog = False', macro)
        self.assertIn('If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors', macro)
        lint_vba(macro)

    def test_samples_are_still_executable(self):
        spec=json.loads(Path(__file__).with_name('fixtures_solidworks_sample.json').read_text())
        from builders.gen.core import validate_spec
        validate_spec(spec)
        _,_,_,rows=self.run_mock(spec)
        self.assertEqual([r['status'] for r in rows],['ok','ok','ok','not_scripted'])

    def test_vba_structure_and_tools(self):
        _, artifacts = runtime(source_spec())
        lint_vba(artifacts['builders/dist/solidworks/FixtureBuilder.bas'])
        # vbnc compiles VB.NET, not VBA; record availability without claiming compilation.
        self.assertIsInstance(bool(shutil.which('vbnc') and shutil.which('mono')),bool)

    def test_lint_rejects_bad_blocks_and_unused_declarations(self):
        for bad in ('Option Explicit\nSub main()\nIf True Then\nEnd Sub',
                    'Option Explicit\nSub main()\nDim abandoned As Long\nEnd Sub'):
            with self.assertRaises(AssertionError):
                lint_vba(bad)

    def test_selector_zero_and_ambiguous_matches_fail(self):
        scope,_=runtime(source_spec()); app=Application(); doc=Document(app)
        query={'edge':{'through':[0,0,0],'dir':'X'}}
        for bodies,count in (([],0),([Body([Edge(app),Edge(app)])],2)):
            app.bodies=bodies
            with self.assertRaisesRegex(RuntimeError,'matched %d entities'%count):
                scope['resolve'](doc,query)
        app.bodies=[Body([Edge(app)])]
        self.assertIs(scope['resolve'](doc,query),app.bodies[0].edges[0])
        app.bodies=[Body([Edge(app,(1.0001e-7,0,0))])]
        with self.assertRaisesRegex(RuntimeError,'matched 0'):
            scope['resolve'](doc,query)

    def test_unsupported_preflight_no_document_and_old_version(self):
        spec=json.loads(Path(__file__).with_name('fixtures_solidworks_sample.json').read_text())
        _,_,app,rows=self.run_mock(spec,Application('25.0.0'))
        self.assertTrue(all(r['status']=='not_scripted' for r in rows))
        self.assertFalse(any(c[0]=='NewDocument' for c in app.calls))

    def test_save_failure_report_and_preference_restore(self):
        spec=json.loads(Path(__file__).with_name('fixtures_solidworks_sample.json').read_text())
        app=Application(); app.save_error=32
        _,_,app,rows=self.run_mock(spec,app)
        self.assertTrue(all(r['status']=='failed' for r in rows[:3]))
        self.assertEqual(rows[0]['error'],'S01a: save SaveAs: SolidWorks SaveAs error 32')
        self.assertEqual(app.preferences[78],203)
        with zipfile.ZipFile(next(Path(self.temp.name).glob('*.zip'))) as bundle:
            self.assertEqual({Path(n).name for n in bundle.namelist()}, {'results.json', 'FixtureBuilder.log'})
        self.assertEqual(list(Path(self.temp.name).rglob('*.sldprt')),[])

    def test_privacy_failure_prevents_save(self):
        spec=json.loads(Path(__file__).with_name('fixtures_solidworks_sample.json').read_text())
        app=Application(); app.property_error=1
        _,_,app,rows=self.run_mock(spec,app)
        self.assertFalse(any(c[0]=='SaveAs' for c in app.calls))
        self.assertTrue(all(r['status']=='failed' for r in rows[:3]))
        self.assertEqual(rows[0]['error'],'S01a: privacy Add3: custom property blanking failed: Author')

    def test_unsupported_operations_each_have_reasons(self):
        scope,_=runtime(source_spec())
        for kind in ('hole','fillet_variable','pattern_rect','pattern_circ','thread',
                     'sheetmetal','assembly','drawing','app_specific'):
            with self.subTest(kind=kind):
                with self.assertRaisesRegex(scope['NotScripted'],kind):
                    scope['preflight']({'id':'unsupported','scripted':True,'ops':[{'kind':kind}]})

    def test_error_privacy_and_face_ambiguity(self):
        scope,_=runtime(source_spec())
        self.assertEqual(scope['safe_error'](RuntimeError('failed C:\\Users\\private\\part.sldprt')), 'failed <path>')
        app=Application();doc=Document(app)
        selector={'face':{'contains':[0,0,0],'normal':'+Z'}}
        for faces in ([Face(app,normal=(0,1,0))],[Face(app),Face(app)]):
            app.bodies=[Body(faces=faces)]
            with self.assertRaises(RuntimeError):scope['resolve'](doc,selector)

    def test_generated_artifact_scope_and_determinism(self):
        _,a=runtime(source_spec()); _,b=runtime(source_spec())
        self.assertEqual(a,b)
        self.assertEqual(len(a),2)
        for key in a:self.assertTrue(key.startswith('builders/dist/solidworks/'))

    def test_inheritance_and_replacement(self):
        designs=_designs(source_spec()); byid={d['id']:d for d in designs}
        if 'P04d' in byid:
            self.assertEqual([o['kind'] for o in byid['P04d']['ops']],['sketch','extrude','fillet_variable'])
            self.assertEqual(byid['P01b']['ops'][1]['distance'],12)


if __name__ == '__main__':
    unittest.main()

class DesignSelectionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.scope, cls.artifacts = runtime(source_spec())

    def test_selection_parsing_and_empty(self):
        designs = self.scope['DESIGNS']
        identity = designs[0]['id']
        selected, unknown = self.scope['select_designs']('  ' + identity.lower() + ', ' + identity.upper() + ' missing missing')
        self.assertIn(identity, [d['id'] for d in selected])
        self.assertEqual(unknown, ['missing'])
        self.assertEqual(self.scope['select_designs']('')[0], designs)

    def test_dependencies(self):
        for design in self.scope['DESIGNS']:
            dependencies = self.scope['design_dependencies'](design)
            if dependencies:
                selected, _ = self.scope['select_designs'](design['id'])
                self.assertTrue(set(dependencies) <= {d['id'] for d in selected})

    def test_step_fallback_and_headers(self):
        app = Application()
        notes = []
        with patch.object(app, 'SetUserPreferenceIntegerValue', return_value=True) as setter, \
             patch.object(app, 'GetUserPreferenceIntegerValue', return_value=203), \
             patch.dict(self.scope, log_line=lambda *args: notes.append(args[-1])):
            self.scope['configure_step'](app, None)
        self.assertEqual([call.args for call in setter.call_args_list], [(78, 214), (78, 242)])
        self.assertTrue(any('read-back 203' in note for note in notes))
        for schema in ('AUTOMOTIVE_DESIGN', 'AP242_MANAGED_MODEL_BASED_3D_ENGINEERING', 'CONFIG_CONTROL_DESIGN'):
            self.assertEqual(self.scope['step_schema']("FILE_SCHEMA(('" + schema + "'));"), schema)

    def test_macro_selection_and_result_marker(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('If onlyActive Then RunsHere = onlyMembers.Exists(DesignId(index))', macro)
        self.assertIn('""only_designs""', macro)
        self.assertIn('SetupOnlyDesigns', macro)

    def test_filtered_results_marker(self):
        with tempfile.TemporaryDirectory() as directory:
            folder = Path(directory)
            rows = [{'id': 'example', 'files': []}]
            with patch.dict(self.scope, ONLY_ACTIVE=[True], ONLY_DESIGNS=['example']):
                self.scope['write_results'](folder, rows)
            self.assertEqual(json.loads((folder / 'results.json').read_text())[0]['only_designs'], ['example'])

    def test_launcher_unattended_selection(self):
        from builders.gen import emit_solidworks_launcher
        text = Path(emit_solidworks_launcher.__file__).read_text()
        start = text.index('If Len(Environ$("FIXTURE_UNATTENDED")) = 0 Then')
        end = text.index('End If', start)
        self.assertIn('Only these designs (ids separated by spaces; empty = all)', text[start:end])
        self.assertIn('"OnlyDesigns", answer', text[start:end])
