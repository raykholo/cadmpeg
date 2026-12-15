# P33 adds one design (scripted in Inventor; a named gap in SolidWorks).
# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Contract tests: generated Python executes against the recording COM model.

Run: TMPDIR=$HOME/builds/builders/inventor/tmp \
     PYTHONDONTWRITEBYTECODE=1 python3 -m unittest discover -s builders/tests -p 'test_inventor*.py' -v
"""
import copy
import importlib.util
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import types
import unittest
from unittest.mock import patch
import zipfile

ROOT = Path(__file__).resolve().parents[2]
# emit_inventor imports version_guard by bare name when it is loaded from its file.
sys.path.insert(0, str(ROOT / 'builders' / 'gen'))
LANE_TMP = Path(os.environ['TMPDIR'])
LANE_TMP.mkdir(parents=True, exist_ok=True)


def module_at(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


emitter = module_at('inventor_emitter', ROOT/'builders/gen/emit_inventor.py')
mock = module_at('inventor_com_mock', ROOT/'builders/mock/inventor_com.py')
SAMPLE = json.loads((ROOT/'builders/tests/fixtures_inventor_sample.json').read_text())
REAL = ROOT/'builders/spec/recipes/inventor.json'


def generated(spec):
    result = emitter.emit(spec)
    script = next(text for path, text in result.items() if path.endswith('.py'))
    module = types.ModuleType('generated_inventor')
    exec(compile(script, 'generated_inventor.py', 'exec'), module.__dict__)
    return module


FINAL_METHODS = {
    'extrude': 'ExtrudeFeatures.Add', 'revolve': 'RevolveFeatures.AddByAngle',
    'hole': None, 'fillet': 'FilletFeatures.AddSimple', 'fillet_variable': 'FilletFeatures.Add',
    'chamfer': None, 'pattern_rect': 'RectangularPatternFeatures.AddByDefinition',
    'pattern_circ': 'CircularPatternFeatures.AddByDefinition', 'shell': 'ShellFeatures.Add',
    'loft': 'LoftFeatures.Add', 'sweep': 'SweepFeatures.Add', 'thread': 'ThreadFeatures.Add',
}


def feature_method(op):
    if op['type'] == 'hole':
        kind = {'simple':'Drilled','counterbore':'CBore','countersink':'CSink'}[op.get('hole_type','simple')]
        return 'HoleFeatures.Add'+kind+('ByThroughAllExtent' if op.get('through_all') else 'ByDistanceExtent')
    if op['type'] == 'chamfer':
        return 'ChamferFeatures.' + {'distance':'AddUsingDistance','two_distances':'AddUsingTwoDistances','distance_angle':'AddUsingDistanceAndAngle'}[op.get('mode','distance')]
    if op['type'] == 'app_specific':
        if op.get('op') == 'coil':
            return 'CoilFeatures.'+{'pitch_revolution':'AddByPitchAndRevolution','revolution_height':'AddByRevolutionAndHeight','pitch_height':'AddByPitchAndHeight','spiral':'AddSpiral'}[op['params']['size_type']]
        if op.get('op') == 'split':
            return 'SplitFeatures.'+{'solid':'SplitBody','trim':'TrimSolid','face':'SplitFaces'}[op['params']['method']]
        return {'parameter':'UserParameters.AddByExpression','mirror':'MirrorFeatures.Add', 'sketch3d':'Sketches3D.Add', 'interpolation_spline_sketch':'SketchSplines.Add', 'view_representation':'DesignViewRepresentations.Add'}.get(op.get('op'))
    if op['type'] == 'sheetmetal':
        return {'base_flange':'FaceFeatures.Add','face':'FaceFeatures.Add','flange':'FlangeFeatures.Add','flat_pattern':'SheetMetal.Unfold', 'corner_round':'CornerRoundFeatures.Add', 'contour_flange':'ContourFlangeFeatures.Add', 'bend':'BendFeatures.Add', 'hem':'HemFeatures.Add', 'unfold':'UnfoldFeatures.Add', 'refold':'RefoldFeatures.Add', 'cut':'CutFeatures.Add'}.get(op.get('action'))
    if op['type'] == 'assembly':
        if 'insert' in op:
            return 'Occurrences.Add'
        if 'pattern' in op:
            return 'OccurrencePatterns.AddRectangularPattern'
        if 'constraint' in op:
            return 'AssemblyConstraints.Add'+op['constraint']['type'].capitalize()+'Constraint'
        return None
    return FINAL_METHODS.get(op['type'])


def is_asm2(design_id):
    """A11 to A26: the assembly recipes with placements, subassemblies, joints, mirror, flexible and iPart."""
    return design_id == 'A27a' or bool(re.fullmatch(r'A(1[1-9]|2[0-6])[a-z]', design_id))


def lint_vb(text):
    """Token-aware block lint, declarations used, whitespace and editor directives."""
    errors, stack = [], []
    if not text.startswith('Option Explicit On\n'):
        errors.append('Option Explicit On missing')
    if '\t' in text or any(line.rstrip() != line for line in text.splitlines()):
        errors.append('tabs/trailing whitespace')
    # Strip VB quoted strings (doubled quotes are escaped), then comments.
    code = '\n'.join(re.sub(r'"(?:[^"]|"")*"', '""', line).split("'",1)[0] for line in text.splitlines())
    for number, line in enumerate(code.replace(':', '\n').splitlines(), 1):
        line = line.strip()
        close = re.match(r'End (Sub|Function|If|Select|Try|Using|With)\b', line, re.I)
        if close or re.match(r'Next\b', line, re.I):
            kind = close[1].lower() if close else 'for'
            if not stack or stack[-1][0] != kind:
                errors.append('unbalanced '+kind+' at '+str(number))
            else:
                stack.pop()
            continue
        opening = re.match(r'(?:(?:Public|Private|Friend|Shared|Overrides) )*(Sub|Function)\b', line, re.I)
        if not opening:
            opening = re.match(r'(For|Select|Try|Using|With)\b', line, re.I)
        if opening:
            stack.append((opening[1].lower(), number))
        elif re.match(r'If\b.*\bThen\s*$', line, re.I):
            stack.append(('if', number))
    errors += ['unclosed '+kind+' at '+str(n) for kind,n in stack]
    for name in re.findall(r'\bDim\s+(\w+)', code, re.I):
        if len(re.findall(r'\b'+re.escape(name)+r'\b',code,re.I)) < 2:
            errors.append('unused Dim '+name)
    return errors


class InventorContractTests(unittest.TestCase):
    def test_shell_uses_shared_typed_interop_with_logged_fallback(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        self.assertEqual(vb.count('Function InteropCall('), 1)
        self.assertIn('System.IO.Directory.GetDirectories(gac, "v4.0_20.*")', vb)
        self.assertIn('Array.Sort(folders, Function(left As String, right As String)', vb)
        self.assertIn('System.Reflection.Assembly.LoadFrom(assemblyPath)', vb)
        self.assertIn('kind.GetMethod(method)', vb)
        self.assertIn('[Enum].ToObject(interop.GetType(parameters(i).ParameterType.FullName), raw(i))', vb)
        self.assertIn('member.Invoke(ComProxy.Unwrap(target), raw)', vb)
        self.assertIn('Throw ex.InnerException', vb)
        shell = vb.split('        Case "shell"', 1)[1].split('        Case "loft"', 1)[0]
        self.assertIn('InteropCall("ShellFeatures", f.ShellFeatures, "CreateShellDefinition"', shell)
        self.assertIn('Function() f.ShellFeatures.CreateShellDefinition(shell_removed, CDbl(o("thickness"))/10, shell_shellDirection)', shell)
        self.assertLess(shell.index('" shell CreateShellDefinition"'), shell.index('InteropCall('))
        helper = vb.split('Function InteropCall(', 1)[1].split('End Function', 1)[0]
        self.assertLess(helper.index('If folders.Length = 0 Then'), helper.index('Return fallback()'))
        self.assertIn('interop late-bound fallback ', helper)
        self.assertIn('interop typed ', helper)

    def test_sheet_metal_style_requires_cast_including_copies(self):
        module, design = self.real_design('S01a')
        app = mock.Application(design)
        style = mock.GenericStyle(mock.Settings(app, "SheetMetalStyle"))
        with self.assertRaises(AttributeError):
            style.Thickness = "1 mm"
        typed = module.sheet_metal_style(style)
        typed.Thickness = "1 mm"
        copied = typed.Copy("TestRule")
        with self.assertRaises(AttributeError):
            copied.Thickness = "2 mm"
        module.sheet_metal_style(copied).Thickness = "2 mm"
        # Dynamic dispatch already exposes the subtype's members.
        dynamic = mock.Settings(app, "SheetMetalStyle")
        self.assertIs(module.sheet_metal_style(dynamic), dynamic)

    def test_failed_com_call_names_the_operation(self):
        module, design = self.real_design('P01a')
        builder = module.Builder.__new__(module.Builder)
        builder.check_clock = lambda: None
        builder.select = lambda selector: object()
        def fail(*args):
            raise RuntimeError("E_INVALIDARG")
        builder.cd = types.SimpleNamespace(Constraints=types.SimpleNamespace(AddMateConstraint=fail))
        op = {"type": "assembly", "constraint": {"type": "mate", "a": {}, "b": {}}}
        with self.assertRaisesRegex(RuntimeError, r"E_INVALIDARG .*at AddMateConstraint"):
            builder.run(op)

    def test_rpc_restarts_retry_once_and_continue_with_the_next_recipe(self):
        from unittest import mock as patching
        for code, crashes, on_close in ((-2147023174, 1, False),
                                        (-2147023170, 2, False),
                                        (0x800706BA, 1, True)):
            with self.subTest(code=code, crashes=crashes, on_close=on_close):
                module, first = self.real_design('P01a')
                second = copy.deepcopy(first)
                second['id'] = 'NEXT'
                apps = [mock.Application(first, major=30) for _ in range(crashes + 1)]
                remaining = [crashes]
                armed = [False]
                original = module.Builder.run
                closed = mock.Document.Close
                def fail():
                    if remaining[0]:
                        remaining[0] -= 1
                        raise RuntimeError(code, 'RPC disconnected')
                def run(builder, op):
                    armed[0] = True
                    if not on_close:
                        fail()
                    return original(builder, op)
                def close(doc, *args):
                    if on_close and armed[0]:
                        fail()
                    return closed(doc, *args)
                with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                    mock.prepare_design(apps[0], first, directory, module)
                    with patching.patch.object(module, 'start_inventor', side_effect=apps[1:]) as restart, \
                         patching.patch.object(module.Builder, 'run', run), \
                         patching.patch.object(mock.Document, 'Close', close):
                        rows = module.run_recipes(apps[0], directory, [first, second], shared=True)
                    self.assertEqual(restart.call_count, crashes)
                    self.assertEqual([r['id'] for r in rows], ['P01a', 'NEXT'])
                    self.assertEqual(rows[1]['status'], 'ok', rows[1]['error'])
                    self.assertEqual(rows[0]['status'], 'failed' if crashes == 2 else 'ok')
                    self.assertEqual(len(rows[0]['failed_attempts']), crashes)
                    self.assertEqual(rows[0]['failed_attempts'][0]['error'],
                                     'Inventor stopped responding during P01a')
                    log = (Path(directory) / 'run.log').read_text()
                    self.assertEqual(log.count('Inventor restarted after P01a'), crashes)
                    self.assertEqual(log.count('RETRY P01a'), 1)

    def test_rpc_hresult_detection_ignores_other_com_failures(self):
        module, _ = self.real_design('P01a')
        self.assertTrue(module.rpc_disconnected(RuntimeError(-2147352567, 'Exception',
                                                            (None, None, None, None, None, 0x800706BE))))
        self.assertFalse(module.rpc_disconnected(RuntimeError(-2147467259, 'Unspecified error')))

    def test_diffuse_asset_is_cast_before_value_access(self):
        module = generated(SAMPLE)
        for did in ('P15a', 'P15b'):
            with self.subTest(recipe=did):
                generic = object()
                concrete = types.SimpleNamespace()
                asset = types.SimpleNamespace(Item=lambda name: generic)
                candidate = types.SimpleNamespace(Item=lambda name: generic,
                                                  CopyTo=lambda doc, replace: asset)
                collection = types.SimpleNamespace(Count=1, Item=lambda index: candidate)
                libraries = types.SimpleNamespace(Count=1, Item=lambda index:
                                                 types.SimpleNamespace(AppearanceAssets=collection))
                app = types.SimpleNamespace(AssetLibraries=libraries, TransientGeometry=None,
                    TransientObjects=types.SimpleNamespace(CreateColor=lambda *rgb: rgb))
                doc = types.SimpleNamespace(ComponentDefinition=None,
                    AppearanceAssets=types.SimpleNamespace(Count=0))
                casts = []
                def cast(value, interface):
                    self.assertIs(value, generic)
                    self.assertEqual(interface, 'ColorAssetValue')
                    casts.append(interface)
                    return concrete
                module.typed_object = cast
                builder = module.Builder(app, doc)
                self.assertIs(builder.appearance_asset('red'), asset)
                self.assertEqual(concrete.Value, module.COLORS['red'])
                self.assertEqual(casts, ['ColorAssetValue'])

    def test_sheetmetal_reacquires_and_casts_definition_after_subtype_switch(self):
        module = generated(SAMPLE)
        events = []
        raw, cast = object(), object()

        class Part:
            @property
            def ComponentDefinition(self):
                events.append('definition')
                return raw

            def __setattr__(self, name, value):
                events.append((name, value))

        def typed(obj, interface):
            self.assertIs(obj, raw)
            self.assertEqual(interface, 'SheetMetalComponentDefinition')
            events.append('cast')
            return cast

        module.typed_object = typed
        builder = module.Builder(types.SimpleNamespace(TransientGeometry=None), Part(), sheetmetal=True)
        self.assertIs(builder.cd, cast)
        self.assertEqual(events, [('SubType', '{9C464203-9BAE-11D3-8BAD-0060B0CE6BB4}'), 'definition', 'cast'])
        script = next(text for path, text in emitter.emit(SAMPLE).items() if path.endswith('.py'))
        self.assertIn('sheetmetal=any(op["type"] == "sheetmetal"', script)
        self.assertLess(script.index('self.cd = sheet_metal_definition(doc)'), script.index('self.cd.ActiveSheetMetalStyle'))

    def test_sheetmetal_initialization_errors_name_the_failed_step(self):
        module = generated(SAMPLE)
        def fail(*args):
            raise ValueError('COM failure')
        module.typed_object = fail
        with self.assertRaisesRegex(RuntimeError, 'casting to SheetMetalComponentDefinition failed') as caught:
            module.sheet_metal_definition(types.SimpleNamespace(ComponentDefinition=object()))
        self.assertIsInstance(caught.exception.__cause__, ValueError)

        class Part:
            __setattr__ = fail
        with self.assertRaisesRegex(RuntimeError, 'setting PartDocument.SubType failed'):
            module.sheet_metal_definition(Part())

    def test_mock_refuses_extent_direction_and_operation_values_the_real_api_refuses(self):
        # Inventor answers E_INVALIDARG; the mock raises ValueError at every entry point that takes them.
        module, design = self.real_design('P01a')
        app = mock.Application(design, major=22)
        good_directions, good_operations = (20993, 20994, 20995), (20481, 20482, 20483, 20484, 20485)
        bad = (0, 1, 20480, 20486, 20992, 20996, 20993.0, True, '20993', None)
        # 20483 is kIntersectOperation (valid for operations, which the builder emits for op 'intersect') but no extent direction
        bad_directions, bad_operations = bad + (20483,), bad + (20995,)
        def definition(method='ExtrudeFeatures.CreateExtrudeDefinition'):
            return mock.Definition(app, method, ())
        for value in good_directions:
            for attribute in ('Direction', 'ExtentDirection'):
                setattr(definition(), attribute, value)
            definition().SetThroughAllExtent(value)
            definition().SetDistanceExtent(1.0, value)
            definition().SetDistanceHeightExtent(1.0, value, 75522)
        for value in good_operations:
            definition().Operation = value
            mock.Methods(app, 'ExtrudeFeatures').CreateExtrudeDefinition(object(), value)
        for value in bad_directions:
            with self.subTest(direction=value):
                for attribute in ('Direction', 'ExtentDirection'):
                    with self.assertRaisesRegex(ValueError, 'unknown PartFeatureExtentDirectionEnum'):
                        setattr(definition(), attribute, value)
                with self.assertRaises(ValueError):
                    definition().SetThroughAllExtent(value)
                with self.assertRaises(ValueError):
                    definition().SetDistanceExtent(1.0, value)
                with self.assertRaises(ValueError):
                    definition().SetDistanceHeightExtent(1.0, value, 75522)
                with self.assertRaises(ValueError):
                    mock.Methods(app, 'RevolveFeatures').AddByAngle(object(), object(), 1.0, value, 20481)
                with self.assertRaises(ValueError):
                    mock.Methods(app, 'HoleFeatures').AddDrilledByThroughAllExtent(object(), 1.0, value)
                with self.assertRaises(ValueError):
                    mock.Methods(app, 'HoleFeatures').AddDrilledByDistanceExtent(object(), 1.0, 1.0, value, 0, 0)
        for value in bad_operations:
            with self.subTest(operation=value):
                with self.assertRaisesRegex(ValueError, 'unknown PartFeatureOperationEnum'):
                    definition().Operation = value
                with self.assertRaises(ValueError):
                    mock.Methods(app, 'ExtrudeFeatures').CreateExtrudeDefinition(object(), value)
                for method in ('LoftFeatures.CreateLoftDefinition', 'SweepFeatures.CreateSweepDefinition'):
                    owner, name = method.split('.')
                    args = [object(), value] if owner == 'LoftFeatures' else [104449, object(), object(), value]
                    with self.assertRaises(ValueError):
                        getattr(mock.Methods(app, owner), name)(*args)
                with self.assertRaises(ValueError):
                    mock.Methods(app, 'RevolveFeatures').AddByAngle(object(), object(), 1.0, 20993, value)
                for method in ('AddByPitchAndRevolution', 'AddSpiral'):
                    with self.assertRaises(ValueError):
                        getattr(mock.Methods(app, 'CoilFeatures'), method)(object(), object(), 1.0, 1.0, value, False, False)

    def execute(self, module, design, major=22, configure=None, status='ok'):
        app = mock.Application(design, major=major)
        if configure:
            configure(app)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory, module)
            rows = module.run(app, directory, [design])
            row = rows[0]
            folder = 'Inventor-%s-Build-171' % (major + 1996)
            root = Path(directory)/('build_inventor-Inventor-' + module.BUILDER_VERSION)
            self.assertEqual((root/'run.log').read_text().splitlines()[0], str(root))
            self.assertEqual(row['output_folder'], root.name)
            self.assertEqual(json.loads((root/'results.json').read_text()), rows)
            self.assertEqual(row['id'], design['id'])
            self.assertEqual((row['app'],row['version'],row['build']), ('Inventor',str(major + 1996),'Build-171'))
            self.assertIsInstance(row['seconds'], (int,float))
            with zipfile.ZipFile(root/(folder + '.zip')) as archive:
                expected = {folder + '/results.json', folder + '/run.log'}
                expected.update(folder+'/'+f for f in row['files'])
                self.assertEqual(set(archive.namelist()), expected)
            if row['status'] == 'not_scripted':
                self.assertTrue(row['error'])
                self.assertEqual(row['files'], [])
                self.assertFalse(any(call[0] == 'Document.SaveAs' for call in app.calls))
                return app, row
            if status == 'failed':
                self.assertEqual(row['status'], 'failed')
                return app, row
            self.assertEqual(row['status'], 'ok', (design['id'], row['error']))
            self.assertEqual(row['error'], '')
            self.assertEqual(row['files'], [design['id']+('.iam' if any(o['type']=='assembly' for o in design['ops']) else '.ipt'), design['id']+'.step'])
            self.assertTrue(all(Path(f).name == f for f in row['files']))
            names = [call[0] for call in app.calls]
            self.assertLess(names.index('Document.SaveAs'), names.index('STEP.SaveCopyAs'))
            self.assertLess(names.index('STEP.SaveCopyAs'), names.index('Document.Close'))
            blanks = [call for call in app.calls if call[0] == 'Property.Value']
            self.assertEqual({call[1] for call in blanks}, set(module.PRIVACY))
            self.assertTrue(all(call[2] == ('Fixture Builder' if call[1] in ('Author', 'Last Saved By') else '') for call in blanks))
            self.assertLess(max(i for i,c in enumerate(names) if c == 'Property.Value'), names.index('Document.SaveAs'))
            actual = [c[0] for c in app.calls if c[0] in set(FINAL_METHODS.values()) or (c[0].startswith(('HoleFeatures.Add','ChamferFeatures.Add','AssemblyConstraints.Add','Occurrences.Add','OccurrencePatterns.Add','FaceFeatures.Add','FlangeFeatures.Add','SheetMetal.Unfold','UserParameters.AddByExpression','MirrorFeatures.Add','CornerRoundFeatures.Add','ContourFlangeFeatures.Add','CoilFeatures.Add','SplitFeatures.Split','SplitFeatures.Trim','BendFeatures.Add','UnfoldFeatures.Add','RefoldFeatures.Add','CutFeatures.Add','HemFeatures.Add','Sketches3D.Add','SketchSplines.Add','DesignViewRepresentations.Add','RectangularPatternFeatures.Add','CircularPatternFeatures.Add')))]
            if configure:  # a retried feature appears twice
                actual = [name for position, name in enumerate(actual) if position == 0 or name != actual[position-1]]
            expected = [feature_method(op) for op in design['ops'] if feature_method(op) is not None]
            if major < 22:
                expected = [name.replace('PatternFeatures.AddByDefinition', 'PatternFeatures.Add') for name in expected]
                # Inventor 2016-2021: a two-direction rectangular pattern is two one-direction patterns (the second takes the first as a parent)
                expected = [name for op in design['ops'] if feature_method(op) is not None
                            for name in [feature_method(op).replace('PatternFeatures.AddByDefinition', 'PatternFeatures.Add')] * (2 if op['type'] == 'pattern_rect' and op.get('dir2') else 1)]
            if any(op['type'] == 'loft' and 'rail' in op for op in design['ops']):
                expected.insert(expected.index('LoftFeatures.Add'), 'Sketches3D.Add')
            self.assertEqual(actual, expected)
            if any(op['type']=='sketch' and op.get('dims',True) and not (major < 22 and position in design.get('open_path_sketches', [])) for position, op in enumerate(design['ops'])):
                self.assertTrue(any(n.startswith('DimensionConstraints.Add') for n in names))
            # Key physical parameters independently checked against the millimetre spec.
            calls = iter(app.calls)
            for op in design['ops']:
                kind = op['type']
                if kind == 'extrude' and op.get('extent','distance') == 'distance':
                    call = next(c for c in calls if c[0] == 'ExtrudeDefinition.SetDistanceExtent')
                    self.assertEqual(call[1], op.get('distance_expression',op['distance']/10))
                    expected_direction = {'+':20993,'-':20994,'sym':20995,'two_sides':20993}[op.get('direction','+')]
                    if design['id'] == 'D04a':
                        expected_direction = 20994  # world +Y is opposite the XZ plane normal
                    self.assertEqual(call[2], expected_direction)
                elif kind == 'hole':
                    call = next(c for c in calls if c[0] == feature_method(op))
                    self.assertAlmostEqual(call[2], op['dia']/10)
                    self.assertEqual(call[3] if op.get('through_all') else call[4], {'+':20993,'-':20994}[op.get('direction','+')])
                    start = 4 if op.get('through_all') else 5
                    if op['hole_type'] == 'counterbore':
                        self.assertEqual(call[start:start+2], (op['cb_dia']/10,op['cb_depth']/10))
                    if op['hole_type'] == 'countersink':
                        self.assertEqual(call[start:start+2], (op['cs_dia']/10,str(op['cs_angle'])+' deg'))
                    if not op.get('through_all'):
                        self.assertEqual(call[-2:], (op.get('tip','angle')=='flat',str(op.get('tip_angle',118))+' deg'))
                elif kind == 'fillet':
                    call = next(c for c in calls if c[0] == 'FilletFeatures.AddSimple')
                    self.assertEqual(call[2], op['r']/10)
            self.assertEqual([c for c in app.calls if c[0]=='NameValueMap.Add'][-1][1:], ('ApplicationProtocolType',3))
            return app, row

    def test_three_sample_recipes(self):
        self.assertEqual(len(SAMPLE['recipes']), 3)
        module = generated(SAMPLE)
        for design in module.DESIGNS:
            with self.subTest(design=design['id']):
                app, row = self.execute(module, design)
                self.assertEqual(row['status'], 'not_scripted' if design['id'] in ('P92a','P92b','P92c') else 'ok')

    @unittest.skipUnless(REAL.exists(), 'SPEC lane has not emitted inventor.json yet; sample recipes used')
    def test_p20_affected_bodies(self):
        module = generated(json.loads(REAL.read_text()))
        # 2016 (major 20) has no SetAffectedBodies and failed P20a/b with DISP_E_UNKNOWNNAME: it takes the property.
        for major, call in [(22, 'ExtrudeDefinition.SetAffectedBodies'), (20, 'ExtrudeDefinition.AffectedBodies')]:
            for twin, count in [('a', 2), ('b', 1)]:
                with self.subTest(major=major, twin=twin):
                    design = next(d for d in module.DESIGNS if d['id'] == 'P20'+twin)
                    app, row = self.execute(module, design, major=major)
                    self.assertEqual(row['status'], 'ok')
                    scopes = [c for c in app.calls if c[0] in ('ExtrudeDefinition.SetAffectedBodies', 'ExtrudeDefinition.AffectedBodies')]
                    self.assertEqual(scopes, [(call, count)])

    def test_suppressed_fillets_remain_in_tree_and_restore_block(self):
        module = generated(json.loads(REAL.read_text()))
        vb = next(text for path, text in emitter.emit(json.loads(REAL.read_text())).items() if path.endswith('.vb'))
        self.assertIn('result.Suppressed = True', vb)
        self.assertIn('Feature suppression read-back failed', vb)
        for major in (20, 22):
            for suffix in 'fgh':
                design = next(d for d in module.DESIGNS if d['id'] == 'P04' + suffix)
                with self.subTest(major=major, recipe=design['id']):
                    app, row = self.execute(module, design, major=major)
                    self.assertEqual(row['status'], 'ok')
                    self.assertEqual(len(app.fillet_features), 1)
                    feature = app.fillet_features[0]
                    self.assertTrue(feature.Suppressed)
                    self.assertEqual(feature.args[0].Count, 2 if suffix == 'h' else 1)
                    self.assertAlmostEqual(app.solid_volume(), 6)
                    faces = app.current_document.ComponentDefinition.SurfaceBodies.Item(1).Faces
                    suppressed_faces = faces.Count
                    feature.Suppressed = False
                    self.assertLess(app.solid_volume(), 6)
                    self.assertGreater(faces.Count, suppressed_faces)
                    feature.Suppressed = True
                    self.assertAlmostEqual(app.solid_volume(), 6)

    def test_every_real_recipe_and_twin(self):
        spec = json.loads(REAL.read_text())
        module = generated(spec)
        wanted = [r['id']+v for r in spec['recipes'] for v in r['variants']]
        # A27b supplies the Pin file consumed by A27a, so it builds first.
        wanted.remove('A27b')
        wanted.insert(wanted.index('A27a'), 'A27b')
        self.assertEqual([d['id'] for d in module.DESIGNS], wanted)
        statuses = {}
        for major in (20, 22):
            for design in module.DESIGNS:
                if is_asm2(design['id']):
                    continue  # A11 to A26 need the assembly mock: InventorAssemblyV2Tests
                if any(op['type'] == 'drawing' for op in design['ops']):
                    statuses[design['id']] = 'ok'   # drawings make no part and STEP file: InventorDrawingTests
                    continue
                with self.subTest(major=major, design=design['id']):
                    app, row = self.execute(module, design, major=major)
                    statuses[design['id']] = row['status']
        self.assertTrue(statuses)
        print('Inventor real spec:',len(statuses),'designs;',sum(v=='ok' for v in statuses.values()),'scripted;',sum(v=='not_scripted' for v in statuses.values()),'not_scripted')

    def test_unsupported_is_explicit_and_preflighted(self):
        module = generated(SAMPLE)
        for kind in ('unrecognized_operation','sheetmetal','drawing','assembly','app_specific'):
            design = {'id':'UNSUPPORTED','scripted':True,'ops':[{'type':kind}]}
            app,row = self.execute(module,design)
            self.assertEqual(row['status'],'not_scripted')
            self.assertFalse(any(c[0]=='Document.SaveAs' for c in app.calls))

    def test_exact_application_error_and_continue(self):
        module = generated(SAMPLE)
        design = {'id':'FAIL','ops':copy.deepcopy(module.DESIGNS[0]['ops'][:2])}
        app = mock.Application(design)
        app.fail_method = 'ExtrudeFeatures.Add'
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            rows = module.run(app,directory,[design,{'id':'NEXT','scripted':False,'why_not':'fixture unsupported','ops':[]}])
        self.assertEqual(rows[0]['status'],'failed')
        self.assertIn('fixture application error', rows[0]['error'])
        self.assertIn('(at ', rows[0]['error'])
        self.assertEqual(rows[1]['status'],'not_scripted')
        self.assertIn(('Document.Close',True),app.calls)

    def test_selector_uniqueness_direction_and_tolerance(self):
        module = generated(SAMPLE)
        selector = {'edge':{'through':[1,2,3],'dir':'X'}}
        app = mock.Application({'ops':[{'type':'fillet','edges':[selector]}]})
        builder = module.Builder(app, module.typed_document(app.add_document(12290,'fixture-template',True), False))
        self.assertIs(builder.select(selector),app.edges[0])
        app.edges[0].point.X += 0.000009
        self.assertIs(builder.select(selector),app.edges[0])
        app.edges[0].point.X += 0.000002
        with self.assertRaisesRegex(ValueError,'matched 0'):
            builder.select(selector)
        app.edges[0].point.X -= 0.000011
        builder.cd.SurfaceBodies.Item(1).Edges.Add(app.edges[0])
        with self.assertRaisesRegex(ValueError,'matched 2'):
            builder.select(selector)

    def test_each_run_gets_a_new_folder_and_never_touches_old_ones(self):
        module = generated(SAMPLE)
        design = module.DESIGNS[0]
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            base = 'build_inventor-Inventor-' + module.BUILDER_VERSION
            folders = []
            for number in (1, 2, 3):
                app = mock.Application(design, major=22)
                rows = module.run(app, directory, [design])
                folder = Path(directory)/(base if number == 1 else '%s-%d' % (base, number))
                self.assertTrue(folder.is_dir(), folder)
                self.assertEqual((folder/'run.log').read_text().splitlines()[0], str(folder))
                self.assertEqual(rows[0]['output_folder'], folder.name)
                self.assertNotIn(str(directory), (folder/'results.json').read_text())
                self.assertNotIn('\\', rows[0]['output_folder'])
                (folder/'keep.txt').write_text('mine %d' % number)
                folders.append(folder)
            for number, folder in enumerate(folders, 1):
                self.assertEqual((folder/'keep.txt').read_text(), 'mine %d' % number)
            self.assertEqual(sorted(p.name for p in Path(directory).iterdir()), [base, base + '-2', base + '-3'])

    def test_recipe_subset_and_shared_folder_batches(self):
        module = generated(SAMPLE)
        by_id = {d['id']: d for d in module.DESIGNS}
        ok_ids = [i for i in by_id if i not in ('P92a', 'P92b', 'P92c')][:2]
        self.assertEqual(len(ok_ids), 2)
        self.assertEqual(module.recipe_ids('A, B  # c\nC\n\nA'), ['A', 'B', 'C'])
        self.assertIsNone(module.recipe_filter_from_env({}))
        self.assertEqual(module.recipe_filter_from_env({'FIXTURE_RECIPES': 'P90 P91'}), ['P90', 'P91'])
        self.assertTrue(module.shared_folder_from_env({'FIXTURE_SHARED_FOLDER': '1'}))
        self.assertFalse(module.shared_folder_from_env({}))
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            listing = Path(directory)/'recipes.txt'
            listing.write_text('# batch 1\n' + ok_ids[0] + '\n')
            self.assertEqual(module.recipe_filter_from_env({'FIXTURE_RECIPES': str(listing)}), [ok_ids[0]])
            with self.assertRaisesRegex(ValueError, 'Unknown recipe identifier.*NOPE'):
                module.run_recipes(mock.Application(by_id[ok_ids[0]], major=22), directory, None, ['NOPE'], True)
            self.assertEqual(list(Path(directory).iterdir()), [listing])  # refused before building or creating anything
            shared = Path(directory)/'out'
            def batch(ids):
                app = mock.Application(by_id[ids[0]], major=22)
                return module.run_recipes(app, str(shared), None, ids, True)
            first = batch([ok_ids[0]])
            self.assertEqual([r['status'] for r in first], ['ok'])
            self.assertEqual(sorted(p.name for p in Path(directory).iterdir() if p.is_dir()), ['out'])  # no nested run folder
            second = batch(ok_ids)  # the first recipe is already built here: skipped, the second is built
            self.assertEqual([(r['id'], r['status']) for r in second], [(ok_ids[0], 'skipped_built'), (ok_ids[1], 'ok')])
            self.assertEqual(second[0]['built_in'], 'out')
            self.assertEqual(second[0]['files'], [])
            merged = json.loads((shared/'results.json').read_text())
            self.assertEqual([(r['id'], r['status']) for r in merged], [(i, 'ok') for i in ok_ids])
            for name in merged[0]['files'] + merged[1]['files']:
                self.assertTrue((shared/name).is_file())
            log = (shared/'run.log').read_text().splitlines()
            self.assertEqual(log[0], str(shared))
            self.assertEqual(sum(1 for line in log if line == str(shared)), 1)
            self.assertTrue(any('skipped_built: built in out' in line for line in log))
            with zipfile.ZipFile(next(shared.glob('*.zip'))) as archive:
                names = {n.split('/', 1)[1] for n in archive.namelist()}
            self.assertEqual(names, {'results.json', 'run.log'} | {f for r in merged for f in r['files']})
            (shared/merged[0]['files'][0]).unlink()  # a recorded file that is gone is rebuilt
            third = batch([ok_ids[0]])
            self.assertEqual([r['status'] for r in third], ['ok'])
            # not_scripted rows survive across batches too, and a failed row is retried, not skipped
            fourth = batch(['P92a'])
            self.assertEqual([r['status'] for r in fourth], ['not_scripted'])
            self.assertEqual([r['id'] for r in json.loads((shared/'results.json').read_text())], ok_ids + ['P92a'])
        # without the shared option a subset still gets its own new folder
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            rows = module.run_recipes(mock.Application(by_id[ok_ids[0]], major=22), directory, None, [ok_ids[0]], False)
            self.assertEqual(rows[0]['output_folder'], 'build_inventor-Inventor-' + module.BUILDER_VERSION)

    def test_ilogic_rule_reads_the_same_subset_and_shared_folder_options(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        for text in ('"FIXTURE_RECIPES"', '"FIXTURE_SHARED_FOLDER"', 'Function RecipeFilter()', 'Function SelectDesigns(',
                     'Unknown recipe identifier(s): ', '"skipped_built"', '{"built_in", System.IO.Path.GetFileName(root)}',
                     'Function MergeResults(', 'Function IsBuilt(', 'FileMode.Create, FileMode.CreateNew'):
            self.assertIn(text, vb)
        self.assertOnlyPrivacyDeletes(vb)

    def assertOnlyPrivacyDeletes(self, vb):
        # the only file the rule ever deletes goes through RemoveFile (delete, then truncate): a row whose kept file carried the profile path or
        # user name, or a file the final sweep found it in
        body = vb.split('Function RemoveFile(', 1)[1].split('End Function', 1)[0]
        self.assertEqual(vb.count('File.Delete'), body.count('File.Delete'))
        self.assertEqual(body.count('File.Delete'), 1)
        self.assertNotIn('Directory.Delete', vb)

    def test_ilogic_rule_uses_new_folders_and_deletes_only_a_leaking_rows_files(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        self.assertIn('NewOutputFolder(output, ScriptName & "-Inventor-" & BuilderVersion & If(partK > 0, "-part-" & CStr(partK) & "-of-" & CStr(partN), ""))', vb)
        self.assertOnlyPrivacyDeletes(vb)
        self.assertIn('Const ScriptName As String = "build_inventor"', vb)
        self.assertIn('File.WriteAllText(logPath, root & vbCrLf', vb)

    def test_minimum_version_and_runtime_build(self):
        module = generated(SAMPLE)
        app = mock.Application(major=19)
        app.SoftwareVersion.BuildIdentifier = 'Build-42'
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            rows = module.run(app,directory,[module.DESIGNS[0]])
            self.assertTrue((Path(directory)/('build_inventor-Inventor-' + module.BUILDER_VERSION)/'Inventor-2015-Build-42.zip').exists())
        self.assertEqual(rows[0]['status'],'not_scripted')
        self.assertIn('2016+',rows[0]['error'])
        self.assertEqual(app.calls,[])

    def test_twin_edits_and_base_resolve(self):
        spec = copy.deepcopy(SAMPLE)
        spec['recipes'].append({'id':'P93','app':'inventor','base':'P90a','variants':{'a':{'edit':[{'index':2,'delete':True},{'index':0,'set':{'dims':False}},{'index':1,'replace':{'type':'extrude','distance':12}}],'ops':[{'type':'shell','thickness':2}]}}})
        design = generated(spec).DESIGNS[-1]
        self.assertFalse(design['ops'][0]['dims'])
        self.assertEqual(design['ops'][1],{'type':'extrude','distance':12})
        self.assertEqual(design['ops'][-1]['type'],'shell')
        self.assertEqual(len(design['ops']),len(generated(SAMPLE).DESIGNS[0]['ops']))

    def test_resolver_matches_shared_spec_core(self):
        if not REAL.exists():
            self.skipTest('SPEC lane output pending')
        core_path = ROOT/'builders/gen/core.py'
        if not core_path.exists():
            self.skipTest('SPEC lane core pending')
        core = module_at('inventor_shared_spec_core',core_path)
        spec = json.loads(REAL.read_text())
        # A27 changes dependency order, while each design's resolved operations remain identical.
        self.assertEqual({d['id']: d['ops'] for d in generated(spec).DESIGNS},
                         {d['id']: d['ops'] for d in core.iter_recipes(spec)})

    def test_physical_parameters_and_flip(self):
        module = generated(SAMPLE)
        app, row = self.execute(module,module.DESIGNS[0])
        calls = app.calls
        rect = next(c for c in calls if c[0]=='RectangularPatternFeatures.CreateDefinition')
        self.assertEqual(rect[2:],('X',True,2,1.0))
        self.assertIn(('Definition.NaturalYDirection',False),calls)
        self.assertIn(('Definition.YCount',2),calls)
        self.assertIn(('Definition.YSpacing',1.0),calls)
        chamfer = next(c for c in calls if c[0]=='ChamferFeatures.AddUsingDistanceAndAngle')
        self.assertEqual(chamfer[2].query['normal'],'+Y')
        self.assertEqual(chamfer[3:],(0.1,'30 deg'))
        shell = next(c for c in calls if c[0]=='ShellFeatures.CreateShellDefinition')
        self.assertEqual(shell[2:],(0.1,41217))
        design = next(d for d in module.DESIGNS if d['id']=='P91a')
        app, row = self.execute(module,design)
        variable = next(c for c in app.calls if c[0]=='FilletDefinition.AddVariableRadiusEdgeSet')
        self.assertEqual(variable[2:],(0.1,0.2))
        thread = next(c for c in app.calls if c[0]=='ThreadFeatures.CreateStandardThreadInfo')
        self.assertEqual(thread[1:],(False,True,'ISO Metric profile','M40x2','6g'))

    def test_selector_face_normal_and_vertex(self):
        module = generated(SAMPLE)
        face = {'face':{'contains':[10,20,30],'normal':'-Y'}}
        vertex = {'vertex':[10,20,30]}
        app = mock.Application({'ops':[{'type':'fixture','a':face,'b':vertex}]})
        builder = module.Builder(app,module.typed_document(app.add_document(12290,'fixture-template',True), False))
        self.assertIs(builder.select(face),app.faces[0])
        self.assertIs(builder.select(vertex),app.vertices[0])
        with self.assertRaisesRegex(ValueError,'matched 0'):
            builder.select({'face':{'contains':[10,20,30],'normal':'+Y'}})

    def real_design(self, did):
        module = generated(json.loads(REAL.read_text()))
        return module, next(d for d in module.DESIGNS if d['id'] == did)

    def test_generation_freezes_every_known_gap_with_a_reason(self):
        module = generated(json.loads(REAL.read_text()))
        self.assertEqual(len(module.DESIGNS), 276)  # A27a/b add nested placements and the Pin helper. Includes the feature isolation cases.
        # P17 r2 adds four Inventor thread scripts (a, c, e, f). P17b ("skip b there") and P17d (modeled thread,
        # which Inventor's cosmetic ThreadFeatures.Add cannot make) stay frozen gaps.
        self.assertEqual(sum(d['scripted'] for d in module.DESIGNS), 270)  # A27a/b are scripted. Unsupported property kinds retain explicit API gap reasons; P04f, P04g and P04h now retain suppressed fillets.
        for design in module.DESIGNS:
            if not design['scripted']:
                self.assertTrue(design['why_not'])
                self.assertNotEqual(design['why_not'], 'native adapter not implemented')
                with self.assertRaisesRegex(module.NotScripted, re.escape(design['why_not'])):
                    module.check(design)

    def test_region_paths_selection_holes_and_selection_order(self):
        cases = {'X01a':[True,True], 'X01b':[True,True], 'X01c':[True],
                 'X02a':[True,False], 'X02b':[True], 'X02c':[True,True],
                 'X03a':[True], 'X03b':[True,True], 'X03c':[True,True,True],
                 'X07b':[True,True]}
        for did, expected in cases.items():
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                profile = next(c[1] for c in app.calls if c[0]=='ExtrudeFeatures.CreateExtrudeDefinition')
                self.assertEqual([p.AddsMaterial for p in profile.values], expected)
                self.assertIn(('Profiles.AddForSolid',False), app.calls)
                if did == 'X03a':
                    # Intersection is the clipped 10 x 10 loop, not either
                    # complete rectangle from which its edges originated.
                    points = module.Builder.outline(profile.Item(1))
                    self.assertEqual(module.Builder.area(points), 100)
                if did == 'X01c':
                    self.assertEqual(profile.Item(1).Item(1).Curve.StartPoint.X, 3)
        module, design = self.real_design('X01c')
        design = copy.deepcopy(design)
        design['ops'][-1]['profile'] = {'pick':[1000,1000,0]}
        app = mock.Application(design)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            row = module.run(app, directory, [design])[0]
        self.assertEqual(row['status'], 'failed')
        self.assertIn('no closed region', row['error'])
        self.assertFalse(any(c[0]=='Document.SaveAs' for c in app.calls))

    def test_extrude_advanced_extent_sequences(self):
        for did, expected in {
            'E01c':[('ExtrudeDefinition.SetDistanceExtent',1.0,20993), ('ExtrudeDefinition.SetDistanceExtentTwo',0.4)],
            'E01d':[('ExtrudeDefinition.SetToExtent','XY',False)],
            'E01e':[('ExtrudeDefinition.SetFromToExtent','XY',False,'XY',False)],
            'E01f':[('ExtrudeDefinition.SetDistanceExtent',1.0,20993), ('Definition.TaperAngle','-5 deg')],
        }.items():
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                calls = [c for c in app.calls if c[0].startswith(('ExtrudeDefinition.', 'Definition.TaperAngle'))]
                self.assertEqual(calls, expected)
                names = [c[0] for c in app.calls]
                self.assertLess(names.index(expected[-1][0]), names.index('ExtrudeFeatures.Add'))

    def test_coil_sizing_reversal_rotation_and_drawn_axis(self):
        sizes = {'X10a':(0.5,4,False,False), 'X10b':(0.5,4,True,False),
                 'X10c':(0.5,4,False,True), 'X10d':(4,2.0,False,False),
                 'X10e':(0.5,2.0,False,False), 'X10f':(0.5,4,False,False),
                 'X10g':(0.5,4,False,False)}
        for did, (a,b,reversed_axis,clockwise) in sizes.items():
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                call = next(c for c in app.calls if c[0].startswith('CoilFeatures.Add'))
                self.assertEqual(call[3:], (a,b,20481,reversed_axis,clockwise))
                if did == 'X10g':
                    self.assertTrue(call[2].Construction)
                    self.assertEqual((call[2].EndSketchPoint.Geometry.X,call[2].EndSketchPoint.Geometry.Y), (3,4))

    def test_sheetmetal_native_definition_and_unfold_history(self):
        for did, sequence in {
            'S07a':['CornerRoundFeatures.CreateCornerRoundDefinition','CornerRoundFeatures.Add'],
            'S08a':['ContourFlangeFeatures.CreateContourFlangeDefinition','ContourFlangeDefinition.SetDistanceExtent','ContourFlangeFeatures.Add'],
            'S10a':['BendFeatures.CreateBendDefinition','BendFeatures.Add'],
            'S12a':['UnfoldFeatures.Add','CutFeatures.CreateCutDefinition','CutDefinition.SetThroughAllExtent','CutFeatures.Add','RefoldFeatures.Add'],
        }.items():
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                self.assertEqual([c[0] for c in app.calls if c[0] in sequence], sequence)
                if did == 'S07a':
                    call = next(c for c in app.calls if c[0]==sequence[0])
                    self.assertEqual((call[1].Count,call[2]), (1,0.3))
                if did == 'S08a':
                    self.assertIn(('ContourFlangeDefinition.SetDistanceExtent',4.0,20993),app.calls)
                if did == 'S12a':
                    unfold = next(c for c in app.calls if c[0]=='UnfoldFeatures.Add')
                    refold = next(c for c in app.calls if c[0]=='RefoldFeatures.Add')
                    self.assertIs(unfold[2].Item(1),refold[2].Item(1))
                    self.assertIn(('CutDefinition.SetThroughAllExtent',20994), app.calls)

    def test_flange_height_datum_bend_relief_and_transition(self):
        module, design = self.real_design('S02d')
        app, _ = self.execute(module, design)
        self.assertIn(('FlangeDefinition.SetDistanceHeightExtent', 2.0, 20993, 75522), app.calls)
        module, design = self.real_design('S02h')
        app, _ = self.execute(module, design)
        self.assertIn(('BendOptions.BendReliefDepth', 0.1), app.calls)
        self.assertNotIn('BendOptions.BendReliefShape', [c[0] for c in app.calls])
        for did, shape, width in (('S06a', 27906, 0.3), ('S06b', 27905, 0.3), ('S06c', 27907, 0.3), ('S06d', 27906, None), ('S03f', 27906, None)):
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                self.assertIn(('BendOptions.BendReliefShape', shape), app.calls)
                widths = [c[1] for c in app.calls if c[0] == 'BendOptions.BendReliefWidth']
                self.assertEqual(widths, [] if width is None else [width])
        module, design = self.real_design('S02i')
        app, _ = self.execute(module, design)
        self.assertIn(('BendOptions.BendTransition', 28164), app.calls)
        app, _ = self.execute(module, design, configure=lambda a: setattr(a, 'reject_arc_transition', True))
        self.assertEqual([c[1] for c in app.calls if c[0] == 'BendOptions.BendTransition'], [28164, 28163])

    def test_round_relief_width_deepens_the_relief_when_inventor_2016_refuses_it(self):
        module, design = self.real_design('S06a')
        app, _ = self.execute(module, design, configure=lambda a: setattr(a, 'narrow_relief', True))
        sets = [c for c in app.calls if c[0] in ('BendOptions.BendReliefWidth', 'BendOptions.BendReliefDepth')]
        self.assertEqual(sets, [('BendOptions.BendReliefWidth', 0.3), ('BendOptions.BendReliefDepth', 0.2), ('BendOptions.BendReliefWidth', 0.3)])
        # A depth the recipe names is never overridden: the refusal stands.
        design = copy.deepcopy(design)
        for op in design['ops']:
            if op.get('action') == 'flange':
                op['app']['bend_relief_depth'] = 1
        app, row = self.execute(module, design, configure=lambda a: setattr(a, 'narrow_relief', True), status='failed')
        self.assertIn('E_INVALIDARG', row['error'])

    def test_hem_takes_the_edge_at_the_exact_booklet_point(self):
        module, design = self.real_design('S04a')
        self.assertEqual(design['ops'][-1]['app']['edge']['edge']['through'], [50, 60, 20])
        app, _ = self.execute(module, design)
        self.assertEqual(len([c for c in app.calls if c[0] == 'HemFeatures.Add']), 1)

    def _offset_hem(self, extra_edges=()):
        module, design = self.real_design('S04a')
        design = copy.deepcopy(design)
        for op in design['ops']:
            if op['type'] == 'sheetmetal' and op['action'] == 'hem':
                op['app']['edge']['edge']['through'] = [50, 60, 22]
        def configure(app):
            app.edges = [e for e in app.edges if e.location != [50, 60, 22]]
            for through in [[50, 60, 20], *extra_edges]:
                edge = mock.Entity('edge', {'through': through, 'dir': 'X'})
                edge.component = None
                app.edges.append(edge)
        return module, design, configure

    def test_hem_falls_back_one_thickness_when_nothing_sits_on_the_point(self):
        module, design, configure = self._offset_hem()
        app, _ = self.execute(module, design, configure=configure)
        self.assertEqual(len([c for c in app.calls if c[0] == 'HemFeatures.Add']), 1)

    def test_hem_fallback_refuses_two_candidates(self):
        module, design, configure = self._offset_hem([[50, 60, 24]])
        app, row = self.execute(module, design, configure=configure, status='failed')
        self.assertIn('matched 0', row['error'])
        self.assertFalse(any(c[0] == 'HemFeatures.Add' for c in app.calls))

    def test_selection_survives_inventor_2016_update2_answering_false(self):
        module, design = self.real_design('S09a')
        design = copy.deepcopy(design)
        for op in design['ops']:
            if op['type'] == 'sheetmetal' and op['action'] == 'contour_flange':
                op['app']['edge']['edge']['ends'] = [[0, 0, 2], [100, 0, 2]]
        app, _ = self.execute(module, design, major=20, configure=lambda a: setattr(a, 'update2_false', 1))
        self.assertIn(('Document.Update',), app.calls)

    def test_flange_width_extents_need_2025_and_bend_position_stays_not_scripted(self):
        module, design = self.real_design('S02f')
        app, _ = self.execute(module, design, major=30)
        sets = [c for c in app.calls if c[0] == 'FlangeEdgeSet.SetWidthOffsetWidthExtent']
        self.assertEqual([c[1:3] + c[4:] for c in sets], [(5.0, 2.0, True)])
        self.assertEqual(sets[0][3].kind, 'vertex')
        module, design = self.real_design('S02g')
        app, _ = self.execute(module, design, major=30)
        call = next(c for c in app.calls if c[0] == 'FlangeEdgeSet.SetOffsetdWidthExtent')
        self.assertEqual((call[2], call[4]), (1.0, 3.0))
        for did in ('S02f', 'S02g'):
            module, design = self.real_design(did)
            app, row = self.execute(module, design, major=22)
            self.assertEqual(row['status'], 'not_scripted')
            self.assertIn('2025+', row['error'])
            self.assertFalse(any(c[0] == 'FlangeFeatures.Add' for c in app.calls))
        module, design = self.real_design('S02e')
        self.assertFalse(design['scripted'])
        self.assertIn('bend-position', design['why_not'])

    def test_hem_types_defaults_and_fold_side(self):
        for did, call in {'S04a': ('HemDefinition.SetSingleHemType', 0.1, 0.8), 'S04b': ('HemDefinition.SetSingleHemType', 0.15, 0.8),
                          'S04c': ('HemDefinition.SetDoubleHemType', 0.2, 0.8), 'S04g': ('HemDefinition.SetSingleHemType', 0.1, 1.2),
                          'S04d': ('HemDefinition.SetTeardropHemType', 0.2, math.radians(270)), 'S04e': ('HemDefinition.SetRolledHemType', 0.2, math.pi)}.items():
            with self.subTest(design=did):
                module, design = self.real_design(did)
                app, _ = self.execute(module, design)
                self.assertIn(call, app.calls)
                self.assertEqual(len([c for c in app.calls if c[0] == 'HemFeatures.Add']), 1)
        for did, side in (('S04a', False), ('S04f', True)):
            module, design = self.real_design(did)
            app, _ = self.execute(module, design)
            self.assertEqual(next(c for c in app.calls if c[0] == 'HemFeatures.Add')[1].IsOnEdgeSide, side)
        # An Inventor that folds the other way: the wrong side is detected on the body, deleted and retried flipped.
        module, design = self.real_design('S04a')
        app, _ = self.execute(module, design, configure=lambda a: setattr(a, 'hem_reversed', True))
        adds = [c for c in app.calls if c[0] == 'HemFeatures.Add']
        self.assertEqual([c[1].IsOnEdgeSide for c in adds], [False, True])
        self.assertEqual(len([c for c in app.calls if c[0] == 'HemFeature.Delete']), 1)
        # A material side the application rejects outright is retried once on the other side.
        app, _ = self.execute(module, design, configure=lambda a: setattr(a, 'hem_failures', 1))
        self.assertEqual(len([c for c in app.calls if c[0] == 'HemFeatures.Add']), 2)
        app, row = self.execute(module, design, configure=lambda a: setattr(a, 'hem_failures', 2), status='failed')
        self.assertIn('wrong material side', row['error'])

    def test_contour_flange_by_edge_extent(self):
        for did, length in (('S09a', 10.0), ('S09b', 10.0)):
            module, design = self.real_design(did)
            design = copy.deepcopy(design)
            for op in design['ops']:
                if op['type'] == 'sheetmetal' and op['action'] == 'contour_flange':
                    op['app']['edge']['edge']['ends'] = [[0, 0, 2], [100, 0, 2]]
            app, _ = self.execute(module, design)
            self.assertIn(('ContourFlangeDefinition.SetDistanceExtent', length, 20993), app.calls)
            # The edge's far end is on the negative side of the sketch plane: extend the other way.
            flipped = copy.deepcopy(design)
            for op in flipped['ops']:
                if op['type'] == 'sheetmetal' and op['action'] == 'contour_flange':
                    op['app']['edge']['edge']['ends'] = [[0, 0, 2], [-100, 0, 2]]
            app, _ = self.execute(module, flipped)
            self.assertIn(('ContourFlangeDefinition.SetDistanceExtent', length, 20994), app.calls)
            app, _ = self.execute(module, design, configure=lambda a: setattr(a, 'contour_failures', 1))
            self.assertEqual(len([c for c in app.calls if c[0] == 'ContourFlangeFeatures.Add']), 2)
            detached = copy.deepcopy(design)
            for op in detached['ops']:
                if op['type'] == 'sheetmetal' and op['action'] == 'contour_flange':
                    op['app']['edge']['edge']['ends'] = [[20, 0, 2], [100, 0, 2]]
            app, row = self.execute(module, detached)
            self.assertEqual(row['status'], 'not_scripted')

    def test_plain_colour_appearance_and_model_states(self):
        module, design = self.real_design('P15b')
        app, _ = self.execute(module, design)
        document = app.last_document
        self.assertEqual(document.ActiveAppearance.diffuse.Value.Red, 255)
        self.assertEqual(sorted(a.DisplayName for a in document.AppearanceAssets.values), ['Fixture blue', 'Fixture red'])
        self.assertEqual(next(f for f in app.faces).Appearance.DisplayName, 'Fixture blue')
        module, design = self.real_design('A10b')
        app, _ = self.execute(module, design)
        self.assertEqual(len(app.last_document.AppearanceAssets.values), 1)
        for did, active in (('A08a', ['[Primary]']), ('A08b', [])):
            module, design = self.real_design(did)
            app, row = self.execute(module, design, major=30)
            self.assertIn(('ModelStates.Add', 'second'), app.calls)
            self.assertIn(('Occurrence.Suppress', 'ring'), app.calls)
            self.assertEqual([c[1] for c in app.calls if c[0] == 'ModelState.Activate'], ['second'] + active)
            for older in (22, 20):
                app, row = self.execute(module, design, major=older)
                self.assertEqual(row['status'], 'not_scripted')
                self.assertIn('2022+', row['error'])

    def test_inventor_2016_isolation_members(self):
        for did in ('P25c', 'P26c', 'P29b', 'P31c', 'P32c', 'S17a', 'S17b'):
            with self.subTest(recipe=did):
                module, design = self.real_design(did)
                self.assertTrue(design['scripted'])
                app, row = self.execute(module, design, major=20)
                self.assertEqual(row['status'], 'ok', row)
                if did == 'P25c':
                    self.assertIn(('PartFeature.Suppressed', True), app.calls)
                if did == 'P26c':
                    call = next(c for c in app.calls if c[0] == 'RevolveFeatures.AddByAngle')
                    self.assertEqual(call[3:5], ('180 deg', 20995))
                if did in ('S17a', 'S17b'):
                    self.assertIn(('Definition.ExtentDirection', 20993), app.calls)
                if did == 'P31c':
                    definition = next(c[1] for c in app.calls if c[0] == 'SweepFeatures.Add')
                    self.assertEqual(definition.TwistAngle, '90 deg')
                if did == 'P32c':
                    definition = next(c[1] for c in app.calls if c[0] == 'LoftFeatures.Add')
                    self.assertEqual(definition.LoftRails.Count, 1)

    def test_p33_two_face_splits(self):
        module, design = self.real_design("P33a")
        app, row = self.execute(module, design)
        self.assertEqual(row["status"], "ok", row)
        calls = [c for c in app.calls if c[0] == "SplitFeatures.SplitFaces"]
        self.assertEqual(len(calls), 2)
        self.assertTrue(all(c[2] is False and c[3].Count == 1 for c in calls))

    def test_split_modes_and_restored_view_representation(self):
        for did, method, flag in [('E03a','SplitBody',None), ('E03b','TrimSolid',True),
                                  ('E03c','TrimSolid',False), ('E03d','SplitFaces',False)]:
            module, design = self.real_design(did)
            app, _ = self.execute(module, design)
            call = next(c for c in app.calls if c[0]=='SplitFeatures.'+method)
            self.assertEqual(call[1], 'YZ')
            if method == 'TrimSolid':
                self.assertIs(call[3],flag)
            if method == 'SplitFaces':
                self.assertIs(call[2],False)
                self.assertEqual(call[3].Count,1)
        for did, expected in [('A09a',['View1','Default']), ('A09b',['View1'])]:
            module, design = self.real_design(did)
            app, _ = self.execute(module, design)
            self.assertEqual([c[1] for c in app.calls if c[0]=='DesignViewRepresentation.Activate'],expected)
            self.assertIn(('Occurrence.Visible','ring',False), app.calls)

    def test_3d_path_closed_spline_and_sketch_fillet(self):
        module, design = self.real_design('P14a')
        app, _ = self.execute(module, design)
        lines = [c for c in app.calls if c[0]=='SketchLines3D.AddByTwoPoints']
        self.assertEqual(len(lines),2)
        self.assertEqual((lines[1][2].X,lines[1][2].Y,lines[1][2].Z),(2,2,1))
        path = next(c for c in app.calls if c[0]=='Features.CreateSpecifiedPath')
        self.assertEqual(path[1].Count, 2)
        self.assertEqual((path[1].Item(1).StartPoint.X,path[1].Item(1).EndPoint.X),(0,2))
        self.assertEqual(len([c for c in app.calls if c[0]=='GeometricConstraints3D.AddGround']),2)
        module, design = self.real_design('X09a')
        app, _ = self.execute(module, design)
        self.assertIn(('SketchSpline.Closed',True),app.calls)
        module, design = self.real_design('X08a')
        app, _ = self.execute(module, design)
        fillet = next(c for c in app.calls if c[0]=='SketchArcs.AddByFillet')
        self.assertEqual(fillet[3],0.3)

    def test_multi_point_holes_are_one_native_feature(self):
        module, design = self.real_design('P03a')
        design = copy.deepcopy(design)
        hole = next(o for o in design['ops'] if o['type']=='hole')
        hole['at'] = [[-5,0,10],[5,0,10]]
        app, _ = self.execute(module, design)
        placement = next(c for c in app.calls if c[0]=='HoleFeatures.CreateSketchPlacementDefinition')
        self.assertEqual(placement[1].Count,2)
        self.assertEqual(len([c for c in app.calls if c[0].startswith('HoleFeatures.Add')]),1)

    def test_boundary_picks_and_ambiguous_bends_fail_before_save(self):
        module, design = self.real_design('X02a')
        for point in ([5,0,0], [5.00001,0,0], [20,0,0]):
            case = copy.deepcopy(design)
            case['ops'][-1]['profile'] = {'pick':point}
            app = mock.Application(case)
            with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                row = module.run(app, directory, [case])[0]
            self.assertEqual(row['status'],'failed')
            self.assertIn('profile boundary',row['error'])
            self.assertFalse(any(c[0]=='Document.SaveAs' for c in app.calls))
        module, design = self.real_design('S11a')
        app = mock.Application(design)
        doc = module.typed_document(app.add_document(12290,'fixture-template',True), False)
        builder = module.Builder(app,doc)
        for op in design['ops'][:-1]:
            builder.run(op)
        builder.cd.Bends.Add(types.SimpleNamespace(IsFlat=False))
        with self.assertRaisesRegex(module.NotScripted,'exactly one bend'):
            builder.run(design['ops'][-1])
        self.assertFalse(any(c[0]=='UnfoldFeatures.Add' for c in app.calls))

    def test_new_api_calls_are_present_in_both_front_ends(self):
        outputs = emitter.emit(json.loads(REAL.read_text()))
        py = next(t for p,t in outputs.items() if p.endswith('.py'))
        vb = next(t for p,t in outputs.items() if p.endswith('.vb'))
        calls = ('SetDistanceExtentTwo','SetToExtent','SetFromToExtent','TaperAngle',
                 'CreateCornerRoundDefinition','CornerRoundFeatures.Add','CreateContourFlangeDefinition',
                 'ContourFlangeFeatures.Add','CreateBendDefinition','BendFeatures.Add','UnfoldFeatures',
                 'RefoldFeatures','CreateCutDefinition','CutFeatures.Add','SplitBody','TrimSolid','SplitFaces',
                 'Sketches3D.Add','SketchLines3D.AddByTwoPoints','GeometricConstraints3D.AddGround',
                 'SketchSplines.Add','spline.Closed','DesignViewRepresentations.Add','AddByFillet',
                 'AddByPitchAndRevolution','AddByRevolutionAndHeight','AddByPitchAndHeight','AddSpiral')
        for call in calls:
            with self.subTest(call=call):
                self.assertIn(call,py)
                self.assertIn(call,vb)
        self.assertIn('Dim direction As Integer',vb)
        self.assertNotIn('intersect_direction',vb)
        self.assertIn('curveType = 5253',vb)
        self.assertIn('Dim geometry As Object = entry.Curve',vb)

    def test_vb_structural_lint_and_payload_parity(self):
        spec = json.loads(REAL.read_text()) if REAL.exists() else SAMPLE
        outputs = emitter.emit(spec)
        vb = next(t for p,t in outputs.items() if p.endswith('.vb'))
        self.assertEqual(lint_vb(vb),[])
        payload_expression = re.search(r'DeserializeObject\((String.Concat\(New String\(\) \{.*?\}\))\)',vb,re.S)[1]
        chunks = re.findall(r'"((?:[^"]|"")*)"',payload_expression)
        payload = ''.join(c.replace('""','"') for c in chunks)
        self.assertEqual(json.loads(payload), generated(spec).DESIGNS)
        for kind in emitter.SUPPORTED_OPS:
            self.assertIn('Case "'+kind+'"',vb)
        for bad in (vb.replace('End Sub','End If',1), vb+'\nDim unused As Integer\n'):
            self.assertTrue(lint_vb(bad))

    def test_rule_needs_only_assemblies_inventor_2025_ships(self):
        # Inventor 2025 and later compile iLogic on .NET 8: System.Web.Extensions (JavaScriptSerializer) and
        # System.IO.Compression.FileSystem (ZipFile) are not there, and the rule failed to compile on a volunteer's 2025.
        vb = next(t for p,t in emitter.emit(SAMPLE).items() if p.endswith('.vb'))
        refs = [line for line in vb.splitlines() if line.startswith('AddReference ')]
        self.assertEqual(refs, ['AddReference "System.IO.Compression.dll"'])
        for gone in ('System.Web', 'JavaScriptSerializer', 'ZipFile.', 'ZipFileExtensions'):
            self.assertNotIn(gone, vb)
        self.assertIn('Dim serializer As New FixtureJson()', vb)

    def test_rule_compiles_the_way_inventor_2025_wraps_it(self):
        # Inventor 2025's iLogic puts the rule's class around Sub Main and what follows, and imports the Inventor
        # namespace, whose Path, File, FileOptions and Environment clash with System's: a volunteer's 2025 log showed
        # 370 errors from members declared above Sub Main and from those bare names.
        vb = next(t for p,t in emitter.emit(SAMPLE).items() if p.endswith('.vb'))
        lines = vb.splitlines()
        main = next(i for i, line in enumerate(lines) if line.startswith('Sub Main('))
        before = [line for line in lines[:main] if line.strip() and not line.startswith(("'", 'Option ', 'Imports ', 'AddReference '))]
        self.assertEqual(before, [])
        for line in lines:
            code = line.split("'", 1)[0] if '"' not in line else line
            self.assertIsNone(re.search(r'(?<![\w.])(File|Path|FileOptions|Environment)\.(?=[A-Z])', code), line)

    @unittest.skipUnless(shutil.which('vbnc') and shutil.which('mono'), 'vbnc/mono unavailable; token-aware VB structural lint used')
    def test_vb_real_compiler_when_available(self):
        vb = next(t for p,t in emitter.emit(SAMPLE).items() if p.endswith('.vb'))
        lines = [line for line in vb.splitlines() if not line.startswith('AddReference ')]
        header = [line for line in lines if line.startswith(('Option ','Imports '))]
        body = [line for line in lines if not line.startswith(('Option ','Imports '))]
        wrapped = '\n'.join(header+['Public Class GeneratedRule','Public ThisApplication As Object']+body+['End Class'])
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            source = Path(directory)/'Rule.vb'
            source.write_text(wrapped)
            process = subprocess.run(['vbnc','-target:library','-r:System.IO.Compression.dll','-out:'+str(Path(directory)/'Rule.dll'),str(source)],capture_output=True,text=True)
            self.assertEqual(process.returncode,0,process.stdout+process.stderr)


PENDING_EXPECT = json.loads((ROOT/'expect.json').read_text())['assemblies']
ASM2_IDS = sorted(i for i in PENDING_EXPECT)


def mat_mul(a, b):
    return [[sum(a[i][k]*b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def mat_vec(a, v):
    return [sum(a[i][k]*v[k] for k in range(3)) for i in range(3)]


def flatten(app, doc):
    """[(path, R, t mm, grounded or None)] of every leaf part of the saved top document, patterns included."""
    found = []
    def walk(prefix, R, t, stem, grounded, overrides):
        children = app.asm_files.get(stem)
        if children is None:
            found.append((prefix, R, t, grounded))
            return
        for child in children:
            if child['name'] in overrides:
                cR, ct = overrides[child['name']]
            else:
                cR, ct = child['R'], child['t']
            walk(prefix + '/' + child['name'], mat_mul(R, cR), [a+b for a, b in zip(mat_vec(R, ct), t)], child['stem'], None, {})
    for occurrence in doc.occurrences:
        R, t = occurrence._pose
        walk(occurrence.component, R, t, occurrence.stem if occurrence.suffix == '.iam' else '', occurrence.Grounded, occurrence.overrides)
    patterned = []
    for occurrence in doc.patterned:
        R, t = occurrence._pose
        walk('pattern', R, t, occurrence.stem if occurrence.suffix == '.iam' else '', False, {})
    return found, patterned


def pattern_copy_found(actual, instance, scored_r):
    """Some (R, t) of the built copies sits at the instance's origin and, where its matrix is scored, has its rotation."""
    compare_r = scored_r and instance.get('R_scored', True)
    return any(all(abs(a-b) < 0.01 for a, b in zip(t, instance['t'])) and (not compare_r or all(abs(R[i][j]-instance['R'][i][j]) < 1e-4 for i in range(3) for j in range(3)))
               for R, t in actual)


class InventorAssemblyV2Tests(unittest.TestCase):
    """A11 to A26 against the assembly mock: calls in order, placements against the pending expectations, files."""
    @classmethod
    def setUpClass(cls):
        cls.module = generated(json.loads(REAL.read_text()))
        cls.designs = {d['id']: d for d in cls.module.DESIGNS}
        cls.module.Builder.HEALTH_UP_TO_DATE = mock.UP_TO_DATE_HEALTH

    def run_design(self, did, major=22, configure=None, design=None):
        design = design or self.designs[did]
        app = mock.Application(design, major=major)
        if configure:
            configure(app)
        directory = tempfile.mkdtemp(dir=LANE_TMP)
        self.addCleanup(shutil.rmtree, directory, True)
        mock.prepare_design(app, design, directory, self.module)
        rows = self.module.run(app, directory, [design])
        root = Path(directory)/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)
        return app, rows[0], root

    def top_document(self, app, did):
        return next(d for d in app.documents if getattr(d, 'saved_as', None) == did)

    def test_the_spec_has_every_design_and_the_expectations_match_it(self):
        self.assertEqual(sorted(d for d in self.designs if is_asm2(d)), ASM2_IDS)
        self.assertEqual(len(ASM2_IDS), 45)  # A27a adds the nested Pair placements.

    def test_every_design_builds_at_the_expected_placements_on_2016_and_newer(self):
        for major in (20, 22):
            for did in ASM2_IDS:
                with self.subTest(major=major, design=did):
                    app, row, root = self.run_design(did, major)
                    if did == 'A23b':
                        self.assertEqual(row['status'], 'not_scripted')
                        self.assertIn('no embedded copy', row['error'])
                        continue
                    self.assertEqual(row['status'], 'ok', row['error'])
                    self.assertEqual(row['files'][:2], [did+'.iam', did+'.step'])
                    self.check_against_expectation(app, did, PENDING_EXPECT[did])

    def check_against_expectation(self, app, did, want):
        found, patterned = flatten(app, self.top_document(app, did))
        scored_r = want.get('score_R', True)
        if 'pattern' in want:
            actual = [(R, t) for _, R, t, _ in found] + [(R, t) for _, R, t, _ in patterned]
            self.assertEqual(len(actual), len(want['instances']), did)
            for instance in want['instances']:
                self.assertTrue(pattern_copy_found(actual, instance, scored_r), (did, instance['path'], instance['t']))
            return
        by_path = {path: (R, t, grounded) for path, R, t, grounded in found}
        self.assertEqual(sorted(by_path), sorted(i['path'] for i in want['instances']), did)
        for instance in want['instances']:
            R, t, grounded = by_path[instance['path']]
            for a, b in zip(t, instance['t']):
                self.assertAlmostEqual(a, b, delta=0.01, msg=(did, instance['path'], 't'))
            if scored_r and instance.get('R_scored', True):
                for i in range(3):
                    for j in range(3):
                        self.assertAlmostEqual(R[i][j], instance['R'][i][j], delta=1e-4, msg=(did, instance['path'], 'R'))
            if '/' not in instance['path'] and 'pair' not in did and grounded is not None:
                self.assertEqual(grounded, instance['grounded'], (did, instance['path']))

    def test_the_motion_recipes_set_limits_in_the_measured_order_and_read_every_value_back(self):
        def definition_sets(app):
            return [(c[0].split('.')[1], c[1]) for c in app.calls if c[0].startswith('AssemblyJointDefinition.') and not c[0].endswith(('Direction', 'Offset'))]
        app, row, _ = self.run_design('A15b')
        self.assertEqual(definition_sets(app), [('HasAngularPositionLimits', True), ('AngularPositionStartLimit', '-90 deg'),
                                                 ('AngularPositionEndLimit', '45 deg'), ('AngularPosition', '-30 deg')])   # the ring's bottom face looks down: Z of the joint is -Z
        add = next(c for c in app.calls if c[0] == 'Joints.Add')
        self.assertEqual(add[1], 102402)
        # the moving part is the FIRST origin, the grounded one the second
        self.assertEqual((add[2], add[3]), ('block', 'ring'))
        app, row, _ = self.run_design('A17b')
        self.assertEqual(definition_sets(app), [('AngularPosition', '-45 deg'), ('HasLinearPositionStartLimit', True), ('HasLinearPositionEndLimit', True),
                                                 ('LinearPositionStartLimit', '-40 mm'), ('LinearPositionEndLimit', '0 mm'), ('LinearPosition', '-35 mm')])
        app, row, _ = self.run_design('A16c')
        self.assertEqual(definition_sets(app)[2:4], [('LinearPositionStartLimit', '0 mm'), ('LinearPositionEndLimit', '40 mm')])
        for did, kind in (('A14a', 102401), ('A16c', 102403), ('A17a', 102404), ('A18a', 102405), ('A19a', 102406)):
            app, row, _ = self.run_design(did)
            self.assertEqual(next(c for c in app.calls if c[0] == 'Joints.Add')[1], kind, did)
        # the mock refuses what Inventor 2016 refused: a limit before its flag, a position on a planar joint
        app = mock.Application(asm=True)
        definition = mock.JointDefinition(app, 102402, mock.NS(face=None, point=1), mock.NS(face=None, point=1))
        with self.assertRaisesRegex(RuntimeError, 'before its Has'):
            definition.AngularPositionStartLimit = '-45 deg'
        planar = mock.JointDefinition(app, 102405, mock.NS(face=None, point=1), mock.NS(face=None, point=1))
        with self.assertRaisesRegex(RuntimeError, 'not available'):
            planar.LinearPosition = '5 mm'

    def test_the_joint_recipes_try_the_flips_in_the_predicted_order_and_set_the_origin_offset(self):
        def trail(app):
            """The flip and offset calls and the joint adds and deletes, in the order the emitter made them."""
            return [c for c in app.calls
                    if c[0] in ('Joints.Add', 'AssemblyJoint.Delete') or (c[0].startswith('AssemblyJointDefinition.') and c[0].endswith(('Direction', 'Offset')))]
        flip_origin = ('AssemblyJointDefinition.FlipOriginDirection', True)
        flip_align = ('AssemblyJointDefinition.FlipAlignmentDirection', True)
        offset = 'AssemblyJointDefinition.SetOriginTwoAsOffset'
        # a rigid joint between opposed faces: the predicted flip (the origin) is tried first and, when its rotation is right, kept
        app, row, _ = self.run_design('A14b')
        calls = trail(app)
        self.assertEqual(calls[0], flip_origin)
        self.assertEqual([c for c in calls if c[0].endswith('FlipAlignmentDirection')], [])
        # the face centres differ: a probe offset of (1, 2) cm, discarded, then the measured offset on the kept joint
        offsets = [c for c in calls if c[0] == offset]
        self.assertEqual(offsets[0], (offset, 1.0, 2.0))
        self.assertEqual(offsets[1], (offset, 0.5, 0.0))
        # when the first setting leaves the wrong rotation the next is tried: the origin flip, then origin plus alignment
        app, row, _ = self.run_design('A14c')
        self.assertEqual([c for c in trail(app) if c[0].startswith('AssemblyJointDefinition.')], [flip_origin, flip_origin, flip_align])
        # a slider finds its travel axis with the same probe offset and then sets the measured one
        for did in ('A16a', 'A16b', 'A16c'):
            app, row, _ = self.run_design(did)
            self.assertEqual([c for c in app.calls if c[0] == offset], [(offset, 1.0, 2.0)], did)

    def test_planar_and_ball_store_no_limits_and_say_so(self):
        for did in ('A18a', 'A18b', 'A18c', 'A19c'):
            app, row, _ = self.run_design(did)
            self.assertEqual(row['status'], 'ok')
            self.assertTrue(any('limits not stored' in note for note in row['notes']), did)
            self.assertFalse([c for c in app.calls if c[0].startswith('AssemblyJointDefinition.')], did)
        app, row, _ = self.run_design('A19b')
        self.assertTrue(all('limits not stored' not in n for n in row.get('notes', [])))
        self.assertIn(('Occurrence.SetTransformWithoutConstraints', 'pin'), app.calls)
        app, row, _ = self.run_design('A15a')
        self.assertNotIn('notes', row)

    def test_a_value_that_did_not_hold_fails_loudly(self):
        design = copy.deepcopy(self.designs['A15b'])
        next(o for o in design['ops'] if 'motion' in o)['motion']['pose']['angle_deg'] = 120  # outside -45 .. 90
        app, row, _ = self.run_design('A15b', design=design)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('outside its limits', row['error'])
        from unittest import mock as umock
        with umock.patch.object(mock.AsmJoint, 'solve', lambda self: None):  # a solver that never moves the part
            app, row, _ = self.run_design('A16b')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('slider joint solved block2', row['error'])
        real_add = mock.AsmOccurrences.Add
        def shifted(self, path, matrix):
            occurrence = real_add(self, path, matrix)
            object.__setattr__(occurrence, '_pose', (occurrence._pose[0], [occurrence._pose[1][0]+1, 0, 0]))
            return occurrence
        with umock.patch.object(mock.AsmOccurrences, 'Add', shifted):
            app, row, _ = self.run_design('A11a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('placement of block read back', row['error'])
        # a pattern that made too few copies
        lonely = lambda self, parent, poses, call, extra: mock.NS(OccurrencePatternElements=mock.Collection(), ElementCount=mock.Param(1), AngleOffset=mock.Param(0))
        with umock.patch.object(mock.AsmPatterns, '_result', lonely):
            app, row, _ = self.run_design('A22a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the pattern placed 1 copies', row['error'])

    def test_a_rigid_joint_that_un_turns_the_part_falls_back_to_one_mate_and_two_flush_constraints(self):
        app, row, _ = self.run_design('A14c', configure=lambda a: setattr(a, 'rigid_unturns', True))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertTrue(any('un-turned' in n for n in row['notes']))
        kinds = [c[0] for c in app.calls if c[0].startswith('AssemblyConstraints.Add') or c[0] == 'AssemblyJoint.Delete']
        # three flip settings tried and discarded, then the last one deleted for the constraints
        self.assertEqual(kinds, ['AssemblyJoint.Delete']*4 + ['AssemblyConstraints.AddMateConstraint', 'AssemblyConstraints.AddFlushConstraint', 'AssemblyConstraints.AddFlushConstraint'])
        app, row, _ = self.run_design('A14c')
        self.assertNotIn('notes', row)
        app, row, _ = self.run_design('A14b', configure=lambda a: setattr(a, 'rigid_unturns', True))
        self.assertEqual(row['status'], 'ok')  # nothing to un-turn

    def test_a_pattern_copy_that_keeps_the_source_rotation_fails_the_compare(self):
        want = PENDING_EXPECT['A22a']
        app, row, _ = self.run_design('A22a')
        self.assertEqual(row['status'], 'ok', row['error'])
        found, patterned = flatten(app, self.top_document(app, 'A22a'))
        actual = [(R, t) for _, R, t, _ in found] + [(R, t) for _, R, t, _ in patterned]
        scored_r = want.get('score_R', True)
        turned = [i for i in want['instances'] if i.get('R_scored', True) and any(abs(i['R'][r][c] - (r == c)) > 1e-4 for r in range(3) for c in range(3))]
        self.assertTrue(turned)      # the pattern copies are turned (120 and 240 degrees)
        self.assertTrue(all(pattern_copy_found(actual, i, scored_r) for i in want['instances']))
        eye = [[1.0, 0, 0], [0, 1.0, 0], [0, 0, 1.0]]
        unturned = [(eye, t) for _, t in actual]          # every copy at its place but keeping the source rotation
        self.assertFalse(all(pattern_copy_found(unturned, i, scored_r) for i in want['instances']))
        for i in turned:
            self.assertFalse(pattern_copy_found(unturned, i, scored_r), i['path'])
        # R is not compared where the twin or the instance says so
        self.assertTrue(all(pattern_copy_found(unturned, i, False) for i in want['instances']))
        self.assertTrue(pattern_copy_found(unturned, dict(turned[0], R_scored=False), scored_r))

    def test_planar_and_ball_poses_are_only_accepted_while_the_joint_is_sound(self):
        from unittest import mock as umock
        for did in ('A18b', 'A19b'):
            app, row, _ = self.run_design(did)
            self.assertEqual(row['status'], 'ok', row['error'])
            note = next(n for n in row['notes'] if 'SetTransformWithoutConstraints' in n)
            self.assertIn('NOT proven', note)
            self.assertIn('still exists, is not suppressed and is up to date', note)
        for knob, value, text in (('joint_suppressed', True, 'is suppressed'), ('joint_health', mock.UP_TO_DATE_HEALTH + 1, 'not up to date'), ('joint_missing', True, 'is gone')):
            app, row, _ = self.run_design('A18b', configure=lambda a, k=knob, v=value: setattr(a, k, v))
            self.assertEqual(row['status'], 'failed', knob)
            self.assertIn('joint is not sound', row['error'])
            self.assertIn(text, row['error'])
        real = mock.AsmDocument.Update2
        def conflict(self, accept_errors):
            result = real(self, accept_errors)
            return False if self.app.calls and any(c[0] == 'Occurrence.SetTransformWithoutConstraints' for c in self.app.calls[-3:]) else result
        with umock.patch.object(mock.AsmDocument, 'Update2', conflict):
            app, row, _ = self.run_design('A19b')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the assembly update reported a conflict', row['error'])

    def test_circular_pattern_uses_the_spacing_not_the_whole_turn(self):
        for did, spacing, count in (('A22a', '120 deg', 3), ('A22b', '180 deg', 2)):
            app, row, _ = self.run_design(did)
            call = next(c for c in app.calls if c[0] == 'OccurrencePatterns.AddCircularPattern')
            self.assertEqual(call[1:], (spacing, count), did)

    def test_sub_files_and_ipart_members_ship_and_nothing_is_overwritten(self):
        app, row, root = self.run_design('A13b')
        self.assertEqual(row['files'], ['A13b.iam', 'A13b.step', 'A13-pair.iam', 'A13-mid.iam'])
        folder = 'Inventor-2018-Build-171'
        with zipfile.ZipFile(root/(folder+'.zip')) as archive:
            self.assertEqual(set(archive.namelist()), {folder+'/'+n for n in row['files']} | {folder+'/results.json', folder+'/run.log'})
        app, row, root = self.run_design('A26a')
        self.assertEqual(row['files'], ['A26a.iam', 'A26a.step', 'A26a-block.ipt', 'A26a-block/A26a-block-02.ipt'])
        self.assertTrue((root/'A26a-block'/'A26a-block-02.ipt').is_file())
        with zipfile.ZipFile(root/(folder+'.zip')) as archive:
            self.assertIn(folder+'/A26a-block/A26a-block-02.ipt', archive.namelist())
        self.assertIn(('Workbook.Close', True), app.calls)
        # the iPart table goes through the worksheet, the Height parameter is the extrusion's, and the member is placed by row
        self.assertTrue(any(c[0] == 'Occurrences.AddiPartMember' for c in app.calls))
        # a helper file left by an older builder version is written again, never linked
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        for part in ('P01a', 'P16a', 'P02a', 'P04a'):
            (directory/(part+'.ipt')).write_text('fixture dependency')
        (directory/'A12-sub.iam').write_text('made by an older builder')
        app = mock.Application(self.designs['A12a'])
        rows = self.module.run_recipes(app, str(directory), None, ['A12a'], True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        self.assertNotEqual((directory/'A12-sub.iam').read_text(), 'made by an older builder')
        self.assertIn('A12-sub.iam', rows[0]['files'])
        # a copy_as file from an older run is copied over from the base part
        (directory/'A23c-P01a.ipt').write_text('stale')
        app = mock.Application(self.designs['A23c'])
        rows = self.module.run_recipes(app, str(directory), None, ['A23c'], True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        self.assertNotEqual((directory/'A23c-P01a.ipt').read_text(), 'stale')
        # a mirrored part and an iPart (with its member folder) from an older run are rewritten too
        (directory/'P04a-mirrored.ipt').write_text('stale')
        app = mock.Application(self.designs['A20c'])
        rows = self.module.run_recipes(app, str(directory), None, ['A20c'], True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        self.assertNotEqual((directory/'P04a-mirrored.ipt').read_text(), 'stale')
        (directory/'A26a-block.ipt').write_text('stale')
        (directory/'A26a-block').mkdir()
        (directory/'A26a-block'/'old-member.ipt').write_text('stale')
        app = mock.Application(self.designs['A26a'])
        rows = self.module.run_recipes(app, str(directory), None, ['A26a'], True)
        self.assertEqual(rows[0]['status'], 'ok', rows[0]['error'])
        self.assertNotEqual((directory/'A26a-block.ipt').read_text(), 'stale')
        self.assertFalse((directory/'A26a-block'/'old-member.ipt').exists())
        # twins of ONE run still share the file the first of them wrote
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        for part in ('P01a', 'P16a', 'P02a'):
            (directory/(part+'.ipt')).write_text('fixture dependency')
        app = mock.Application(self.designs['A12a'])
        rows = self.module.run_recipes(app, str(directory), None, ['A12a', 'A12b'], True)
        self.assertEqual([r['status'] for r in rows], ['ok', 'ok'], [r.get('error') for r in rows])
        self.assertIn('A12-sub.iam', rows[1]['files'])
        self.assertEqual([c for c in app.calls if c[0] == 'Document.SaveAs' and c[1] == 'A12-sub.iam'].__len__(), 1)

    def test_mirror_is_a_new_part_with_one_coordinate_negated_and_a_source_edit_changes_the_private_copy_only(self):
        source = self.designs['P04a']['ops']
        mirrored = self.module.mirror_ops(source, 0)
        self.assertEqual(next(o for o in mirrored if o['type'] == 'fillet')['edges'][0]['edge']['through'], [-10, 15, 5])
        self.assertEqual(next(o for o in self.module.mirror_ops(source, 1) if o['type'] == 'fillet')['edges'][0]['edge']['through'], [10, -15, 5])
        self.assertEqual(source, self.designs['P04a']['ops'])
        self.assertEqual(self.module.mirror_ops({'face': {'normal': '+X', 'contains': [1, 2, 3]}}, 0), {'face': {'normal': '-X', 'contains': [-1, 2, 3]}})
        app, row, root = self.run_design('A20c')
        self.assertEqual(row['files'], ['A20c.iam', 'A20c.step', 'P04a-mirrored.ipt'])
        self.assertTrue((root/'P04a-mirrored.ipt').is_file())
        self.assertEqual([c[1:] for c in app.calls if c[0] == 'Documents.Add'][1][0], 12290)
        app, row, root = self.run_design('A23c')
        self.assertEqual(app.heights, {'A23c-P01a': 12.0})
        self.assertEqual((root/'P01a.ipt').read_text(), 'fixture dependency')
        self.assertIn('A23c-P01a.ipt', row['files'])

    def test_flexible_subassembly_moves_one_pin_and_suppression_is_a_property(self):
        app, row, _ = self.run_design('A24b')
        self.assertEqual([c[1:] for c in app.calls if c[0] == 'Occurrence.Flexible'], [('pair2', True), ('pair1', True)])
        self.assertIn(('Occurrence.SetTransformWithoutConstraints', 'pair1/pin:1'), app.calls)
        app, row, _ = self.run_design('A25d')
        self.assertEqual(row['status'], 'ok')
        self.assertFalse([c for c in app.calls if c[0] == 'Occurrence.Suppress'])
        app, row, _ = self.run_design('A25b')
        self.assertIn(('Occurrence.Suppress', 'pin'), app.calls)

    def test_preflight_refuses_malformed_assembly_ops_and_the_vb_leaves_them_to_python(self):
        base = self.designs['A11a']
        for broken in ({'place': {'part': 'P01a', 'name': 'x', 'at': [0, 0]}},
                       {'place': {'part': 'P01a', 'name': 'x', 'at': [0, 0, 0], 'turn': [['Z', 1], ['X', 2]]}},
                       {'motion': {'kind': 'hinge', 'moving': 'a', 'fixed': 'b', 'at': [0, 0, 0], 'axis': 'Z'}},
                       {'motion': {'kind': 'revolute', 'moving': 'a', 'fixed': 'b', 'at': [0, 0, 0], 'axis': 'Z', 'limits': {'travel_mm': [0, 1]}}},
                       {'pattern': {'component': 'a', 'circular': {'axis': 'Z', 'count': 3, 'total_deg': 180}}},
                       {'mirror': {'component': 'a', 'name': 'b', 'plane': {'base': 'ZZ', 'offset': 1}, 'part_name': 'c', 'at': [0, 0, 0]}},
                       {'ipart': {'name': 'x', 'from': 'P01a', 'parameter': 'Height', 'members': [{'name': 'one', 'value': 1}]}},
                       {'subassembly': {'name': 'bad/name', 'ops': [{'type': 'assembly', 'place': {}}]}}):
            design = dict(base, ops=[dict({'type': 'assembly'}, **broken)])
            with self.assertRaises(self.module.NotScripted, msg=str(broken)):
                self.module.check(design)
        vb = next(t for p, t in emitter.emit(json.loads(REAL.read_text())).items() if p.endswith('.vb'))
        for key in ('place', 'subassembly', 'motion', 'mirror', 'suppress_constraint', 'flexible', 'move_child', 'edit_source', 'ipart'):
            self.assertIn('"%s"' % key, vb)
        self.assertNotIn('run from the Python builder (build_inventor.py)', vb)
        self.assertEqual(lint_vb(vb), [])

    def test_ilogic_assembly_files_and_nested_state_are_preserved(self):
        vb = next(t for p, t in emitter.emit(json.loads(REAL.read_text())).items() if p.endswith('.vb'))
        refusals = vb.split('Sub Preflight(o As Object)')[1].split('End Sub')[0]
        for key in ('place', 'subassembly', 'ipart'):
            self.assertNotIn('assembly ' + key + ': run from', refusals)
        for call in ('Occurrences.Add(target, matrix)', 'Occurrences.AddiPartMember(',
                     'cd.CreateFactory()', 'factory.ExcelWorkSheet', 'book.Close(True)',
                     'InteropCall("DistanceExtent", extent, "Distance", New Object() {}, True)',
                     'BuildNestedAssemblyFile(', 'cd = parentCd', 'refs = parentRefs',
                     'assemblyFiles.Add(', 'madeFiles.ToArray()',
                     'New List(Of String)() From {native, stepFile}', 'Function BuildMotion(',
                     'joint.Definition.AngularPosition', 'JointHealth(joint)',
                     'Function AssemblyMirror(', 'occurrence.Flexible=',
                     'child.SetTransformWithoutConstraints(', 'AddCircularPattern('):
            self.assertIn(call, vb)
        self.assertNotIn('Imports System.Linq', vb)
        self.assertEqual(lint_vb(vb), [])

    def test_ilogic_restores_all_43_eligible_assembly_recipes(self):
        vb = next(t for p, t in emitter.emit(json.loads(REAL.read_text())).items() if p.endswith('.vb'))
        assembly = [d for d in self.designs.values() if d['scripted'] and
                    any(o['type'] == 'assembly' for o in d['ops'])]
        restored = [d for d in assembly if any(
            any(k in o for k in ('place', 'subassembly', 'motion', 'mirror',
                                'suppress_constraint', 'flexible', 'move_child', 'edit_source', 'ipart'))
            or 'circular' in o.get('pattern', {}) for o in d['ops'] if o['type'] == 'assembly')]
        self.assertEqual(len(assembly), 67)  # A27a adds a native assembly.
        self.assertEqual(len(restored), 44)  # A27a uses the restored nested placement path.
        self.assertFalse(self.designs['A23b']['scripted'])
        self.assertNotIn('run from the Python builder', vb)
        for key in ('place', 'subassembly', 'motion', 'mirror', 'suppress_constraint',
                    'flexible', 'move_child', 'edit_source', 'ipart'):
            self.assertIn('o.ContainsKey("' + key + '")', vb.split('Function BuildAssembly')[1])
        for line in vb.splitlines():
            if 'Environment.GetEnvironmentVariable(' in line:
                self.assertEqual(line.count('Environment.GetEnvironmentVariable('),
                                 line.count('System.Environment.GetEnvironmentVariable('), line)
        self.assertIn('Array.IndexOf(kinds,kind)', vb)
        self.assertIn('OffsetAxes(base,PoseRead(moving.Transformation))', vb)
        self.assertIn('joint.Definition.LinearPositionEndLimit', vb)
        self.assertIn('kind="planar" OrElse kind="ball"', vb)
        self.assertIn('If Not PoseSame(PoseRead(moving.Transformation),want)', vb)
        self.assertEqual(lint_vb(vb), [])


class InventorDrawingTests(unittest.TestCase):
    """D05a, D07a and the companions D11a to D18a: a DrawingDocument of a model built earlier in the same folder."""
    @classmethod
    def setUpClass(cls):
        cls.module = generated(json.loads(REAL.read_text()))
        cls.designs = {d['id']: d for d in cls.module.DESIGNS}
        cls.drawing_ids = ['D05a', 'D07a'] + ['D%da' % n for n in range(11, 19)]

    def run_drawing(self, did, configure=None, design=None, prompted=True, model=None, major=20):
        design = design or self.designs[did]
        model_id = next(op['model'] for op in design['ops'] if op['type'] == 'drawing')
        app = mock.Application(design, major=major)
        app.drawing_shape = model or mock.DRAWING_SHAPES.get(model_id) or (lambda: mock.drawing_shape(next(o for o in design['ops'] if o['type'] == 'drawing')))
        app.drawing_prompted = prompted
        if configure:
            configure(app)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        # the run's own folder is new: the model file is seeded into it the way an earlier recipe of the run leaves it
        original = self.module.new_output_folder
        def seeding(parent, base):
            folder = Path(original(parent, base))
            (folder/(model_id+'.ipt')).write_text('the model built earlier in this run')
            return folder
        self.module.new_output_folder = seeding
        self.addCleanup(setattr, self.module, 'new_output_folder', original)
        rows = self.module.run(app, str(directory), [design])
        root = directory/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)
        return app, rows[0], root

    def test_every_drawing_recipe_is_scripted_and_only_the_python_route_builds_it(self):
        for did in self.drawing_ids:
            self.assertTrue(self.designs[did]['scripted'], did)
        vb = emitter.emit(json.loads(REAL.read_text()))['builders/dist/inventor/build_inventor.vb']
        self.assertIn('the iLogic rule does not script them', vb)

    def test_the_companion_of_a_plain_hole_builds_views_dimensions_title_block_and_three_files(self):
        app, row, root = self.run_drawing('D13a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(row['files'], ['D13a.idw', 'D13a.pdf', 'D13a.dwg'])
        self.assertNotIn('kind', row)
        for name in row['files']:
            self.assertTrue((root/name).is_file(), name)
        self.assertFalse(list(root.glob('*.dxf')))
        self.assertTrue(any('DXF not exported' in note and 'wizard' in note for note in row['notes']), row['notes'])
        calls = [c[0] for c in app.calls]
        self.assertEqual(calls.count('DrawingViews.base'), 2)       # the Front view and the isometric one
        self.assertEqual(calls.count('DrawingViews.projected'), 2)
        self.assertEqual(calls.count('DrawingViews.section'), 1)
        values = [round(c[1] * 10, 4) for c in app.calls if c[0] == 'GeneralDimensions.AddLinear']
        for want in (20, 30, 10, 10, 15):
            self.assertIn(float(want), values)
        self.assertIn('dimensions read back (mm): 20, 30, 10, 10, 15', row['notes'])
        self.assertIn(('Sheet.AddTitleBlock', ['P03a drawing', 'Fixture Builder', '']), app.calls)
        self.assertEqual(sum(1 for c in app.calls if c[0] == 'PDF.SaveCopyAs'), 1)
        self.assertEqual([c for c in app.calls if c[0] == 'DrawingDocument.SaveAsInventorDWG'], [('DrawingDocument.SaveAsInventorDWG', 'D13a.dwg', True)])
        section = [v for d in app.documents if hasattr(d, 'Sheets') for v in d.Sheets.Item(1).DrawingViews.views if v.kind == 'section'][0]
        self.assertAlmostEqual(section.cut_x, 0, places=6)
        self.assertEqual(app.opened_model.path.endswith('P03a.ipt'), True)
        added = [c for c in app.calls if c[0] == 'Documents.Add' and c[1] == mock.DRAWING_CONSTANTS['kDrawingDocumentObject']]
        self.assertEqual(len(added), 1)
        self.assertEqual((Path(added[0][2]).name, Path(added[0][2]).parent.name, added[0][3]), ('ISO.idw', 'Metric', False))   # the metric ISO template, not shown

    def test_a_drawing_names_its_files_by_recipe_id_and_its_model_by_its_own(self):
        for did, model in (('D11a', 'D04a'), ('D12a', 'D06a'), ('D14a', 'P03b'), ('D16a', 'P08a')):
            with self.subTest(did):
                app, row, root = self.run_drawing(did)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertEqual(row['files'], [did + '.idw', did + '.pdf', did + '.dwg'])
                self.assertTrue(app.opened_model.path.endswith(model + '.ipt'))

    def test_the_first_drawing_with_the_default_title_block_reads_its_four_dimensions(self):
        app, row, root = self.run_drawing('D05a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertIn('dimensions read back (mm): 40, 30, 5, 25', row['notes'])
        self.assertIn("title block: the template's own, unchanged", row['notes'])
        self.assertFalse(any(c[0] == 'Sheet.AddTitleBlock' for c in app.calls))

    def test_two_sheets_with_scales_labels_and_dimensions_picked_by_value(self):
        app, row, root = self.run_drawing('D07a')
        self.assertEqual(row['status'], 'ok', row['error'])
        document = next(d for d in app.documents if hasattr(d, 'Sheets'))
        sheets = document.Sheets.values
        self.assertEqual(len(sheets), 2)
        consts = mock.DRAWING_CONSTANTS
        self.assertEqual((sheets[0].Size, sheets[0].Orientation), (consts['kA4DrawingSheetSize'], consts['kPortraitPageOrientation']))
        self.assertEqual((sheets[1].Size, sheets[1].Orientation), (consts['kADrawingSheetSize'], consts['kLandscapePageOrientation']))
        for sheet in sheets:
            self.assertEqual([v.Scale for v in sheet.DrawingViews.views], [1.0, 0.5, 2.0])
            self.assertTrue(all(v.ShowLabel for v in sheet.DrawingViews.views))
        self.assertTrue(any(n.startswith("title block: the template's, added to sheet") for n in row['notes']), row['notes'])   # sheet 2 had none
        self.assertTrue(all(s.TitleBlock is not None for s in sheets))
        self.assertIn('dimensions read back (mm): 60, 28.2843, 5, 135 deg', row['notes'])   # the interior angle at the corner, not its supplement
        self.assertEqual(sum(1 for c in app.calls if c[0] == 'GeneralDimensions.AddAngular'), 2)   # the first reading was the supplement: asked again for the opposite angle

    def test_a_dimension_the_views_cannot_show_fails_with_its_points(self):
        broken = copy.deepcopy(self.designs['D13a'])
        broken['ops'][0]['dimensions'][0]['between'] = [[-10, -15, 10], [11, -15, 10]]
        app, row, root = self.run_drawing('D13a', design=broken)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('no view shows a linear dimension of 20.0 mm between', row['error'])
        wrong = copy.deepcopy(self.designs['D13a'])
        wrong['ops'][0]['dimensions'][0]['value'] = 21
        app, row, root = self.run_drawing('D13a', design=wrong)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('no view shows a linear dimension of 21.0 mm', row['error'])

    def test_every_section_view_holds_curves_and_its_cut_line_is_drawn_in_the_views_own_sketch_space(self):
        for did in self.drawing_ids:
            if not any(v.get('type') == 'section' for op in self.designs[did]['ops'] for v in op.get('views', [])):
                continue
            with self.subTest(did):
                app, row, root = self.run_drawing(did)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertTrue(any(re.fullmatch(r'section A-A has [1-9][0-9]* curves', n) for n in row['notes']), row['notes'])
                document = next(d for d in app.documents if hasattr(d, 'Sheets'))
                views = document.Sheets.Item(1).DrawingViews.views
                section = next(v for v in views if v.kind == 'section')
                base = views[0]
                self.assertGreater(section.DrawingCurves.Count, 0)
                line = base.sketches[0].lines[0]
                want_x = next(v for op in self.designs[did]['ops'] for v in op['views'] if v.get('type') == 'section')['line']['x']
                # sketch space: the cut line at model x is (sheet x - the view's centre), never the sheet x itself
                sheet_x = base.Center.X + (want_x - base.mid[0]) / 10 * base.Scale
                self.assertAlmostEqual(line[0].X, sheet_x - base.Center.X, places=6)
                self.assertNotAlmostEqual(line[0].X, sheet_x, places=3)

    def test_a_section_view_with_no_drawing_curves_fails_the_row(self):
        original = mock.MockDrawingViews.AddSectionView
        def empty(self, *args, **kwargs):
            view = original(self, *args, **kwargs)
            view.DrawingCurves = mock.Collection()
            return view
        mock.MockDrawingViews.AddSectionView = empty
        self.addCleanup(setattr, mock.MockDrawingViews, 'AddSectionView', original)
        app, row, root = self.run_drawing('D13a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('section view A-A has no drawing curves', row['error'])

    def test_dimension_texts_are_apart_inside_the_frame_and_out_of_the_title_block(self):
        for did, major in [(d, 20) for d in self.drawing_ids] + [('D16a', 22), ('D12a', 29)]:
            with self.subTest(did=did, major=major):
                app, row, root = self.run_drawing(did, major=major)
                self.assertEqual(row['status'], 'ok', row['error'])
                document = next(d for d in app.documents if hasattr(d, 'Sheets'))
                for sheet in document.Sheets.values:
                    texts = [(d.text.X, d.text.Y) for d in sheet.live_dimensions]
                    for i, a in enumerate(texts):
                        self.assertTrue(1.5 <= a[0] <= sheet.Width - 1.5 and 1.5 <= a[1] <= sheet.Height - 1.5, a)
                        self.assertFalse(a[0] > sheet.Width - 18.5 and a[1] < 4.6, a)
                        for v in sheet.DrawingViews.views:   # a view's label sits above the view
                            if v.ShowLabel:
                                self.assertFalse(abs(a[0] - v.Center.X) <= 2.6 and v.Center.Y + v.Height / 2 - 0.2 <= a[1] <= v.Center.Y + v.Height / 2 + 1.7, (a, v.kind))
                        for b in texts[i + 1:]:
                            self.assertGreaterEqual(math.hypot(a[0] - b[0], a[1] - b[1]), 1.5 - 1e-9, (a, b))

    def test_views_do_not_overlap_each_other_stay_in_the_frame_and_clear_of_the_title_block(self):
        for did in self.drawing_ids:
            with self.subTest(did):
                app, row, root = self.run_drawing(did)
                self.assertEqual(row['status'], 'ok', row['error'])
                document = next(d for d in app.documents if hasattr(d, 'Sheets'))
                for sheet in document.Sheets.values:
                    boxes = [(v.Center.X - v.Width / 2, v.Center.Y - v.Height / 2, v.Center.X + v.Width / 2, v.Center.Y + v.Height / 2, v.kind) for v in sheet.DrawingViews.views]
                    for i, a in enumerate(boxes):
                        self.assertTrue(0.5 <= a[0] and a[2] <= sheet.Width - 0.5 and 0.5 <= a[1] and a[3] <= sheet.Height - 0.5, a)
                        for b in boxes[i + 1:]:
                            self.assertTrue(a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1], (a, b))
                    if sheet is document.Sheets.Item(1) and sheet.Width > sheet.Height:   # the ISO title block: right 18 cm, bottom 4.3 cm
                        for a in boxes:
                            self.assertFalse(a[2] > sheet.Width - 18.0 and a[1] < 4.4, a)

    def test_the_discs_diameter_is_a_diameter_dimension_on_its_circle(self):
        app, row, root = self.run_drawing('D16a')
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(sum(1 for c in app.calls if c[0] == 'GeneralDimensions.AddDiameter'), 1)
        self.assertIn('dimensions read back (mm): 60, 5, 20, 40', row['notes'])

    def test_every_drawing_builds_on_2016_2018_and_2025_with_the_same_files_and_readings(self):
        for major in (20, 22, 29):
            for did in self.drawing_ids:
                with self.subTest(major=major, did=did):
                    app, row, root = self.run_drawing(did, major=major)
                    self.assertEqual(row['status'], 'ok', row['error'])
                    self.assertEqual(row['files'], [did + '.idw', did + '.pdf', did + '.dwg'])
                    self.assertNotIn('kind', row)
                    self.assertTrue(any(n.startswith('dimensions read back') for n in row['notes']))
                    self.assertIn(('Application.SilentOperation', True), app.calls)
                    self.assertTrue(any(c[0] == 'DrawingDocument.SaveAsInventorDWG' for c in app.calls))
                    self.assertTrue(any(c[0] == 'Documents.Open' and c[2] is False for c in app.calls))

    def test_a_saved_drawing_never_carries_the_output_folder_or_a_user_profile_path(self):
        for did in ('D13a', 'D07a'):
            with self.subTest(did):
                app, row, root = self.run_drawing(did)
                self.assertEqual(row['status'], 'ok', row['error'])
                for name in row['files']:
                    if name.endswith(('.idw', '.dwg')):
                        data = (root/name).read_bytes()
                        for needle, wide in self.module.path_forms(root):
                            self.assertNotIn(needle.lower(), data.lower(), (name, needle))
                        self.assertEqual(self.module.saved_path_leaks(root/name, root), '')
                        if name.endswith('.idw'):   # the drawing still names its model, next to the folder that was blanked
                            model = next(o['model'] for o in self.designs[did]['ops'] if o['type'] == 'drawing')
                            self.assertIn((model + '.ipt').encode('utf-16-le'), data)
        # blanking is what keeps it clean: without it the row fails instead of shipping the path
        original = self.module.blank_saved_paths
        self.module.blank_saved_paths = lambda path, root: None
        self.addCleanup(setattr, self.module, 'blank_saved_paths', original)
        app, row, root = self.run_drawing('D13a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('carries a path from this machine (the output folder)', row['error'])

    def test_the_leak_check_finds_the_output_folder_and_a_profile_folder_in_either_encoding_and_lets_public_pass(self):
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        root = directory/'out'
        root.mkdir()
        for label, text, want in (('profile', 'C:\\Users\\bob\\Documents\\x.ipt', 'a user profile folder'),
                                  ('public', 'C:\\Users\\Public\\Documents\\Autodesk\\Templates', ''),
                                  ('folder', str(root).upper() + '\\D13a.idw', 'the output folder')):
            for encoding in ('ascii', 'utf-16-le'):
                with self.subTest(label=label, encoding=encoding):
                    target = directory/('leak-' + label + '.bin')
                    target.write_bytes(b'xx' + text.encode(encoding) + b'yy')
                    self.assertEqual(self.module.saved_path_leaks(target, root), want)
                    if label == 'folder':
                        self.module.blank_saved_paths(target, root)
                        self.assertEqual(self.module.saved_path_leaks(target, root), '')
                        self.assertEqual(len(target.read_bytes()), len(text.encode(encoding)) + 4)

    def test_a_missing_pdf_translator_and_a_missing_templates_folder_fail_with_their_reason(self):
        # a missing add-in is a precondition: one stop before recipe 1 that names the menu, not a failure per drawing
        with self.assertRaisesRegex(self.module.PreflightStop, r'PDF translator add-in is off.*Tools > Add-Ins'):
            self.run_drawing('D13a', configure=lambda a: setattr(a, 'pdf_translator_missing', True))
        def no_templates(a):
            a.DesignProjectManager.ActiveDesignProject.TemplatesPath = ''
        app, row, root = self.run_drawing('D13a', configure=no_templates)
        # no ISO.idw to find: the default drawing template, set to millimeters, and the row says so
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertIn(self.module.FALLBACK_NOTE, row['notes'])
        self.assertEqual(app.last_document.UnitsOfMeasure.LengthUnits, mock.DRAWING_CONSTANTS['kMillimeterLengthUnits'])
        def not_a_folder(a):
            a.DesignProjectManager.ActiveDesignProject.TemplatesPath = str(root/'D13a.idw') + os.sep
        app, row, root = self.run_drawing('D13a', configure=not_a_folder)
        self.assertIn(self.module.FALLBACK_NOTE, row['notes'])

    def test_a_drawing_without_an_iso_template_uses_any_idw_or_an_empty_template_set_to_millimeters(self):
        def only_company_template(a):
            for path in a.templates_path.rglob('*.idw'):
                path.unlink()
            (a.templates_path / 'Company.idw').write_text('recording template')
        app, row, root = self.run_drawing('D13a', configure=only_company_template)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        added = [c for c in app.calls if c[0] == 'Documents.Add' and c[1] == mock.DRAWING_CONSTANTS['kDrawingDocumentObject']]
        self.assertEqual(Path(added[0][2]).name, 'Company.idw')
        self.assertIn(self.module.FALLBACK_NOTE, row['notes'])
        self.assertEqual(app.last_document.UnitsOfMeasure.LengthUnits, mock.DRAWING_CONSTANTS['kMillimeterLengthUnits'])
        def dwg_default_and_no_idw(a):
            for path in a.templates_path.rglob('*.idw'):
                path.unlink()
            a.default_drawing_is_dwg = True
        app, row, root = self.run_drawing('D13a', configure=dwg_default_and_no_idw)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        added = [c for c in app.calls if c[0] == 'Documents.Add' and c[1] == mock.DRAWING_CONSTANTS['kDrawingDocumentObject']]
        self.assertEqual(added[0][2], '')   # the default .dwg template is not used: an empty name makes an Inventor drawing

    def test_a_com_failure_on_a_drawing_from_a_fallback_template_is_one_clear_message(self):
        def broken(a):
            for path in a.templates_path.rglob('*.idw'):
                path.unlink()
            a.default_drawing_is_dwg = True
            a.FileManager.GetTemplateFile = lambda kind, system=8961: a.get_template_file(kind, system)
            original = a.add_document
            def add(kind, template, visible):
                doc = original(kind, str(a.templates_path / 'x.dwg') if kind == 12292 else template, visible)
                return doc
            a.Documents.Add = add
        app, row, root = self.run_drawing('D13a', configure=broken)
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['error'], 'drawing not built: no usable metric drawing template (0x80004005)')

    def test_a_template_whose_title_block_has_no_prompts_gets_the_text_from_the_properties(self):
        app, row, root = self.run_drawing('D13a', prompted=False)
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertFalse(any(c[0] == 'Sheet.AddTitleBlock' for c in app.calls))
        self.assertTrue(any('comes from the drawing' in note for note in row['notes']))
        self.assertIn(('Property.Value', 'Title', 'P03a drawing'), app.calls)

    def test_enum_values_come_from_the_type_library_and_a_missing_name_is_an_error(self):
        saved = dict(mock.DRAWING_CONSTANTS)
        import win32com.client
        constants = win32com.client.constants
        original = constants.kIsoTopRightViewOrientation
        del constants.kIsoTopRightViewOrientation
        self.addCleanup(setattr, constants, 'kIsoTopRightViewOrientation', original)
        app, row, root = self.run_drawing('D13a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn("none of: kIsoTopRightViewOrientation", row['error'])

    def test_a_missing_model_is_not_scripted_and_a_selected_drawing_pulls_its_model_in_first(self):
        design = self.designs['D13a']
        app = mock.Application(design, major=20)
        app.drawing_shape = mock.DRAWING_SHAPES['P03a']
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        rows = self.module.run(app, str(directory), [design])
        self.assertEqual(rows[0]['status'], 'not_scripted')
        self.assertIn('drawing model unavailable: P03a', rows[0]['error'])
        picked = self.module.select_designs(self.module.DESIGNS, ['D13a'])
        self.assertEqual([d['id'] for d in picked], ['P03a', 'D13a'])
        self.assertEqual([d['id'] for d in self.module.select_designs(self.module.DESIGNS, ['P03a', 'D13a'])], ['P03a', 'D13a'])

    def test_unsupported_drawing_keys_stay_not_scripted(self):
        for key, value in (('parts_list', {'placement': 'top_right'}), ('balloons', True), ('centerlines', True)):
            broken = copy.deepcopy(self.designs['D13a'])
            broken['ops'][0][key] = value
            with self.assertRaisesRegex(self.module.NotScripted, key):
                self.module.check(broken)
        broken = copy.deepcopy(self.designs['D13a'])
        broken['ops'][0]['views'].append({'type': 'detail', 'center': [0, 0], 'diameter': 5, 'scale': '2:1'})
        with self.assertRaisesRegex(self.module.NotScripted, 'detail'):
            self.module.check(broken)


class InventorHoleRetryTests(unittest.TestCase):
    """P03a: the hole taken the blocked way removes nothing, on any version; the retry must start from a fresh face and sketch."""
    @classmethod
    def setUpClass(cls):
        cls.module = generated(json.loads(REAL.read_text()))
        cls.designs = {d['id']: d for d in cls.module.DESIGNS}

    def build(self, did, major, blocked):
        design = self.designs[did]
        app = mock.Application(design, major=major)
        app.hole_blocked_direction = blocked
        directory = tempfile.mkdtemp(dir=LANE_TMP)
        self.addCleanup(shutil.rmtree, directory, True)
        rows = self.module.run(app, directory, [design])
        return app, rows[0]

    def test_the_retry_after_a_hole_that_removed_nothing_selects_the_face_again_and_sketches_anew(self):
        for major in (20, 22, 29, 30):
            with self.subTest(major=major):
                app, row = self.build('P03a', major, 20993)   # the default direction (20993) is blocked here
                self.assertEqual(row['status'], 'ok', row['error'])
                holes = [c for c in app.calls if c[0] == 'HoleFeatures.AddDrilledByThroughAllExtent']
                self.assertEqual([c[3] for c in holes], [20993, 20994])
                self.assertEqual(app.holes_cut, 1)
                self.assertIn(('HoleFeatureDrilledByThroughAllExtent.Delete',), app.calls)
                self.assertEqual(sum(1 for c in app.calls if c[0] == 'Sketches.Add' and not isinstance(c[1], str)), 2)   # one sketch per attempt

    def test_a_polyline_outline_with_a_dimension_on_every_line_is_extruded_again_without_them_on_2016(self):
        design = self.designs['D04a']
        for major, refuse in ((20, True), (22, True), (20, False)):
            with self.subTest(major=major, refuse=refuse):
                app = mock.Application(design, major=major)
                app.refuse_dimensioned_outline = refuse
                directory = tempfile.mkdtemp(dir=LANE_TMP)
                self.addCleanup(shutil.rmtree, directory, True)
                row = self.module.run(app, directory, [design])[0]
                dimensions = [c for c in app.calls if c[0] == 'DimensionConstraint.Delete']
                extrudes = [c for c in app.calls if c[0] == 'ExtrudeFeatures.Add']
                if major == 20 and refuse:
                    self.assertEqual(row['status'], 'ok', row['error'])
                    self.assertEqual(len(extrudes), 2)
                    self.assertGreaterEqual(len(dimensions), 1)
                elif major == 22:
                    self.assertEqual(len(extrudes), 1)
                    self.assertEqual(row['status'], 'ok', row['error'])   # newer Inventor accepts it: no retry, no deletion
                    self.assertEqual(dimensions, [])
                else:
                    self.assertEqual((len(extrudes), dimensions), (1, []))

    def test_a_two_direction_rectangular_pattern_is_a_row_then_the_row_and_the_feature_along_the_other_axis_below_2018(self):
        design = self.designs['P07a']   # majors 20 and 21 (2016, 2017) take this path; only 2016 is measured
        for major, want in ((20, ['RectangularPatternFeatures.Add'] * 2), (21, ['RectangularPatternFeatures.Add'] * 2), (22, ['RectangularPatternFeatures.AddByDefinition'])):
            with self.subTest(major=major):
                app = mock.Application(design, major=major)
                directory = tempfile.mkdtemp(dir=LANE_TMP)
                self.addCleanup(shutil.rmtree, directory, True)
                row = self.module.run(app, directory, [design])[0]
                self.assertEqual(row['status'], 'ok', row['error'])
                calls = [c for c in app.calls if c[0].startswith('RectangularPatternFeatures.Add')]
                self.assertEqual([c[0] for c in calls], want)
                if major < 22:
                    first, second = calls
                    self.assertEqual(len(first), 6)    # features, axis, natural, count, spacing: the X row
                    self.assertEqual((first[3], first[4], first[5]), (True, 3, 1.0))
                    self.assertEqual(len(second), 6)
                    self.assertEqual((second[3], second[4], second[5]), (True, 2, 1.0))
                    self.assertEqual(second[1].Count, 2)   # the hole and the row
                    self.assertEqual(first[1].Count, 1)

    def test_a_hole_that_cuts_the_first_time_is_made_once(self):
        for major, blocked in ((20, 20994), (22, 20994), (30, 20994), (30, None)):
            with self.subTest(major=major, blocked=blocked):
                app, row = self.build('P03a', major, blocked)
                self.assertEqual(row['status'], 'ok', row['error'])
                self.assertEqual(sum(1 for c in app.calls if c[0] == 'HoleFeatures.AddDrilledByThroughAllExtent'), 1)
                self.assertNotIn(('HoleFeatureDrilledByThroughAllExtent.Delete',), app.calls)


class InventorPrivacyTests(unittest.TestCase):
    """Nothing of the volunteer's profile goes into the zip: default folder, refused folders, a scan of every kept file, redacted logs."""
    ENV = {'USERPROFILE': 'C:\\Users\\bob', 'USERNAME': 'bob'}

    @classmethod
    def setUpClass(cls):
        cls.module = generated(json.loads(REAL.read_text()))
        cls.designs = {d['id']: d for d in cls.module.DESIGNS}

    def with_env(self, env):
        self.module.PRIVACY_ENV = env
        self.addCleanup(setattr, self.module, 'PRIVACY_ENV', None)

    def build(self, payload=b'', did='P03a'):
        design = self.designs[did]
        app = mock.Application(design, major=22)
        app.save_payload = payload
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        row = self.module.run(app, str(directory), [design])[0]
        return row, directory/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)

    def test_the_default_output_is_the_public_folder(self):
        self.assertEqual(self.module.PUBLIC_OUTPUT, 'C:\\Users\\Public\\FixtureOut')
        source = (ROOT/'builders/dist/inventor/build_inventor.py').read_text()
        self.assertIn('PUBLIC_OUTPUT if sys.platform == "win32"', source)
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        self.assertIn('C:\\Users\\Public\\FixtureOut', vb)
        self.assertNotIn('SpecialFolder.MyDocuments), "inventor-fixtures"', vb)

    def test_an_output_folder_in_the_profile_or_onedrive_or_with_the_user_name_is_refused_before_anything_is_made(self):
        self.with_env(self.ENV)
        for bad in ('C:\\Users\\bob\\Documents\\out', 'c:\\users\\BOB', 'D:\\data\\bob\\out', 'C:\\Users\\Public\\OneDrive\\out', 'E:\\OneDrive - Firm\\x'):
            with self.subTest(bad):
                with self.assertRaisesRegex(ValueError, 'user profile or OneDrive'):
                    self.module.refuse_private_output(bad)
        for good in ('C:\\Users\\Public\\FixtureOut', 'D:\\FixtureOut', 'C:\\Users\\bobby\\x' if False else 'C:\\Fixture\\out'):
            self.module.refuse_private_output(good)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        self.with_env({'USERPROFILE': str(directory), 'USERNAME': 'bob'})
        with self.assertRaisesRegex(ValueError, 'user profile or OneDrive'):
            self.module.run(mock.Application(self.designs['P03a'], major=22), str(directory/'out'), [self.designs['P03a']])
        self.assertFalse((directory/'out').exists())

    def test_a_kept_file_with_the_profile_path_or_the_user_name_fails_the_row_and_is_deleted(self):
        self.with_env(self.ENV)
        import zlib
        cases = {'profile ascii': b'C:\\Users\\bob\\Documents\\x.ipt', 'profile utf-16': 'c:\\USERS\\Bob\\Documents'.encode('utf-16-le'),
                 'name as a path part': b'\\\\server\\bob\\share', 'another user': b'D:\\Users\\alice\\x',
                 'inside a zlib stream': zlib.compress(b'C:\\Users\\bob\\Documents\\x.ipt' * 3), 'utf-16 inside a zlib stream': zlib.compress('C:\\Users\\bob\\x'.encode('utf-16-le') * 3),
                 'onedrive': b'x\\OneDrive\\y'}
        for label, payload in cases.items():
            with self.subTest(label):
                row, root = self.build(payload)
                self.assertEqual(row['status'], 'failed')
                self.assertRegex(row['error'], r'P03a\.ipt carries the profile path or user name of this machine \([1-9][0-9]* hits\)')
                self.assertEqual(row['files'], [])
                self.assertEqual(list(root.glob('P03a.*')), [])
                self.assertNotIn('bob', row['error'])

    def test_clean_files_and_the_public_folder_pass_and_a_short_name_does_not_match_inside_other_words(self):
        self.with_env(self.ENV)
        for payload in (b'', b'C:\\Users\\Public\\Documents\\Autodesk\\Inventor 2016\\Templates', b'a bob b, bobcat\\x, boba', zlib_payload() if False else b'\x78\x9cnot a stream'):
            row, root = self.build(payload)
            self.assertEqual(row['status'], 'ok', row['error'])
        self.with_env({'USERPROFILE': 'C:\\Users\\ab', 'USERNAME': 'ab'})   # a two-letter name is too short to look for
        row, root = self.build(b'\\ab\\')
        self.assertEqual(row['status'], 'ok')

    def test_author_and_last_saved_by_carry_the_neutral_name_company_and_manager_are_blank_and_inventors_user_name_is_neutral_during_the_run(self):
        design = self.designs['P03a']
        app = mock.Application(design, major=22)
        directory = tempfile.mkdtemp(dir=LANE_TMP)
        self.addCleanup(shutil.rmtree, directory, True)
        row = self.module.run(app, directory, [design])[0]
        self.assertEqual(row['status'], 'ok', row['error'])
        values = {call[1]: call[2] for call in app.calls if call[0] == 'Property.Value'}
        self.assertEqual((values['Author'], values['Last Saved By']), ('Fixture Builder', 'Fixture Builder'))
        for name in ('Company', 'Manager', 'Designer', 'Engineer', 'Checked By', 'Creator'):
            self.assertEqual(values[name], '', name)
        # Inventor's own user name is the neutral one for the whole run (it is what Inventor writes at save) and the old one comes back
        names = [call[1] for call in app.calls if call[0] == 'GeneralOptions.UserName']
        self.assertEqual(names, ['Fixture Builder', 'Windows User'])
        self.assertEqual(app.GeneralOptions.UserName, 'Windows User')
        self.assertLess(app.calls.index(('GeneralOptions.UserName', 'Fixture Builder')), next(i for i, c in enumerate(app.calls) if c[0] == 'Document.SaveAs'))

    def test_the_same_holds_for_a_drawing(self):
        drawing_design = self.designs['D13a']
        app = mock.Application(drawing_design, major=22)
        app.drawing_shape = mock.DRAWING_SHAPES['P03a']
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        original = self.module.new_output_folder
        def seeding(parent, base):
            folder = Path(original(parent, base))
            (folder/'P03a.ipt').write_text('the model')
            return folder
        self.module.new_output_folder = seeding
        self.addCleanup(setattr, self.module, 'new_output_folder', original)
        row = self.module.run(app, str(directory), [drawing_design])[0]
        self.assertEqual(row['status'], 'ok', row['error'])
        values = {call[1]: call[2] for call in app.calls if call[0] == 'Property.Value'}
        self.assertEqual((values['Author'], values['Last Saved By'], values['Company'], values['Manager']), ('Fixture Builder', 'Fixture Builder', '', ''))

    def test_a_file_that_cannot_be_scanned_or_removed_never_stays_with_its_content(self):
        self.with_env(self.ENV)
        # a scan that fails counts as a hit: the row fails and its files go
        original = self.module.privacy_hits
        def broken(path, env=None):
            raise OSError('cannot read')
        self.module.privacy_hits = broken
        self.addCleanup(setattr, self.module, 'privacy_hits', original)
        row, root = self.build()
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(list(root.glob('P03a.*')), [])
        self.module.privacy_hits = original
        # an unlink that always fails: the file is truncated instead, and the rest of the list is still gone through
        real_unlink = Path.unlink
        def stuck(self, *args, **kwargs):
            if self.name.startswith('P03a'):
                raise PermissionError('in use')
            return real_unlink(self, *args, **kwargs)
        Path.unlink = stuck
        self.addCleanup(setattr, Path, 'unlink', real_unlink)
        self.module.time.sleep = lambda seconds: None
        row, root = self.build(b'C:\\Users\\bob\\x')
        self.assertEqual(row['status'], 'failed')
        for name in ('P03a.ipt', 'P03a.step'):
            self.assertTrue((root/name).is_file())
            self.assertEqual((root/name).stat().st_size, 0, name)   # truncated, not left with the path in it

    def test_every_file_in_the_output_folder_is_swept_not_only_the_files_a_row_lists(self):
        self.with_env(self.ENV)
        design = self.designs['P03a']
        app = mock.Application(design, major=22)
        app.extra_files = {'stray.bin': b'xx C:\\Users\\bob\\Documents\\y xx', 'notes.txt': b'see C:\\Users\\bob\\Documents\\y and \\bob\\z',
                           'inflated.dat': __import__('zlib').compress(b'C:\\Users\\bob\\x' * 4)}
        directory = tempfile.mkdtemp(dir=LANE_TMP)
        self.addCleanup(shutil.rmtree, directory, True)
        row = self.module.run(app, directory, [design])[0]
        root = Path(directory)/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertFalse((root/'stray.bin').exists())     # a byte-scanned hit is removed
        self.assertFalse((root/'inflated.dat').exists())  # also one inside a zlib stream
        text = (root/'notes.txt').read_text()             # a text file is scrubbed, then kept
        self.assertNotIn('bob', text)
        self.assertIn('%USERPROFILE%', text)
        for name in ('run.log', 'results.json'):
            self.assertNotIn('\\bob', (root/name).read_text().replace('\\\\', '\\'))

    def test_scrubbing_and_scanning_cover_other_users_short_names_forward_slashes_and_a_path_that_ends_a_sentence(self):
        self.with_env(self.ENV)
        scrub = self.module.scrub_text
        self.assertEqual(scrub('see C:\\Users\\JOSEPE~1\\AppData\\x.'), 'see %USERPROFILE%\\<path>.')   # the whole path goes, the sentence's full stop stays
        self.assertEqual(scrub('it is in C:\\Users\\alice.'), 'it is in %USERPROFILE%.')
        self.assertEqual(scrub('C:/Users/carol/x\nd:\\users\\dave\\y'), '%USERPROFILE%\\<path>\n%USERPROFILE%\\<path>')
        self.assertEqual(scrub('C:\\Users\\Public\\Documents\\x'), 'C:\\Users\\Public\\Documents\\x')   # the shared profile is exempt
        self.assertNotEqual(scrub('C:\\Users\\PublicFoo\\x'), 'C:\\Users\\PublicFoo\\x')
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        for label, data in (('short 8.3', b'C:\\Users\\JOSEPE~1\\x'), ('other user', 'c:/users/carol/x'.encode('utf-16-le')), ('public foo', b'C:\\Users\\PublicFoo\\x')):
            target = directory/'f.bin'
            target.write_bytes(data)
            self.assertGreater(self.module.privacy_hits(target), 0, label)
        for data in (b'C:\\Users\\Public\\x', b'C:\\Users\\Public', b'D:\\Users\\public\\y'):
            target.write_bytes(data)
            self.assertEqual(self.module.privacy_hits(target), 0, data)

    def test_a_utf16_path_at_an_odd_offset_a_path_without_a_drive_letter_and_one_in_a_zip_member_are_found_and_the_shared_profiles_pass(self):
        import zlib as z
        self.with_env(self.ENV)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        wide = 'C:\\Users\\carol\\Documents\\x'.encode('utf-16-le')
        cases = {'odd offset': b'x' + wide, 'even offset': b'xy' + wide, 'no drive letter': b'\\Users\\carol\\x', 'forward slashes': b'/Users/carol/x',
                 'odd offset, no drive, forward': b'z' + '/Users/carol/x'.encode('utf-16-le'),
                 'odd offset in a zlib stream': b'q' + z.compress(b'k' + wide * 3), 'profile path of the user, odd': b'q' + 'C:\\Users\\bob'.encode('utf-16-le')}
        for label, data in cases.items():
            target.write_bytes(data)
            self.assertGreater(self.module.privacy_hits(target), 0, label)
        import zipfile as zf
        with zf.ZipFile(directory/'k.zip', 'w') as archive:
            archive.writestr('inner.txt', b'see C:\\Users\\carol\\x')
            archive.writestr('wide.bin', b'o' + wide)
        self.assertGreater(self.module.privacy_hits(directory/'k.zip'), 1)
        for exempt in ('Public', 'Default', 'All Users', 'Shared'):
            for data in (('C:\\Users\\' + exempt + '\\x').encode(), ('/Users/' + exempt + '/x').encode(), b'o' + ('C:\\Users\\' + exempt + '\\x').encode('utf-16-le')):
                target.write_bytes(data)
                self.assertEqual(self.module.privacy_hits(target), 0, (exempt, data))
        self.assertEqual(self.module.scrub_text('in \\Users\\carol\\x\nand /Users/dave/y'), 'in %USERPROFILE%\\<path>\nand %USERPROFILE%\\<path>')

    def test_the_step_header_never_carries_the_output_folder_or_the_windows_users_names(self):
        design = self.designs['P03a']
        app = mock.Application(design, major=22)
        token = 'zq8distinctivefolder'
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))/token
        directory.mkdir()
        self.addCleanup(shutil.rmtree, directory.parent, True)
        row = self.module.run(app, str(directory), [design])[0]
        root = directory/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)
        self.assertEqual(row['status'], 'ok', row['error'])
        text = (root/'P03a.step').read_text()
        self.assertNotIn(token, text)
        self.assertNotIn('Windows User', text)
        header = re.search(r'FILE_NAME\((.*?)\);', text, re.S).group(1)
        self.assertEqual(header, "'P03a.step','2026-11-25T12:00:00',('Fixture Builder'),('Fixture Builder'),'Inventor','Autodesk Inventor',''")
        self.assertIn("FILE_DESCRIPTION(('recording fake STEP file'),'2;1');", text)   # the rest of the file is untouched
        self.assertIn('FILE_SCHEMA', text)
        # the iLogic rule does the same to the same header
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        self.assertIn('SanitizeStep(target)', vb)
        self.assertIn("fields(2) = \"('Fixture Builder')\"", vb)

    def test_a_non_latin_user_name_is_found_in_utf8_and_utf16_at_either_alignment_and_scrubbed(self):
        self.with_env({'USERPROFILE': 'D:\\\u0418\u0432\u0430\u043d', 'USERNAME': '\u0418\u0432\u0430\u043d'})
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        for label, data in (('path utf-16 even', 'D:\\\u0418\u0432\u0430\u043d\\out'.encode('utf-16-le')), ('path utf-16 odd', b'x' + 'D:\\\u0418\u0432\u0430\u043d\\out'.encode('utf-16-le')),
                            ('path utf-8', 'D:\\\u0418\u0432\u0430\u043d\\out'.encode('utf-8')), ('name part utf-16 odd', b'q' + 'E:\\x\\\u0438\u0432\u0430\u043d\\y'.encode('utf-16-le')),
                            ('name part utf-8 other case', 'E:\\x\\\u0418\u0412\u0410\u041d\\y'.encode('utf-8'))):
            target.write_bytes(data)
            self.assertGreater(self.module.privacy_hits(target), 0, label)
        self.assertNotIn('\u0418\u0432\u0430\u043d', self.module.scrub_text('in D:\\\u0418\u0432\u0430\u043d\\out and \\\u0418\u0432\u0430\u043d\\z'))
        with self.assertRaisesRegex(ValueError, 'user profile or OneDrive'):
            self.module.refuse_private_output('D:\\\u0418\u0432\u0430\u043d\\out')

    def test_reaching_the_stream_cap_counts_as_a_hit_and_a_normal_file_does_not_reach_it(self):
        self.with_env(self.ENV)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        target.write_bytes(b'abc' + b'\x78\x9c nothing ' * 50 + b'tail')
        self.assertEqual(self.module.privacy_hits(target), 0)
        self.assertGreaterEqual(self.module.privacy_hits(target, stream_cap=5), 1)   # past the cap nothing was inflated: fail closed

    def test_public_followed_by_a_dot_or_more_letters_is_not_the_shared_profile_and_a_unc_path_is_scrubbed_from_an_error(self):
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        for text in ('C:\\Users\\Public.bob\\x', 'C:\\Users\\PublicBob\\x', 'C:\\Users\\Default.carol\\x'):
            target.write_bytes(text.encode())
            self.assertGreater(self.module.privacy_hits(target), 0, text)
        target.write_bytes(b'C:\\Users\\Public\\x and C:\\Users\\Default\\y')
        self.assertEqual(self.module.privacy_hits(target), 0)
        shown = self.module.error_text(RuntimeError('cannot open \\\\fileserver\\share\\projects\\a.ipt now'), directory)
        self.assertNotIn('fileserver', shown)
        self.assertNotIn('projects', shown)
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        for text in ('app.GeneralOptions.UserName = "Fixture Builder"', 'app.GeneralOptions.UserName = previousUser', 'Function SweepOutput(root As String, archiveFiles As List(Of String), rows As List(Of Object)) As Integer',
                     'row("status") = "failed"', '(?:public|default|all users|shared)(?![a-z0-9_~$.-])'):
            self.assertIn(text, vb)

    def test_computer_name_domain_logon_server_and_unc_prefixes_are_scanned_scrubbed_and_refused(self):
        self.with_env({'USERPROFILE': 'C:\\Users\\jsmith', 'USERNAME': 'jsmith', 'COMPUTERNAME': 'DESKTOP-AB12CD', 'USERDOMAIN': 'ACMECORP', 'LOGONSERVER': '\\\\DC01X'})
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        for label, data in (('computer', b'host DESKTOP-AB12CD ok'), ('computer lower utf-16', b'q' + 'host desktop-ab12cd ok'.encode('utf-16-le')), ('logon server', b'srv=DC01X;'),
                            ('domain as a part', b'D:\\x\\ACMECORP\\y'), ('domain utf-8', 'D:\\x\\acmecorp\\y'.encode('utf-8'))):
            target.write_bytes(data)
            self.assertGreater(self.module.privacy_hits(target), 0, label)
        target.write_bytes(b'DESKTOP-AB12CDEF and xDC01X and nothing')   # a longer word is another word
        self.assertEqual(self.module.privacy_hits(target), 0)
        scrubbed = self.module.scrub_text('on DESKTOP-AB12CD via \\\\fileserver\\share\\a\\b and \\\\?\\C:\\x')
        self.assertNotIn('DESKTOP', scrubbed)
        self.assertNotIn('fileserver', scrubbed)
        self.assertIn('%COMPUTERNAME%', scrubbed)
        self.assertIn('%UNC%', scrubbed)
        self.assertIn('\\\\?\\C:\\x', scrubbed)   # an extended-length prefix is not a server
        for bad in ('\\\\DESKTOP-AB12CD\\share\\out', 'D:\\ACMECORP\\out'):
            with self.assertRaisesRegex(ValueError, 'user profile or OneDrive'):
                self.module.refuse_private_output(bad)
        # a computer name that is an ordinary word is not looked for
        self.with_env({'USERPROFILE': 'C:\\Users\\jsmith', 'USERNAME': 'jsmith', 'COMPUTERNAME': 'Output', 'USERDOMAIN': 'WORKGROUP'})
        self.assertEqual(self.module.profile_terms()[2], [])
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        for text in ('Function ComputerWords()', '"COMPUTERNAME"', '"LOGONSERVER"', '"USERDOMAIN"', '"%UNC%"', '"%COMPUTERNAME%"'):
            self.assertIn(text, vb)

    def test_the_whole_path_after_a_user_folder_is_scrubbed_and_a_name_with_a_space_leaves_nothing(self):
        self.with_env({'USERPROFILE': 'C:\\Users\\John Smith', 'USERNAME': 'John Smith'})
        scrub = self.module.scrub_text
        for text in ('C:\\Users\\John Smith\\Dropbox (Acme Corp)\\Parts\\x.ipt', 'C:\\Users\\bob\\Dropbox (Acme Corp)\\Parts\\x.ipt',
                     'D:\\data\\John Smith\\Dropbox (Acme Corp)\\x', 'C:/Users/John Smith/OneDrive - Acme Corp/x'):
            shown = scrub('opened ' + text + ' and failed')
            for word in ('Acme', 'Smith', 'Corp', 'Dropbox', 'bob', 'Parts'):
                self.assertNotIn(word, shown, text)
            self.assertTrue(shown.startswith('opened ') and shown.endswith(' and failed'), shown)   # the sentence around it stays
        self.assertEqual(scrub('see C:\\Users\\alice.'), 'see %USERPROFILE%.')
        self.assertEqual(scrub('in C:\\Users\\carol\\Documents\\x.ipt.'), 'in %USERPROFILE%\\<path>.')
        self.assertEqual(scrub('C:\\Users\\Public\\Documents\\x'), 'C:\\Users\\Public\\Documents\\x')
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        for text in ('Const PathTail As String', 'Function ShortenTail(', '"\\<path>"'):
            self.assertIn(text, vb)

    def test_the_profile_folders_leaf_a_relocated_onedrive_and_a_redirected_documents_folder_are_scanned_scrubbed_and_refused(self):
        self.with_env({'USERPROFILE': 'C:\\Users\\jsmith.ACME', 'USERNAME': 'jsmith', 'OneDrive': 'D:\\Cloud\\OneDrive - Acme', 'OneDriveCommercial': 'D:\\Cloud\\Work',
                       'FIXTURE_DOCUMENTS': 'E:\\Redirected\\Docs', 'HOMESHARE': '\\\\filer\\home\\jsmith'})
        names = self.module.profile_terms()[1]
        self.assertIn('jsmith.ACME', names)    # the profile folder's leaf is not the user name
        self.assertIn('jsmith', names)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        for label, data in (('leaf', b'X:\\mnt\\jsmith.ACME\\y'), ('leaf utf-16 odd', b'q' + 'X:\\mnt\\jsmith.ACME\\y'.encode('utf-16-le')), ('onedrive root', b'D:\\Cloud\\Work\\p\\q'),
                            ('documents', b'E:\\Redirected\\Docs\\a.ipt'), ('documents utf-16', 'E:\\Redirected\\Docs\\a.ipt'.encode('utf-16-le')), ('network home', b'\\\\filer\\home\\jsmith\\z')):
            target.write_bytes(data)
            self.assertGreater(self.module.privacy_hits(target), 0, label)
        shown = self.module.scrub_text('E:\\Redirected\\Docs\\Acme Plans\\a.ipt and D:\\Cloud\\OneDrive - Acme\\x\\y and X:\\mnt\\jsmith.ACME\\q')
        for word in ('Redirected', 'Acme', 'jsmith'):
            self.assertNotIn(word, shown)
        for bad in ('E:\\Redirected\\Docs\\out', 'D:\\Cloud\\Work', 'X:\\mnt\\jsmith.ACME\\out', '\\\\filer\\home\\jsmith\\out'):
            with self.assertRaisesRegex(ValueError, 'user profile or OneDrive'):
                self.module.refuse_private_output(bad)
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        for text in ('"HOMESHARE"', 'Environment.SpecialFolder.MyDocuments', 'profile.LastIndexOf("\\"c)', '"OneDriveCommercial"'):
            self.assertIn(text, vb)

    def test_a_crash_or_ctrl_c_still_sweeps_the_folder_and_what_cannot_be_cleaned_is_named_on_the_console(self):
        import contextlib, io
        self.with_env(self.ENV)
        for stuck in (False, True):
            with self.subTest(stuck=stuck):
                design = self.designs['P03a']
                app = mock.Application(design, major=22)
                app.save_payload = b'C:\\Users\\bob\\Documents\\x.ipt'
                app.extra_files = {'stray.bin': b'again C:\\Users\\bob\\y'}
                directory = tempfile.mkdtemp(dir=LANE_TMP)
                self.addCleanup(shutil.rmtree, directory, True)
                def interrupt(application, document, target):
                    raise KeyboardInterrupt()
                originals = (self.module.export_step, self.module.remove_file)
                self.module.export_step = interrupt
                if stuck:
                    self.module.remove_file = lambda path: False
                def restore():
                    self.module.export_step, self.module.remove_file = originals
                self.addCleanup(restore)
                out = io.StringIO()
                with contextlib.redirect_stdout(out), self.assertRaises(KeyboardInterrupt):
                    self.module.run(app, directory, [design])
                restore()
                root = Path(directory)/('build_inventor-Inventor-' + self.module.BUILDER_VERSION)
                if stuck:
                    self.assertIn('delete this folder, do not send it', out.getvalue())
                    self.assertTrue((root/'stray.bin').exists())   # (the stand-in could not remove it: the message says so)
                else:
                    self.assertFalse((root/'stray.bin').exists())
                    self.assertFalse((root/'P03a.ipt').exists())
                    self.assertIn('This run stopped before it finished', out.getvalue())
                    self.assertNotIn('bob', (root/'run.log').read_text())
        vb = (ROOT/'builders/dist/inventor/build_inventor.vb').read_text()
        for text in ('Private outputRootNow As String', 'delete this folder, do not send it', 'This run stopped before it finished', 'Function RemoveFile(path As String) As Boolean'):
            self.assertIn(text, vb)

    def test_a_user_name_that_is_a_common_word_or_too_short_is_not_looked_for_but_the_profile_path_still_is(self):
        for name in ('ab', 'admin', 'Public', 'Users', 'Documents', 'Fixture'):
            self.with_env({'USERPROFILE': 'C:\\Users\\' + name, 'USERNAME': name})
            self.assertEqual(self.module.profile_terms()[1], [], name)
        self.with_env({'USERPROFILE': 'C:\\Users\\admin', 'USERNAME': 'admin'})
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'f.bin'
        target.write_bytes(b'\\admin\\ and \\documents\\')
        self.assertEqual(self.module.privacy_hits(target), 0)
        target.write_bytes(b'C:\\Users\\admin\\x')
        self.assertGreater(self.module.privacy_hits(target), 0)

    def test_the_entry_point_prints_a_scrubbed_traceback_and_the_scan_stays_fast_on_a_large_file(self):
        source = (ROOT/'builders/dist/inventor/build_inventor.py').read_text()
        self.assertIn('print(scrub_text(traceback.format_exc()))', source)
        self.with_env(self.ENV)
        self.assertEqual(self.module.scrub_text('Traceback File "C:\\Users\\bob\\Downloads\\build_inventor.py", line 1'), 'Traceback File "%USERPROFILE%\\<path>", line 1')
        import random, time as clock
        random.seed(1)
        chunk = random.randbytes(1 << 20)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'big.bin'
        with open(target, 'wb') as handle:
            for index in range(48):
                handle.write(chunk[index:] + b'\x78\x9c' * 500 + chunk[:index])
        started = clock.monotonic()
        self.assertEqual(self.module.privacy_hits(target), 0)
        self.assertLess(clock.monotonic() - started, 30)

    def test_logs_and_results_are_redacted_before_they_are_zipped(self):
        self.with_env(self.ENV)
        directory = Path(tempfile.mkdtemp(dir=LANE_TMP))
        self.addCleanup(shutil.rmtree, directory, True)
        target = directory/'run.log'
        target.write_text('open C:\\Users\\bob\\Documents\\x.ipt\nc:/users/BOB/y\n\\bob\\z\nC:\\\\Users\\\\bob\\\\q', encoding='utf-8')
        self.module.redact_profile(target)
        text = target.read_text(encoding='utf-8')
        self.assertNotRegex(text.lower(), r'bob')
        self.assertIn('%USERPROFILE%', text)
        self.assertIn('%USERNAME%', text)
        # and the real run's zip carries only the redacted copies
        original_stamp = self.module.stamp
        with patch.object(self.module, 'stamp', return_value=original_stamp() + r' C:\Users\bob\Documents\x.ipt'):
            row, root = self.build()
        zip_path = next(root.glob('*.zip'))
        self.module.check_zip(zip_path)
        with zipfile.ZipFile(zip_path) as archive:
            prefix = zip_path.stem + '/'
            log = archive.read(prefix + 'run.log').decode('utf-8')
            self.assertNotIn('bob', log.lower())
            self.assertIn('%USERPROFILE%', log)
            self.assertNotIn(str(root), log)
            self.assertIn('Fixture Builder output folder:', log)
            self.assertIn('results.json', ' '.join(archive.namelist()))


if __name__ == '__main__':
    unittest.main()
