"""Dispatch contracts and regressions from Makers 2026 SP4 field evidence."""
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, PROPERTIES, validate_call
from builders.tests.test_solidworks import runtime, source_spec, lint_vba


# These are interfaces, not the emitter's helper names. Document dispatch exposes
# ModelDoc2 plus PartDoc/AssemblyDoc, depending on the document in use.
RECEIVERS = {
    'app.GetMathUtility()': ('IMathUtility',),
    'PartDocument(doc)': ('IPartDoc',), 'AssemblyDocument(doc)': ('IAssemblyDoc',),
    'topology': ('IEntity',), 'sketchSegment': ('ISketchSegment',),
    'doc.SketchManager.ActiveSketch': ('ISketch',),
    'doc.SketchManager': ('ISketchManager',), 'doc.FeatureManager': ('IFeatureManager',),
    'doc.Extension': ('IModelDocExtension',), 'doc.SelectionManager': ('ISelectionMgr',),
    'app': ('ISldWorks',), 'doc': ('IModelDoc2',),
    'feature': ('IFeature', 'IComponent2'), 'active': ('IModelDoc2',),
    'segment': ('ISketchSegment',), 'display': ('IDisplayDimension',),
    'value': ('IDimension',), 'data': ('ISelectData',),
    'manager': ('ICustomPropertyManager',), 'body': ('IBody2',),
    'entity': ('IFace2', 'IEdge', 'IEntity'), 'curve': ('ICurve',),
    'vertex': ('IVertex',), 'edge': ('IEdge',), 'face': ('IFace2', 'IEntity'),
    'component': ('IComponent2',), 'model': ('IModelDoc2',),
    'support': ('IPartDoc', 'IFace2', 'IComponent2'), 'point': ('IMathPoint',),
    'axis1': ('IFeature',), 'axis2': ('IFeature',),
}


def arguments(text, parenthesized):
    """Count top-level VBA args, respecting nested calls and quoted commas."""
    depth, quoted, count, seen = 0, False, 1, False
    for char in text:
        if char == '"': quoted = not quoted
        if not quoted:
            if char == '(':
                depth += 1
            elif char == ')':
                if depth == 0 and parenthesized: return count if seen else 0
                depth -= 1
            elif char == ',' and depth == 0: count += 1
        if char.strip(): seen = True
    return count if seen else 0


def validate_vba_dispatch(macro):
    names = '|'.join(re.escape(n) for n in sorted(RECEIVERS, key=len, reverse=True))
    pattern = re.compile(r'\b(' + names + r')\.(\w+)')
    checked = set()
    for raw in macro.splitlines():
        line = re.sub(r'^\s*\d+\s+', '', raw).strip()
        if not line or line.startswith("'") or line.startswith('stepLabel ='): continue
        for match in pattern.finditer(line):
            # Ignore receiver-like text inside string literals.
            if line[:match.start()].count('"') % 2: continue
            receiver, member = match.groups()
            owners = RECEIVERS[receiver]
            methods = [(i, METHODS[i][member]) for i in owners if member in METHODS.get(i, {})]
            properties = [(i, PROPERTIES[i][member]) for i in owners if member in PROPERTIES.get(i, {})]
            if not methods and not properties: raise AssertionError('unknown API: ' + match[0])
            tail = line[match.end():].strip()
            if methods:
                count = arguments(tail[1:], True) if tail.startswith('(') else arguments(tail, False)
                if count not in [len(signature) for _, signature in methods]:
                    raise AssertionError('%s: wrong arity %d' % (match[0], count))
                checked.add((methods[0][0], member))
            else:
                if tail.startswith('('):
                    count = arguments(tail[1:], True)
                    if count not in [len(signature[0]) for _, signature in properties]:
                        raise AssertionError('%s: wrong property index arity' % match[0])
                checked.add((properties[0][0], member))
    return checked


class ApiContractTests(unittest.TestCase):
    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = runtime(source_spec())

    def test_every_documented_signature_rejects_wrong_interface_and_arity(self):
        values = dict(B=False, I=0, D=0.0, S='', O=None,
                      A=sw.Variant(8197, (0.0,)), L=sw.Variant(16387, 0))
        for interface, members in METHODS.items():
            for name, signature in members.items():
                args = tuple(values[t] for t in signature)
                validate_call(interface, name, args)
                for broken in (args + (None,), args[:-1] if args else (None,)):
                    with self.subTest(interface=interface, method=name), self.assertRaises(AssertionError):
                        validate_call(interface, name, broken)
                with self.assertRaises(AssertionError): validate_call('IDrawingDoc', name, args)
        self.assertEqual(len(METHODS['IFeatureManager']['FeatureExtrusion3']), 23)
        self.assertEqual(len(METHODS['IFeatureManager']['FeatureCut4']), 27)
        self.assertEqual(len(METHODS['IModelDocExtension']['SaveAs']), 6)
        self.assertEqual(len(METHODS['IAssemblyDoc']['AddMate5']), 15)

    def test_mock_rejects_invented_sketch_method_wrong_owner_and_variant_arrays(self):
        app = sw.Application()
        doc = sw.Document(app)
        app.currentdoc = doc
        with self.assertRaises(AttributeError): doc.SketchManager.ActiveSketch.GetFeature()
        with self.assertRaises(AttributeError): doc.FeatureManager.CreateLine(0,0,0,1,0,0)
        segment = doc.SketchManager.CreateLine(0,0,0,1,0,0)
        with self.assertRaises(AssertionError): segment.Select2(False, 0)
        with self.assertRaises(AssertionError): doc.FeatureManager.FeatureExtrusion3(*([False]*22))
        with self.assertRaises(TypeError): app.GetMathUtility().CreatePoint((0.,0.,0.))
        with self.assertRaises(TypeError): app.GetMathUtility().CreateTransform(sw.Variant(8204, (0.,)*16))
        with self.assertRaises(TypeError): doc.SketchManager.ActiveSketch()
        with self.assertRaises(AssertionError): doc.SketchManager.ActiveSketch = None
        with self.assertRaises(AssertionError): doc.GetBodies2(0, False)
        with self.assertRaises(AssertionError): sw.Face(app).Select4(False, None)
        self.assertIsNone(app.SetUserPreferenceToggle(10, False))

    def test_document_and_topology_interfaces_are_explicit(self):
        app = sw.Application()
        doc = sw.Document(app)
        part = self.scope['api_interface'](doc, 'PartDoc')
        self.assertEqual(part.GetBodies2(0, False), ())
        with self.assertRaises(AssertionError): part.AddComponent5('',0,'',False,'',0,0,0)
        topology = self.scope['api_interface'](sw.Face(app), 'Entity')
        self.assertTrue(topology.Select4(False, None))
        self.assertEqual(app.interface_queries, ['IPartDoc', 'IEntity'])
        with self.assertRaisesRegex(RuntimeError, 'interface unavailable'):
            self.scope['api_interface'](doc, 'InventedInterface')

    def test_all_35_field_rows_complete_with_validated_dispatch(self):
        evidence = json.loads(Path(__file__).with_name('fixtures_solidworks_field_failures.json').read_text())
        self.assertEqual(len(evidence), 35)
        ids = {r['id'] for r in evidence}
        self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] in ids]
        app = sw.Application('34.4.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            rows = self.scope['run'](app, folder)
        self.assertEqual({r['id'] for r in rows}, ids)
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
        for interface, member, args, access in app.dispatch_calls:
            validate_call(interface, member, args, access)
        checked = {(i, m) for i, m, _, _ in app.dispatch_calls}
        self.assertTrue({('IMathUtility','CreatePoint'), ('IModelDoc2','FeatureByPositionReverse'),
                         ('IModelDoc2','AddDimension2'), ('IFeatureManager','FeatureExtrusion3'),
                         ('IFeatureManager','FeatureRevolve2'),
                         ('IFeatureManager','FeatureFillet3'), ('IModelDocExtension','SaveAs'),
                         ('ICustomPropertyManager','Add3')}.issubset(checked))

    def test_cut_variant_has_27_arguments_in_both_frontends(self):
        design = json.loads(json.dumps(self.scope['DESIGNS'][0]))
        design['ops'][1]['op'] = 'cut'
        scope, artifacts = runtime({'recipes': [{'id': 'Cut', 'scripted': True, 'variants': {'a': {'ops': design['ops']}}}]})
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn(('IFeatureManager', 'FeatureCut4'), validate_vba_dispatch(macro))
        app = sw.Application()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
            rows = scope['run'](app, folder)
        self.assertEqual(rows[0]['status'], 'ok', rows)
        calls = [c for c in app.dispatch_calls if c[1] == 'FeatureCut4']
        self.assertEqual(len(calls), 1)
        self.assertEqual(len(calls[0][2]), 27)

    def test_python_errors_identify_the_failing_api_step(self):
        self.scope['DESIGNS'] = self.scope['DESIGNS'][:1]
        for cls, method in ((sw.SketchManager, 'CreateCornerRectangle'), (sw.Document, 'AddDimension2'),
                            (sw.FeatureManager, 'FeatureExtrusion3'), (sw.MathUtility, 'CreatePoint')):
            app = sw.Application()
            with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
                with patch.object(cls, method, side_effect=RuntimeError('field failure')):
                    rows = self.scope['run'](app, folder)
            self.assertEqual(rows[0]['status'], 'failed')
            self.assertIn('P01a: ' + method, rows[0]['error'])
            self.assertIn('field failure', rows[0]['error'])

    def test_vba_calls_and_diagnostics_are_checked_independently(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        checked = validate_vba_dispatch(macro)
        self.assertIn(('IFeatureManager','FeatureExtrusion3'), checked)
        self.assertIn('Private stepLabel As String', macro)
        self.assertIn('message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription', macro)
        self.assertNotIn('active.GetFeature', macro)
        self.assertIn('coordinates(2) As Double', macro)
        self.assertIn('CreatePoint(coordinates)', macro)
        self.assertRegex(macro, r'stepLabel = currentIdentity & ": GetBodies2"\n\d+ +bodies = PartDocument\(doc\).GetBodies2')
        self.assertRegex(macro, r'stepLabel = currentIdentity & ": AddComponent5"\n\d+ +Set component = AssemblyDocument\(doc\).AddComponent5')
        for previous, line in zip(macro.splitlines(), macro.splitlines()[1:]):
            if re.search(r'\b(?:doc|app)\.\w+', line) and not line.lstrip().startswith("'"):
                # All actual API statements are numbered; declaration/step lines aren't calls.
                if 'stepLabel =' not in line:
                    self.assertRegex(line, r'^\d+ ')
        with self.assertRaisesRegex(AssertionError, 'unknown API'):
            validate_vba_dispatch(macro.replace('doc.FeatureManager.FeatureExtrusion3', 'doc.SketchManager.FeatureExtrusion3'))
        with self.assertRaisesRegex(AssertionError, 'wrong arity'):
            validate_vba_dispatch(macro.replace('doc.AddDimension2(x, y, z)', 'doc.AddDimension2(x, y)'))


if __name__ == '__main__':
    unittest.main()


class VbaReservedWordTests(unittest.TestCase):
    def test_generated_macro_uses_no_vba_word_as_an_identifier(self):
        from importlib import util
        spec = util.spec_from_file_location('emit_sw_reserved', Path(__file__).resolve().parents[1] / 'gen/emit_solidworks.py')
        emitter = util.module_from_spec(spec); spec.loader.exec_module(emitter)
        macro = (Path(__file__).resolve().parents[1] / 'dist/solidworks/FixtureBuilder.bas').read_text()
        self.assertEqual(emitter.vba_reserved_identifiers(macro), [])
        # The check itself catches the 11-20 field failure and leaves members and strings alone.
        self.assertEqual(emitter.vba_reserved_identifiers('Sub Geom()\n    Dim close As Variant, normal As Variant\nEnd Sub\n'), ['close'])
        self.assertEqual(emitter.rename_vba_reserved('    x = doc.Name & "close" \' step\n    step = 1'),
                         '    x = doc.Name & "close" \' step\n    stepLabel = 1')
        self.assertEqual(emitter.vba_reserved_identifiers('Sub A()\n12  step = "x"\nEnd Sub\n'), ['step'])
        # 11-20: LibreOffice's VBA-compat compiler rejects `Dim binary` (Binary is an Open/Option keyword).
        self.assertEqual(emitter.vba_reserved_identifiers('Sub A()\n    Dim binary As Object\nEnd Sub\n'), ['binary'])
        self.assertEqual(emitter.vba_reserved_identifiers('Sub A()\n    Open p For Append As #1\nEnd Sub\n'), [])


class SwRevolveResultsTests(unittest.TestCase):
    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = runtime(source_spec())

    def test_third_recipe_failure_is_logged_and_checkpointed_before_close(self):
        scope = self.scope
        scope['DESIGNS'] = scope['DESIGNS'][:4]
        app = sw.Application('31.5.0')
        sw.prepare_topology(scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            folder = Path(output) / 'SolidWorks-2023-5-0'
            original_new = app.NewDocument
            original_close = app.CloseDoc
            original_revolve = sw.FeatureManager.FeatureRevolve2
            original_write = scope['write_results']
            def write_results(run_folder, results):
                if results and results[-1]['id'] == 'P02a' and results[-1]['status'] == 'failed':
                    self.assertTrue((run_folder / 'FixtureBuilder.log').is_file())
                return original_write(run_folder, results)
            scope['write_results'] = write_results
            checkpoints = []
            closes = []
            def new_document(*args):
                # Observe durable progress before any work on the next recipe.
                checkpoints.append(json.loads((folder / 'results.json').read_text()))
                return original_new(*args)
            def close_document(*args):
                rows = json.loads((folder / 'results.json').read_text())
                closes.append(rows)
                if scope['current_identity'] == 'P02a':
                    self.assertEqual([r['status'] for r in rows], ['ok', 'ok', 'failed'])
                    entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
                    self.assertEqual(entries[0]['recipe'], 'P02a')
                    self.assertIn('FeatureRevolve2', entries[0]['step'])
                    self.assertGreater(entries[0]['Erl'], 0)
                    self.assertEqual(entries[0]['Err.Number'], -42)
                    self.assertEqual(entries[0]['Err.Description'], 'injected revolve failure')
                    self.assertTrue(entries[0]['time'])
                return original_close(*args)
            def revolve(manager, *args):
                if scope['current_identity'] == 'P02a':
                    error = RuntimeError('injected revolve failure')
                    error.hresult = -42
                    raise error
                return original_revolve(manager, *args)
            with patch.object(app, 'NewDocument', side_effect=new_document), \
                 patch.object(app, 'CloseDoc', side_effect=close_document), \
                 patch.object(sw.FeatureManager, 'FeatureRevolve2', revolve):
                rows = scope['run'](app, output)
            self.assertEqual(checkpoints[0], [])
            self.assertEqual([r['status'] for r in checkpoints[1]], ['ok'])
            self.assertEqual([r['status'] for r in checkpoints[3]], ['ok', 'ok', 'failed'])
            self.assertEqual([r['status'] for r in rows], ['ok', 'ok', 'failed', 'ok'])
            self.assertEqual(len(closes), 4)
            self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)

    def test_revolve_signature_axis_marks_and_radians(self):
        import math
        from builders.mock.solidworks_signatures import REVOLVE_PARAMETERS
        self.assertEqual(len(REVOLVE_PARAMETERS), 20)
        self.assertEqual(REVOLVE_PARAMETERS[8:10], ('Dir1Angle', 'Dir2Angle'))
        scope = self.scope
        scope['DESIGNS'] = scope['DESIGNS'][2:4]
        app = sw.Application()
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = scope['run'](app, output)
        self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
        calls = [args for owner, member, args, access in app.dispatch_calls if member == 'FeatureRevolve2']
        self.assertEqual(len(calls), 2)
        for args, angle in zip(calls, (2 * math.pi, 1.5 * math.pi)):
            validate_call('IFeatureManager', 'FeatureRevolve2', args)
            self.assertAlmostEqual(args[8], angle)
            with self.assertRaises(AssertionError):
                app.currentdoc.FeatureManager.FeatureRevolve2(*args[:18])
            app.currentdoc.ClearSelection2(True)
            with self.assertRaisesRegex(AssertionError, 'profile sketch'):
                app.currentdoc.FeatureManager.FeatureRevolve2(*args)
            sw.Feature(app, 'Sketch').Select2(False, 0)
            sw.Feature(app, 'RefAxis').Select2(True, 0)
            with self.assertRaisesRegex(AssertionError, 'revolution axis'):
                app.currentdoc.FeatureManager.FeatureRevolve2(*args)
            sw.Feature(app, 'RefAxis').Select2(True, 16)
            self.assertIsNotNone(app.currentdoc.FeatureManager.FeatureRevolve2(*args))
        self.assertNotIn(('EditSketch',), app.calls)
        self.assertIn(('Select2', 'RefAxis', True, 16), app.calls)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('axis1.Select2(True, 16)', macro)
        self.assertNotIn('doc.EditSketch', macro)

    def test_vba_checkpoints_log_order_and_handler_resume(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)
        body = macro.split('Private Sub RunDesign(', 1)[1].split('End Sub', 1)[0]
        failure = body.split('Failed:', 1)[1].split('Finished:', 1)[0]
        self.assertLess(failure.index('AppendLog '), failure.index('Resume Finished'))
        self.assertNotIn('On Error Resume Next', body)
        self.assertRegex(failure, r'\n    failureLine = Erl:')
        self.assertLess(body.index('GoSub PersistRow'), body.index('app.CloseDoc'))
        self.assertIn('"[" & resultRows & "]"', body)
        self.assertIn('Err.Number=', macro)
        self.assertIn('Err.Description=', macro)
        self.assertIn('On Error GoTo ReportFailed', body)
        self.assertEqual(macro.count('MsgBox '), 1)
        self.assertNotIn('InputBox(', macro)
        # Reporting helpers preserve the failing CAD step instead of overwriting it.
        helper = macro.split('Private Sub AppendLog(', 1)[1].split('End Sub', 1)[0]
        self.assertNotIn('stepLabel =', helper)

    def test_cleanup_failure_is_logged_checkpointed_and_next_recipe_runs(self):
        scope = self.scope
        scope['DESIGNS'] = scope['DESIGNS'][:2]
        app = sw.Application('31.5.0')
        original_close = app.CloseDoc
        closed = []
        def close_document(title):
            closed.append(title)
            if len(closed) == 1:
                raise RuntimeError('injected close failure')
            return original_close(title)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            with patch.object(app, 'CloseDoc', side_effect=close_document):
                rows = scope['run'](app, output)
            folder = Path(output) / 'SolidWorks-2023-5-0'
            self.assertEqual([r['status'] for r in rows], ['failed', 'ok'])
            self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
            entry = json.loads((folder / 'FixtureBuilder.log').read_text().splitlines()[0])
            self.assertIn('CloseDoc', entry['step'])
            self.assertEqual(entry['Err.Description'], 'injected close failure')
            self.assertEqual(len(closed), 2)
