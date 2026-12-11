"""Dispatch contracts and regressions from Makers 2026 SP4 field evidence."""
from builders.gen.emit_solidworks import BUILDER_VERSION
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
from builders.tests.test_solidworks import runtime, source_spec, lint_vba, GeneratedSolidWorksTests


# These are interfaces, not the emitter's helper names. Document dispatch exposes
# ModelDoc2 plus PartDoc/AssemblyDoc, depending on the document in use.
RECEIVERS = {
    'app.GetMathUtility()': ('IMathUtility',),
    'PartDocument(doc)': ('IPartDoc',), 'PartDocument(model)': ('IPartDoc',), 'AssemblyDocument(doc)': ('IAssemblyDoc',),
    'topology': ('IEntity',), 'sketchSegment': ('ISketchSegment',),
    'doc.SketchManager.ActiveSketch': ('ISketch',),
    'doc.SketchManager': ('ISketchManager',), 'doc.FeatureManager': ('IFeatureManager',),
    'doc.Extension': ('IModelDocExtension',), 'doc.SelectionManager': ('ISelectionMgr',),
    'app': ('ISldWorks',), 'doc': ('IModelDoc2',),
    'bossFeature': ('IFeature',), 'feature': ('IFeature', 'IComponent2'), 'active': ('IModelDoc2',),
    'segment': ('ISketchSegment',), 'display': ('IDisplayDimension',),
    'value': ('IDimension',), 'data': ('ISelectData',),
    'manager': ('ICustomPropertyManager',), 'body': ('IBody2',), 'massProperty': ('IMassProperty2',),
    'entity': ('IFace2', 'IEdge', 'IEntity', 'ISilhouetteEdge'), 'curve': ('ICurve',),
    'vertex': ('IVertex', 'IEntity'), 'edge': ('IEdge', 'IEntity'), 'face': ('IFace2', 'IEntity'),
    'component': ('IComponent2',), 'model': ('IModelDoc2',), 'dragOperator': ('IDragOperator',),
    'support': ('IPartDoc', 'IFace2', 'IComponent2'), 'point': ('IMathPoint',),
    'axis1': ('IFeature',), 'axis2': ('IFeature',),
    # Round 4 (sheet metal and expect.json checks).
    'sheetData': ('ISheetMetalFeatureData',), 'flangeData': ('IEdgeFlangeFeatureData',),
    'allowance': ('ICustomBendAllowance',), 'profileFeature': ('IFeature',),
    'profileSketch': ('ISketch',), 'sketchFeature': ('IFeature',), 'profileLine': ('ISketchLine',),
    'startPoint': ('ISketchPoint',), 'endPoint': ('ISketchPoint',),
    'FoldedFlatPattern': ('IFeature',), 'BreakCornerFeature': ('IFeature',),
    'VariableFilletDocumented': ('IFeature',),
    # Round 5.
    'baseData': ('IBaseFlangeFeatureData',), 'cornerData': ('ICornerReliefFeatureData',),
    'cornerItem': ('ISMCornerReliefData',), 'filletData': ('ISimpleFilletFeatureData2',), 'varFilletData': ('IVariableFilletFeatureData2',),
    # Round 6.
    'configManager': ('IConfigurationManager',), 'config': ('IConfiguration',), 'surface': ('ISurface',),
    'AssemblyDocument(model)': ('IAssemblyDoc',),
    # Round 7 (drawing).
    'view': ('IView',), 'activeView': ('IView',), 'created': ('IView',), 'source': ('IView',),
    'drawingInterface': ('IDrawingDoc',), 'sheetObject': ('ISheet',),
    # Round 25: the feature data of a mirror-components feature (MirrorDefine).
    'mirrorData': ('IMirrorComponentFeatureData',),
    'equations': ('IEquationMgr',), 'baseFlangeData': ('IBaseFlangeFeatureData',), 'filletItem': ('IVertex',), 'lastDimension': ('IDimension',), 'widthDimension': ('IDimension',), 'sheet': ('IFeature',), 'dimensionValue': ('IDimension',),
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


class ApiContractTests(GeneratedSolidWorksTests):
    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = self.fresh_runtime()

    def test_every_documented_signature_rejects_wrong_interface_and_arity(self):
        values = dict(B=False, I=0, D=0.0, S='', O=None,
                      A=sw.Variant(8197, (0.0,)), L=sw.Variant(16387, 0), R=sw.Variant(16389, 0.0),
                      Y=sw.Variant(16395, False), T=sw.Variant(16392, ''))
        for interface, members in METHODS.items():
            for name, signature in members.items():
                args = tuple(values[t] for t in signature)
                validate_call(interface, name, args)
                for broken in (args + (None,), args[:-1] if args else (None,)):
                    with self.subTest(interface=interface, method=name), self.assertRaises(AssertionError):
                        validate_call(interface, name, broken)
                with self.assertRaises(AssertionError): validate_call('INotAnInterface', name, args)
        self.assertEqual(len(METHODS['IFeatureManager']['FeatureExtrusion3']), 23)
        self.assertEqual(len(METHODS['IFeatureManager']['FeatureCut4']), 27)
        self.assertEqual(len(METHODS['IModelDocExtension']['SaveAs']), 6)
        self.assertEqual(len(METHODS['IAssemblyDoc']['AddMate5']), 15)

    def test_creation_bypasses_inference_on_every_revision_and_preserves_geometry(self):
        ids = {'P02a', 'P02b', 'P07a', 'P07b', 'P10a', 'P10b', 'D04a'}
        self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] in ids]
        geometry = []
        original = {name: getattr(sw.SketchManager, name) for name in ('CreateCornerRectangle', 'CreateLine')}
        for major in (32, 33, 34):
            app = sw.Application('%d.4.0' % major)
            sw.prepare_topology(self.scope, app)
            observed_modes = []
            def guarded(name):
                def create(manager, *args):
                    in_2d_recipe_sketch = '"kind": "sketch"' in self.scope['api_inputs']
                    if in_2d_recipe_sketch:
                        observed_modes.append(manager.AddToDB)
                    # Model the suspected UI/inference hazard, not a claimed SW emulator.
                    if in_2d_recipe_sketch and not manager.AddToDB:
                        return None
                    return original[name](manager, *args)
                return create
            with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as folder:
                with patch.object(sw.SketchManager, 'CreateCornerRectangle', guarded('CreateCornerRectangle')), \
                     patch.object(sw.SketchManager, 'CreateLine', guarded('CreateLine')):
                    rows = self.scope['run'](app, folder)
            self.assertEqual({r['id'] for r in rows}, ids)
            self.assertTrue(all(r['status'] == 'ok' for r in rows), rows)
            self.assertFalse(app.currentdoc.SketchManager.AddToDB)
            modes = [args[0] for owner, member, args, access in app.dispatch_calls
                     if owner == 'ISketchManager' and member == 'AddToDB' and access == 'put']
            # AddToDB is set on every revision (SolidWorks 2023, revision 31, failed the same way).
            self.assertTrue(modes)
            self.assertTrue(observed_modes and all(observed_modes))
            geometry.append([c for c in app.calls if c[0] in original])
        self.assertEqual(geometry[0], geometry[1])
        self.assertEqual(geometry[0], geometry[2])
        rectangles = [c[1:] for c in geometry[2] if c[0] == 'CreateCornerRectangle']
        # XZ is the Top plane: sketch x = X, sketch y = -Z (metres).
        self.assertIn((.02, 0., 0., .03, -.04, 0.), rectangles)
        self.assertIn((0., 0., 0., .06, .04, 0.), rectangles)
        for call in geometry[2]:
            self.assertNotEqual(call[1:4], call[4:7])

    def test_topology_fallback_on_every_revision_preserves_marks_append_and_unique_resolution(self):
        for major in (32, 33, 34):
            self.scope['sw_major'] = major
            app = sw.Application('%d.4.0' % major)
            doc = sw.Document(app)
            for cls in (sw.Face, sw.Edge):
                sentinel = object()
                app.selections = [(sentinel, 16)]
                entity = cls(app)
                with patch.object(cls, 'Select4', return_value=False):
                    self.scope['select'](doc, entity, True, 4)
                    self.assertIs(app.selections[0][0], sentinel)
                    self.assertEqual(app.selections[-1][1], 4)
                    self.assertEqual(app.selections[-1][0].point, entity.point)
                    self.scope['select'](doc, entity, False, 1)
                    self.assertEqual(len(app.selections), 1)
                    self.assertEqual(app.selections[0][1], 1)
                with patch.object(cls, 'Select4', return_value=False), \
                     patch.object(sw.Extension, 'MultiSelect2', return_value=0):
                    with self.assertRaisesRegex(RuntimeError, 'entity selection failed'):
                        self.scope['select'](doc, entity)
            self.assertTrue(any(c[0] == 'MultiSelect2' for c in app.calls))
        app.bodies = [sw.Body(faces=[sw.Face(app), sw.Face(app)])]
        with self.assertRaisesRegex(RuntimeError, 'matched 2 entities'):
            self.scope['resolve'](doc, {'face': {'contains': [0, 0, 0], 'normal': '+Z'}})

    def test_2026_creation_failure_restores_mode_and_logs_inputs(self):
        self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] in ('P02a', 'P03a')]
        app = sw.Application('34.4.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            with patch.object(sw.SketchManager, 'CreateCornerRectangle', return_value=None):
                rows = self.scope['run'](app, output)
            entries = [json.loads(line) for line in (Path(output)/f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'/'FixtureBuilder.log').read_text().splitlines()]
        self.assertTrue(all(r['status'] == 'failed' for r in rows))
        self.assertFalse(app.currentdoc.SketchManager.AddToDB)
        error = rows[0]['error']
        for value in ('CreateCornerRectangle', 'XZ', 'p1', 'p2', '0.02', '0.03', '0.04'):
            self.assertIn(value, error)
        self.assertEqual(entries[0]['builder'], f'{BUILDER_VERSION}')
        # Restoration also covers exceptions, and preserves a pre-existing True setting.
        self.scope['sw_major'] = 34
        manager = app.currentdoc.SketchManager
        manager.AddToDB = True
        with patch.object(sw.SketchManager, 'CreateLine', side_effect=RuntimeError('injected creation failure')):
            with self.assertRaisesRegex(RuntimeError, 'injected creation failure'):
                self.scope['create_entity'](manager, 'CreateLine', 0., 0., 0., .03, 0., 0.)
        self.assertTrue(manager.AddToDB)
        self.assertIn('CreateLine', self.scope['step'])

    def test_2026_field_selection_cluster_completes_with_document_fallback(self):
        # Keep dependencies and successful controls in the batch. The full mock
        # is still not a geometry/kernel or active-document certification.
        ids = {'P04' + v for v in 'abcde'} | {'P05' + v for v in 'abcd'} | {
            'P06a', 'P06b', 'P09a', 'P09b', 'A05a', 'A05b'}
        app = sw.Application('34.4.0')
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            with patch.object(sw.Face, 'Select4', return_value=False), \
                 patch.object(sw.Edge, 'Select4', return_value=False):
                rows = self.scope['run'](app, output)
        by_id = {r['id']: r for r in rows}
        self.assertTrue(all(by_id[i]['status'] == 'ok' for i in ids),
                        [by_id[i] for i in sorted(ids)])
        # P04f, P04g and P04h moved to scripted feature suppression; A27a/b add two scripted designs.
        self.assertEqual(sum(r['status'] == 'ok' for r in rows), 189)
        calls = [c for c in app.calls if c[0] == 'MultiSelect2']
        self.assertGreaterEqual(len(calls), len(ids))
        self.assertIn(('MultiSelect2', 1, True, 1), calls)  # appended mate entity
        self.assertIn(('MultiSelect2', 1, False, 0), calls)  # face sketch support

    def test_mitigation_summaries_persist_for_ok_and_failed_recipes_on_every_revision(self):
        for major in (32, 33, 34):
            with self.subTest(major=major):
                self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] in ('P02a', 'P02b')]
                app = sw.Application('%d.4.0' % major)
                sw.prepare_topology(self.scope, app)
                original_save = self.scope['save']
                def save(doc, path):
                    if self.scope['current_identity'] == 'P02b':
                        raise RuntimeError('injected save failure after mitigation')
                    return original_save(doc, path)
                with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
                    with patch.dict(self.scope, save=save):
                        rows = self.scope['run'](app, output)
                    folder = Path(output) / f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'
                    self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
                    entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
                self.assertEqual([r['status'] for r in rows], ['ok', 'failed'])
                summaries = [e for e in entries if e['Err.Description'].startswith('mitigations: ')]
                self.assertEqual([e['recipe'] for e in summaries], ['P02a', 'P02b'])
                for row, entry in zip(rows, summaries):
                    # Each revolve profile has one rectangle from two local points.
                    self.assertEqual(row['mitigations'], {
                        'arraydata-copy-always': {'count': 2}, 'addtodb-always': {'count': 1}})
                    self.assertIn('arraydata-copy-always=2', entry['Err.Description'])
                    self.assertIn('addtodb-always=1', entry['Err.Description'])

    def test_selection_fallback_counts_primary_failure_and_outcome_per_recipe(self):
        designs = [d for d in self.scope['DESIGNS'] if d['id'] in ('P04a', 'P04b')]
        for primary in ('ok', 'false', 'exception'):
            for fallback in ('ok', 'false', 'exception'):
                with self.subTest(primary=primary, fallback=fallback):
                    self.scope['DESIGNS'] = designs
                    app = sw.Application('34.4.0')
                    sw.prepare_topology(self.scope, app)
                    original_select = sw.Edge.Select4
                    original_multi = sw.Extension.MultiSelect2
                    order = []
                    def select(entity, *args):
                        order.append('primary')
                        if primary == 'exception':
                            raise RuntimeError('primary selection exception')
                        return original_select(entity, *args) if primary == 'ok' else False
                    def multi(extension, *args):
                        order.append('fallback')
                        if fallback == 'exception':
                            raise RuntimeError('fallback selection exception')
                        return original_multi(extension, *args) if fallback == 'ok' else 0
                    with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
                        with patch.object(sw.Edge, 'Select4', select), patch.object(sw.Extension, 'MultiSelect2', multi):
                            rows = self.scope['run'](app, output)
                        folder = Path(output) / f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'
                        self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
                        entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
                    summaries = [e for e in entries if e['Err.Description'].startswith('mitigations: ')]
                    self.assertEqual(len(summaries), 2)
                    if primary == 'ok':
                        self.assertNotIn('fallback', order)
                    else:
                        self.assertEqual(order, ['primary', 'fallback'] * 2)
                    for row, entry in zip(rows, summaries):
                        self.assertEqual(row['status'], 'ok' if primary == 'ok' or fallback == 'ok' else 'failed')
                        counts = row['mitigations'].get('select4->multiselect2')
                        if primary == 'ok':
                            self.assertIsNone(counts)
                            self.assertNotIn('select4->multiselect2', entry['Err.Description'])
                        else:
                            self.assertEqual(counts, {'count': 1, 'primary_failed': 1,
                                                      'fallback_ok': int(fallback == 'ok')})
                            self.assertIn('select4->multiselect2=1,primary-failed=1,fallback-ok=%d' % (fallback == 'ok'),
                                          entry['Err.Description'])

    def test_vba_records_mitigations_on_completion_and_in_every_checkpoint(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro.split('Private Sub RunDesign(', 1)[1].split('End Sub', 1)[0]
        self.assertEqual(body.count('MitigationText()'), 1)
        self.assertIn('AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()', body)
        self.assertLess(body.index('app.CloseDoc'), body.index('MitigationText()'))
        self.assertIn('""mitigations"":" & MitigationJson()', body)
        self.assertIn('Set mitigations = CreateObject("Scripting.Dictionary")', body)
        pick = macro.split('Private Sub Pick(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(pick.index('TryTopologySelect('), pick.index('RecordMitigation "select4->multiselect2", True'))
        self.assertLess(pick.index('RecordMitigation "select4->multiselect2", True'), pick.index('MultiSelect2('))
        self.assertLess(pick.index('MultiSelect2('), pick.index('fallbackSuccesses("select4->multiselect2")'))
        for name in ('arraydata-copy-always', 'addtodb-always'):
            self.assertIn('RecordMitigation "' + name + '"', macro)
        for helper in ('RecordMitigation', 'MitigationText', 'MitigationJson'):
            body = macro.split(('Private Sub ' if helper == 'RecordMitigation' else 'Private Function ') + helper + '(', 1)[1].split('End ', 1)[0]
            self.assertNotIn('stepLabel =', body)

    def test_vba_owns_arrays_and_guards_creation_and_selection_on_every_revision(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        local = macro.split('Private Function LocalPoint(', 1)[1].split('End Function', 1)[0]
        self.assertNotIn('swMajor', local)
        self.assertIn('RecordMitigation "arraydata-copy-always"', local)
        self.assertIn('LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)', local)
        self.assertIn('CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))', macro)
        self.assertNotIn('LocalPoint = point.ArrayData', local)  # no legacy branch
        for helper in ('BeginEntity', 'EndEntity'):
            body = macro.split('Private Sub ' + helper + '(', 1)[1].split('End Sub', 1)[0]
            self.assertNotIn('stepLabel =', body)
        begin = macro.split('Private Sub BeginEntity(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('doc.SketchManager.AddToDB = True', begin)
        self.assertNotIn('swMajor', begin)
        self.assertNotIn('If swMajor < 34 Then Exit Sub', macro)
        self.assertNotIn('If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"', macro)
        self.assertNotIn('swMajor >= 34', macro)
        self.assertNotIn('swMajor < 34', macro)
        self.assertIn('doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1', macro)
        self.assertIn('builder=" & BUILDER_VERSION', macro)
        self.assertRegex(macro, r'stepLabel = currentIdentity & ": \w+ ActiveSketch" & " " & apiInputs')       # round 22: the label names its procedure
        ids = {'P02a', 'P02b', 'P07a', 'P07b', 'P10a', 'P10b', 'D04a'}
        for i, design in enumerate(self.scope['DESIGNS']):
            if design['id'] not in ids:
                continue
            body = macro.split('Private Sub Build%d()' % i, 1)[1].split('End Sub', 1)[0]
            self.assertIn('inputs(mm)=', body)
            self.assertIn('coordinates(m)=', body)
            self.assertIn('BeginEntity', body)
            self.assertIn('EndEntity', body)
        lint_vba(macro)
        self.assertIn(('IModelDocExtension', 'MultiSelect2'), validate_vba_dispatch(macro))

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
            self.assertRegex(rows[0]['error'], r'P01a: \w+ ' + method)       # round 22: the label names the procedure it was set in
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
        self.assertRegex(macro, r'stepLabel = currentIdentity & ": \w+ GetBodies2"\n +BudgetCheck\n\d+ +bodies = PartDocument\(doc\).GetBodies2')
        self.assertRegex(macro, r'stepLabel = currentIdentity & ": \w+ AddComponent5"\n +BudgetCheck\n\d+ +Set component = AssemblyDocument\(doc\).AddComponent5')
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
        emitter = util.module_from_spec(spec)
        # Loaded by path, the emitter falls back to `import version_guard`: that module's folder must be importable whatever test ran first.
        with patch.object(sys, 'path', [str(Path(__file__).resolve().parents[1] / 'gen')] + sys.path):
            spec.loader.exec_module(emitter)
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


class SwRevolveResultsTests(GeneratedSolidWorksTests):
    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = self.fresh_runtime()

    def test_third_recipe_failure_is_logged_and_checkpointed_before_close(self):
        scope = self.scope
        scope['DESIGNS'] = scope['DESIGNS'][:4]
        app = sw.Application('31.5.0')
        sw.prepare_topology(scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            folder = Path(output) / f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'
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
                if scope['current_identity'] == 'preflight':          # the preflight's throw-away part is not a recipe
                    return original_new(*args)
                # Observe durable progress before any work on the next recipe.
                checkpoints.append(json.loads((folder / 'results.json').read_text()))
                return original_new(*args)
            def close_document(*args):
                if scope['current_identity'] == 'preflight':
                    return original_close(*args)
                rows = json.loads((folder / 'results.json').read_text())
                closes.append(rows)
                if scope['current_identity'] == 'P02a':
                    self.assertEqual([r['status'] for r in rows], ['ok', 'ok', 'failed'])
                    entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
                    entries = [entry for entry in entries if entry['Err.Number']]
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
        sw.prepare_topology(scope, app)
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
        # Only the edge flange edits a sketch (its profile, per the API Help example).
        flange = macro.split('Private Function FlangeProfile(', 1)[1].split('End Function', 1)[0]
        self.assertIn('doc.EditSketch', flange)
        self.assertNotIn('doc.EditSketch', macro.replace(flange, ''))

    def test_vba_checkpoints_log_order_and_handler_resume(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)
        body = macro.split('Private Sub RunDesign(', 1)[1].split('End Sub', 1)[0]
        failure = body.split('Failed:', 1)[1].split('Finished:', 1)[0]
        self.assertLess(failure.index('AppendLog '), failure.index('Resume Finished'))
        self.assertNotIn('On Error Resume Next', body)
        self.assertRegex(failure, r'\n    failureLine = Erl:')
        # Round 6 closes the build document earlier to read a saved assembly back; the cleanup close is after PersistRow.
        self.assertLess(body.index('GoSub PersistRow'), body.index('app.CloseDoc', body.index('Finished:')))
        self.assertIn('"[" & resultRows & "]"', body)
        self.assertIn('Err.Number=', macro)
        self.assertIn('Err.Description=', macro)
        self.assertIn('On Error GoTo ReportFailed', body)
        self.assertEqual(macro.count('MsgBox '), 2)  # the error box and the finish box, both at the end of main, both skipped when unattended
        # 2026.12.02.1: the one other question is ChoosePart's ("Run in parts?", then which part): never asked when the launcher or FIXTURE_UNATTENDED decided.
        self.assertEqual(macro.count('InputBox('), 1)
        # Reporting helpers preserve the failing CAD step instead of overwriting it.
        helper = macro.split('Private Sub AppendLog(', 1)[1].split('End Sub', 1)[0]
        self.assertNotIn('stepLabel =', helper)

    def test_cleanup_failure_is_logged_checkpointed_and_next_recipe_runs(self):
        scope = self.scope
        scope['DESIGNS'] = scope['DESIGNS'][:2]
        app = sw.Application('31.5.0')
        sw.prepare_topology(scope, app)
        original_close = app.CloseDoc
        closed = []
        def close_document(title):
            if scope['current_identity'] == 'preflight':          # the preflight's throw-away part is not a recipe's document
                return original_close(title)
            closed.append(title)
            if len(closed) == 1:
                raise RuntimeError('injected close failure')
            return original_close(title)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            with patch.object(app, 'CloseDoc', side_effect=close_document):
                rows = scope['run'](app, output)
            folder = Path(output) / f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'
            self.assertEqual([r['status'] for r in rows], ['failed', 'ok'])
            self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
            entry = next(e for e in map(json.loads, (folder / 'FixtureBuilder.log').read_text().splitlines()) if e['Err.Number'] or 'CloseDoc' in e['step'])
            self.assertIn('CloseDoc', entry['step'])
            self.assertEqual(entry['Err.Description'], 'injected close failure')
            self.assertEqual(len(closed), 2)


class Sw2026Round3Tests(GeneratedSolidWorksTests):
    """Round-2 field run (revision 34.4.0): every transformed sketch point was (0,0,0)."""
    SKETCH_IDS = ('P02a', 'P07a', 'P10a', 'D04a', 'P11a', 'P13a')
    CREATE = ('CreateCornerRectangle', 'CreateLine', 'Create3PointArc', 'CreateCircleByRadius')

    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = self.fresh_runtime()
        self.designs = list(self.scope['DESIGNS'])

    def build(self, ids, revision='34.4.0', **flags):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] in ids]
        # Round 11: P04d/e have probe candidates; these round-3 tests are about the first (legacy) route alone.
        original = self.scope['probe_candidates']
        self.scope['probe_candidates'] = lambda design: [] if any(o['kind'] == 'fillet_variable' for o in design['ops']) else original(design)
        self.addCleanup(self.scope.__setitem__, 'probe_candidates', original)
        app = sw.Application(revision)
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = self.scope['run'](app, output)
            folder = Path(output) / f'FixtureBuilder-SolidWorks-{BUILDER_VERSION}'
            self.assertEqual(json.loads((folder / 'results.json').read_text()), rows)
            entries = [json.loads(line) for line in (folder / 'FixtureBuilder.log').read_text().splitlines()]
        geometry = [c for c in app.calls if c[0] in self.CREATE]
        return {r['id']: r for r in rows}, geometry, entries

    def test_zero_math_points_use_the_transform_matrix(self):
        _, reference, _ = self.build(self.SKETCH_IDS)
        rows, geometry, entries = self.build(self.SKETCH_IDS, zero_math_points=True)
        self.assertTrue(all(r['status'] == 'ok' for r in rows.values()), rows)
        self.assertEqual(geometry, reference)  # the field's zero coordinates are gone
        self.assertIn(('CreateCornerRectangle', .02, 0., 0., .03, -.04, 0.), geometry)  # Top: y = -Z
        self.assertIn(('CreateCornerRectangle', 0., 0., 0., .06, .04, 0.), geometry)
        # Two non-zero corners each; P07's first corner is the model origin.
        self.assertEqual(rows['P02a']['mitigations']['localpoint-zero-detected'], {'count': 2})
        self.assertEqual(rows['P02a']['mitigations']['localpoint-matrix'], {'count': 2})
        self.assertEqual(rows['P07a']['mitigations']['localpoint-matrix'], {'count': 1})
        self.assertNotIn('localpoint-planemap', rows['P02a']['mitigations'])
        # Points at their (offset) sketch plane's origin are genuinely (0,0,0).
        for identity in ('P11a', 'P13a'):
            self.assertNotIn('localpoint-zero-detected', rows[identity]['mitigations'])
        summary = next(e for e in entries if e['recipe'] == 'P02a' and e['step'] == 'recipe complete')
        self.assertIn('localpoint-zero-detected=2', summary['Err.Description'])
        self.assertIn('localpoint-matrix=2', summary['Err.Description'])
        notes = [e['Err.Description'] for e in entries if e['recipe'] == 'P02a' and e['step'] == 'LocalPoint']
        self.assertEqual(len(notes), 2)
        self.assertTrue(notes[0].startswith('localpoint-matrix model(m)=0.02,0,0 plane=XZ matrix=1,0,0,0,0,1,0,-1,0'), notes[0])
        self.assertNotIn('matrix=', notes[1])  # the raw matrix is logged once per recipe

    def test_unusable_matrix_falls_back_to_the_default_plane_map(self):
        _, reference, _ = self.build(self.SKETCH_IDS)
        rows, geometry, entries = self.build(self.SKETCH_IDS, zero_math_points=True, zero_transform_matrix=True)
        self.assertTrue(all(r['status'] == 'ok' for r in rows.values()), rows)
        self.assertEqual(geometry, reference)
        self.assertEqual(rows['P02a']['mitigations']['localpoint-planemap'], {'count': 2})
        self.assertNotIn('localpoint-matrix', rows['P02a']['mitigations'])
        # D04a: six XZ lines, twelve endpoints, two of them at the model origin.
        self.assertEqual(rows['D04a']['mitigations']['localpoint-planemap'], {'count': 10})
        notes = [e['Err.Description'] for e in entries if e['step'] == 'LocalPoint']
        self.assertTrue(all(n.startswith('localpoint-planemap ') for n in notes), notes)
        self.assertIn('matrix=0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0', notes[0])

    def test_plane_map_matches_solidworks_default_plane_axes(self):
        plane_map = self.scope['plane_map']
        for plane in ('XY', 'XZ', 'YZ'):
            matrix = sw.model_to_sketch_values(plane)
            for point in ((.01, .02, .03), (-.04, .005, .07)):
                local = self.scope['matrix_point'](matrix, point)
                self.assertEqual(plane_map(plane, point)[:2], local[:2])
        self.assertEqual(plane_map('XZ', (.02, 0, .04)), (.02, -.04, 0.))
        self.assertEqual(plane_map('YZ', (0, .01, .04)), (-.04, .01, 0.))
        self.assertTrue(self.scope['matrix_usable'](sw.model_to_sketch_values(('XY', .03))))
        for broken in ((0.,) * 16, (1., 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0.), (2., 0, 0) * 5 + (1.,), None, (1., 0)):
            self.assertFalse(self.scope['matrix_usable'](broken))

    def test_matrix_that_disagrees_with_a_default_plane_is_not_used(self):
        # An identity matrix on the Top plane would draw P02 in the wrong plane.
        identity = (1., 0., 0., 0., 1., 0., 0., 0., 1., 0., 0., 0., 1., 0., 0., 0.)
        _, reference, _ = self.build(('P02a',))
        with patch.object(sw.Sketch, 'ModelToSketchTransform', property(lambda s: sw.MathTransform(s.app, identity))):
            rows, geometry, entries = self.build(('P02a',), zero_math_points=True)
        self.assertEqual(rows['P02a']['status'], 'ok')
        self.assertEqual(geometry, reference)
        # (20,0,0) mm lies on both axes' common line: identity agrees there.
        self.assertEqual(rows['P02a']['mitigations']['localpoint-matrix-mismatch'], {'count': 1})
        self.assertEqual(rows['P02a']['mitigations']['localpoint-matrix'], {'count': 1})
        self.assertEqual(rows['P02a']['mitigations']['localpoint-planemap'], {'count': 1})
        note = next(e['Err.Description'] for e in entries if 'matrix-result=' in e['Err.Description'])
        self.assertTrue(note.startswith('localpoint-planemap '), note)
        self.assertIn('matrix-result=0.03,0,0.04 planemap=0.03,-0.04,0', note)

    def test_face_sketch_without_usable_matrix_fails_instead_of_drawing_at_zero(self):
        rows, geometry, entries = self.build(('P09a',), zero_math_points=True, zero_transform_matrix=True)
        self.assertEqual(rows['P09a']['status'], 'failed')
        self.assertIn('refusing to draw at the sketch origin', rows['P09a']['error'])
        self.assertIn('0,0.015,0.005', rows['P09a']['error'])
        self.assertEqual(rows['P09a']['mitigations']['localpoint-zero-detected'], {'count': 1})
        # Only the base block's rectangle exists; the boss was never drawn.
        self.assertEqual(len([c for c in geometry if c[0] == 'CreateCornerRectangle']), 1)
        self.assertTrue(any(e['Err.Description'].startswith('localpoint-refused ') for e in entries))
        # With a usable matrix the face sketch uses it.
        rows, _, _ = self.build(('P09a',), zero_math_points=True)
        self.assertEqual(rows['P09a']['status'], 'ok')
        self.assertEqual(rows['P09a']['mitigations']['localpoint-matrix'], {'count': 1})

    def test_pre_34_math_path_now_recovers_like_34(self):
        _, current, _ = self.build(self.SKETCH_IDS)
        for major in (32, 33):
            rows, geometry, entries = self.build(self.SKETCH_IDS, '%d.4.0' % major)
            self.assertEqual(geometry, current)
            self.assertTrue(all('arraydata-copy-always' in r['mitigations'] for r in rows.values()))
            # Zero MathPoint results are recovered on every revision, not trusted.
            _, reference, _ = self.build(('P07a',))
            rows, geometry, entries = self.build(('P07a',), '%d.4.0' % major, zero_math_points=True)
            self.assertEqual(rows['P07a']['status'], 'ok', rows)
            self.assertEqual(geometry, reference)
            self.assertNotIn(('CreateCornerRectangle', 0., 0., 0., 0., 0., 0.), geometry)
            self.assertEqual(rows['P07a']['mitigations']['localpoint-matrix'], {'count': 1})
            self.assertTrue(any(e['step'] == 'LocalPoint' for e in entries))

    def test_appended_multiselect2_may_report_the_total_selection(self):
        def total(extension, objects, append, data):
            # Revision 34.4.0 evidence: first entity 1, appended entity not 1.
            if not append:
                extension.app.selections = []
            extension.app.selections = extension.app.selections + [(e, data.Mark) for e in objects.value]
            extension.app.record('MultiSelect2', len(objects.value), append, data.Mark)
            return len(extension.app.selections)
        ids = ('P03a', 'P16a', 'P04c', 'A05a', 'A05b')
        with patch.object(sw.Edge, 'Select4', return_value=False), patch.object(sw.Face, 'Select4', return_value=False), \
             patch.object(sw.Extension, 'MultiSelect2', total):
            rows, _, entries = self.build(ids)
        self.assertTrue(all(r['status'] == 'ok' for r in rows.values()), rows)
        self.assertEqual(rows['P04c']['mitigations']['multiselect2-append-count'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(rows['P04c']['mitigations']['select4->multiselect2'],
                         {'count': 2, 'primary_failed': 2, 'fallback_ok': 2})
        # Insert = concentric + coincident: two appended second entities.
        self.assertEqual(rows['A05a']['mitigations']['multiselect2-append-count']['fallback_ok'], 2)
        summary = next(e for e in entries if e['recipe'] == 'P04c' and e['step'] == 'recipe complete')
        self.assertIn('multiselect2-append-count=1,primary-failed=1,fallback-ok=1', summary['Err.Description'])

        def lost(extension, objects, append, data):
            extension.app.selections = [(e, data.Mark) for e in objects.value]
            return 1 if not append else 0
        with patch.object(sw.Edge, 'Select4', return_value=False), patch.object(sw.Extension, 'MultiSelect2', lost):
            rows, _, _ = self.build(('P04c',))
        self.assertEqual(rows['P04c']['status'], 'failed')
        self.assertIn('selected-before=1 after-select4=1 after=1', rows['P04c']['error'])
        self.assertEqual(rows['P04c']['mitigations']['multiselect2-append-count'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_distance_distance_chamfer_fills_width_and_other_distance_on_every_revision(self):
        rows, _, _ = self.build(('P05c', 'P05d', 'P05a'))
        self.assertTrue(all(r['status'] == 'ok' for r in rows.values()), rows)
        self.assertEqual(rows['P05c']['mitigations']['chamfer-dd-both-slots'], {'count': 1})
        self.assertNotIn('chamfer-dd-both-slots', rows['P05a']['mitigations'])
        arguments = self.scope['chamfer_arguments']
        op = dict(mode='two_distances', d1=1, d2=2)
        self.assertEqual(arguments(op), (4, 2, .001, 0, .002, .001, .002, 0))
        for major in (32, 33, 34):
            rows, _, _ = self.build(('P05c',), '%d.4.0' % major)
            self.assertEqual(rows['P05c']['status'], 'ok', rows)
            self.assertEqual(rows['P05c']['mitigations']['chamfer-dd-both-slots'], {'count': 1})
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        index = [d['id'] for d in self.designs].index('P05c')
        body = macro.split('Private Sub Build%d()' % index, 1)[1].split('End Sub', 1)[0]
        self.assertIn('RecordMitigation "chamfer-dd-both-slots"', body)
        self.assertIn('InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)', body)
        self.assertNotIn('InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)', body)  # no legacy layout

    def test_feature_that_returns_nothing_reports_the_selection(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', return_value=None):
            rows, _, _ = self.build(('P04d',), fillet_featuredata_nothing=True)
            self.assertIn('fillet_variable API returned no feature', rows['P04d']['error'])
            self.assertIn('first call: options=33 arrays=Empty (selected=1 mark0=0 mark1=1)', rows['P04d']['error'])
            # Round 4: the variable fillet retries in the documented shape on every
            # revision, so its failure reports both attempts there too.
            rows, _, _ = self.build(('P04d',), '33.4.0', fillet_featuredata_nothing=True)
            self.assertIn('first call: options=33 arrays=Empty', rows['P04d']['error'])
            rows, _, _ = self.build(('P04d',), '32.4.0', fillet_featuredata_nothing=True)
            self.assertIn('fillet_variable API returned no feature', rows['P04d']['error'])
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()', macro)
        self.assertNotIn('If swMajor >= 34 And feature Is Nothing', macro)

    def test_vba_local_point_recovery_paths(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn(f'Private Const BUILDER_VERSION As String = "{BUILDER_VERSION}"', macro)
        local = macro.split('Private Function LocalPoint(', 1)[1].split('End Function', 1)[0]
        self.assertIn('And (x <> 0# Or y <> 0# Or z <> 0#) Then', local)
        self.assertIn('LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)', local)
        # Every revision copies ArrayData first, then recovers or checks the copy.
        self.assertLess(local.index('values = point.ArrayData'), local.index('RecoverLocalPoint('))
        self.assertLess(local.index('Else\n'), local.index('CheckedLocalPoint('))
        self.assertNotIn('LocalPoint = point.ArrayData', local)
        recover = macro.split('Private Function RecoverLocalPoint(', 1)[1].split('End Function', 1)[0]
        order = ['RecordMitigation "localpoint-zero-detected"', 'MatrixUsable(matrix)', 'RecordMitigation "localpoint-matrix-mismatch"',
                 'RecordMitigation "localpoint-matrix"', 'RecordMitigation "localpoint-planemap"', 'refusing to draw at the sketch origin']
        self.assertEqual([recover.index(o) for o in order], sorted(recover.index(o) for o in order))
        self.assertNotIn('stepLabel =', recover)
        plane = macro.split('Private Function PlaneMap(', 1)[1].split('End Function', 1)[0]
        for mapping in ('Case "XY": PlaneMap = Array(x, y, 0#)', 'Case "XZ": PlaneMap = Array(x, -z, 0#)',
                        'Case "YZ": PlaneMap = Array(-z, y, 0#)'):
            self.assertIn(mapping, plane)
        point = macro.split('Private Function MatrixPoint(', 1)[1].split('End Function', 1)[0]
        self.assertIn('(x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))', point)
        start = macro.split('Private Sub StartSketch(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('sketchPlane = "face"', start)
        self.assertIn('sketchPlane = plane', start)
        self.assertIn('matrixLogged = False', macro.split('Private Sub RunDesign(', 1)[1].split('End Sub', 1)[0])
        pick = macro.split('Private Sub Pick(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(pick.index('GetSelectedObjectCount2(-1)'), pick.index('MultiSelect2('))
        self.assertLess(pick.index('MultiSelect2('), pick.index('AppendCountConfirms('))
        lint_vba(macro)
        self.assertIn(('ISelectionMgr', 'GetSelectedObjectCount2'), validate_vba_dispatch(macro))
