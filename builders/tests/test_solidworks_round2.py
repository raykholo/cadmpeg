# P33 adds one design (scripted in Inventor; a named gap in SolidWorks).
# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Regression checks for native 2018 feature dispatch and assembly lifecycle."""
import copy
import math
import os
from pathlib import Path
import tempfile
import unittest

from builders.gen import emit_solidworks as emitter
from unittest.mock import patch

from builders.tests.test_solidworks import runtime, source_spec, lint_vba, GeneratedSolidWorksTests
from builders.mock.solidworks_com import Application, Body, Document, Edge, Face, install_pywin32


class NativeRound2Tests(GeneratedSolidWorksTests):
    def setUp(self):
        self.modules = patch.dict(__import__('sys').modules, install_pywin32())
        self.modules.start()
        self.addCleanup(self.modules.stop)
        self.scratch = tempfile.TemporaryDirectory(dir=os.environ['TMPDIR'])
        self.addCleanup(self.scratch.cleanup)
        self.scope, self.artifacts = self.fresh_runtime()
        self.app = Application()
        self.doc = Document(self.app)
        self.app.currentdoc = self.doc
        self.builder = self.scope['Builder'](self.app, self.doc, Path(self.scratch.name))

    def apply(self, **op):
        design = dict(id='test', scripted=True, ops=[op])
        self.scope['preflight'](design)
        return self.builder.apply(op)

    def hole(self, **changes):
        op = dict(kind='hole', hole_type='simple', at=[0,0,10],
                  on_face={'face':{'contains':[0,0,10], 'normal':'+Z'}}, dia=5, through_all=True)
        op.update(changes)
        self.app.bodies = [Body(faces=[Face(self.app, (0,0,.01))])]
        self.apply(**op)
        return next(c for c in reversed(self.app.calls) if c[0] == 'HoleWizard5')

    def test_scripted_count_and_explicit_vba_python_gaps(self):
        designs = self.scope['DESIGNS']
        # P17a-f add six not-scripted thread designs.
        self.assertEqual(len(designs), 211)  # P04 r6 (booklet 1.90) adds f, g, h; A27a/b add nested placements and the Pin helper.
        self.assertEqual(sum(d['scripted'] for d in designs), 189)  # A27a/b are scripted.  # P04f-h scripted.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for index, design in enumerate(designs):
            reason = design['why_not'] if not design['scripted'] else ''
            self.assertIn('Case %d: Unsupported = %s' % (index, emitter._vb(reason)), macro)       # 2026.11.27.2: long text in joined pieces
            if not design['scripted']:
                self.assertTrue(reason)
                with self.assertRaisesRegex(self.scope['NotScripted'], '.+'):
                    self.scope['preflight'](design)
        lint_vba(macro)

    def test_p17_threads_remain_explicitly_not_scripted(self):
        by_id = {d['id']: d for d in self.scope['DESIGNS']}
        for letter in 'abcdef':
            with self.subTest(variant=letter):
                design = by_id['P17' + letter]
                self.assertFalse(design['scripted'])
                self.assertIn('thread', design['why_not'].lower())
                with self.assertRaises(self.scope['NotScripted']):
                    self.scope['preflight'](design)

    def test_hole_wizard_simple_and_counterbore_dispatch(self):
        call = self.hole()
        self.assertEqual(len(call), 28)
        self.assertEqual(call[1:9], (2,8,144,'M5',1,.005,0,-1))
        self.assertEqual(call[9:15], (0,math.pi,0,0,0,0))
        ray = next(c for c in self.app.calls if c[0] == 'SelectByRay')
        self.assertEqual(ray[1:3], (0,0))
        self.assertAlmostEqual(ray[3], .010001)
        self.assertEqual(ray[4:], (0,0,-1,1e-7,2,False,0,0))
        call = self.hole(hole_type='counterbore', cb_dia=9, cb_depth=3)
        self.assertEqual(call[1:4], (0,8,139))
        self.assertAlmostEqual(call[9], .009)
        self.assertEqual(call[10:14], (.003,0,0,math.pi))
        names = [c[0] for c in self.app.calls]
        self.assertLess(names.index('GetBodies2'), names.index('SelectByRay'))
        self.assertLess(names.index('SelectByRay'), names.index('HoleWizard5'))

    def test_countersink_and_blind_drill_tip(self):
        call = self.hole(hole_type='countersink', cs_dia=10, cs_angle=90,
                         through_all=False, depth=7, tip='angle', tip_angle=118)
        self.assertEqual(call[1:8], (1,8,140,'M5',0,.005,.007))
        self.assertEqual(call[9:13], (.01,math.pi/2,0,0))
        self.assertAlmostEqual(call[13], math.radians(118))
        call = self.hole(through_all=False, depth=5, tip='angle', tip_angle=120)
        self.assertEqual(call[5], 0)
        self.assertAlmostEqual(call[10], 2*math.pi/3)
        call = self.hole(through_all=False, depth=5, tip='flat')
        self.assertEqual(call[10], math.pi)

    def test_multiple_hole_positions_and_wrong_support(self):
        face = Face(self.app, (0,0,.01))
        # A planar topology fixture that returns the projected point on its plane.
        face.GetClosestPointOn = lambda x,y,z: (x,y,.01,0,0)
        self.app.bodies = [Body(faces=[face])]
        op = dict(kind='hole', hole_type='simple', at=[[0,0,10],[5,0,10]],
                  on_face={'face':{'contains':[0,0,10],'normal':'+Z'}}, dia=4, through_all=True)
        self.apply(**op)
        calls = [c for c in self.app.calls if c[0] == 'SelectByRay']
        self.assertEqual([c[9] for c in calls], [False,True])
        self.assertEqual([c[1] for c in calls], [0,.005])
        self.assertEqual(sum(c[0] == 'HoleWizard5' for c in self.app.calls), 1)
        self.app.calls.clear()
        op['at'] = [0,0,11]
        with self.assertRaisesRegex(RuntimeError, 'not on selected support face'):
            self.apply(**op)
        self.assertFalse(any(c[0] == 'HoleWizard5' for c in self.app.calls))

    def test_variable_fillet_endpoint_order_and_full_signature(self):
        edge = Edge(self.app, (.01,.015,.005), (0,0,1))
        # Reverse kernel traversal order: radii must follow actual vertices.
        edge.vertices.reverse()
        self.app.bodies = [Body(edges=[edge])]
        op = dict(kind='fillet_variable', edge={'edge':{'through':[10,15,5],'dir':'Z'}},
                  r_start={'at':[10,15,0],'r':1}, r_end={'at':[10,15,10],'r':3})
        self.apply(**op)
        call = next(c for c in self.app.calls if c[0] == 'FeatureFillet3')
        self.assertEqual(len(call),15)
        self.assertEqual(call[1:8], (33,0,0,0,1,0,0))
        self.assertEqual(call[8], (.003,.001))
        self.assertIn(('Select4','Edge',False,1), self.app.calls)
        self.app.calls.clear()
        op['r_start']['at'] = [10,15,1]
        with self.assertRaisesRegex(RuntimeError, 'endpoint'):
            self.apply(**op)
        self.assertFalse(any(c[0] == 'FeatureFillet3' for c in self.app.calls))

    def test_chamfer_distances_angle_and_flip(self):
        self.app.bodies = [Body(edges=[Edge(self.app)])]
        selector = {'edge':{'through':[0,0,0],'dir':'X'}}
        self.apply(kind='chamfer', edge=selector, mode='two_distances', d1=1, d2=2, flip=True)
        self.assertIn(('InsertFeatureChamfer',5,2,.001,0,.002,.001,.002,0), self.app.calls)
        self.apply(kind='chamfer', edge=selector, mode='distance_angle', d1=2, angle=30)
        call = self.app.calls[-2]
        self.assertEqual(call[:4], ('InsertFeatureChamfer',4,1,.002))
        self.assertAlmostEqual(call[4], math.pi/6)
        with self.assertRaisesRegex(self.scope['NotScripted'], 'ref_face is only implemented for the distance_angle mode'):
            self.scope['preflight'](dict(scripted=True, ops=[dict(kind='chamfer', edge=selector, ref_face={'face':{'contains':[0,0,0],'normal':'+Z'}}, mode='distance', d1=2)]))

    def test_pattern_reference_axes_and_selection_marks(self):
        from builders.mock.solidworks_com import Feature
        self.builder.refs['seed'] = Feature(self.app,'Seed')
        self.apply(kind='pattern_rect', feature='seed', dir1={'axis':'-X','count':3,'spacing':10},
                   dir2={'axis':'Y','count':2,'spacing':20})
        self.assertIn(('CreateLine',0,0,0,-.01,0,0),self.app.calls)
        call = next(c for c in self.app.calls if c[0]=='FeatureLinearPattern3')
        self.assertEqual(call, ('FeatureLinearPattern3',3,.01,2,.02,False,False,'','',False,False))
        selects = [c for c in self.app.calls if c[0]=='Select2']
        self.assertEqual(selects[-3:], [('Select2','RefAxis',False,1),('Select2','RefAxis',True,2),('Select2','Seed',True,4)])
        self.app.calls.clear()
        self.apply(kind='pattern_circ', feature='seed', axis='Z', count=6, angle=360)
        self.assertIn(('FeatureCircularPattern4',6,2*math.pi,False,'',False,True,False),self.app.calls)
        self.assertEqual([c for c in self.app.calls if c[0]=='Select2'][-2:],
                         [('Select2','RefAxis',False,1),('Select2','Seed',True,4)])

    def test_mirror_uses_geometric_plane_and_feature_marks(self):
        from builders.mock.solidworks_com import Feature
        self.builder.refs['seed'] = Feature(self.app, 'Seed')
        self.apply(kind='app_specific',app='solidworks',op='mirror',
                   params={'features':['seed'],'plane':{'base':'YZ','offset':50}})
        self.assertIn(('InsertRefPlane',8,.05,0,0,0,0),self.app.calls)
        selects = [c for c in self.app.calls if c[0]=='Select2']
        self.assertEqual(selects[-2:],[('Select2','RefPlane',False,2),('Select2','Seed',True,1)])
        self.assertIn(('InsertMirrorFeature',False,False,False,False),self.app.calls)

    def test_shell_modeldoc_void_api_and_mark(self):
        self.app.bodies = [Body(faces=[Face(self.app)])]
        feature = self.apply(kind='shell', remove_faces=[{'face':{'contains':[0,0,0],'normal':'+Z'}}], thickness=2,direction='outside')
        self.assertEqual(feature.GetTypeName2(),'Shell')
        self.assertIn(('Select4','Face',False,1),self.app.calls)
        self.assertIn(('InsertFeatureShell',.002,True),self.app.calls)
        self.assertFalse(hasattr(self.doc.FeatureManager,'InsertFeatureShell'))

    def test_3d_sketch_uses_world_coordinates_and_named_path(self):
        self.apply(kind='app_specific',app='solidworks',op='sketch3d',params={'name':'path','entities':[
            {'type':'line','a':[0,0,0],'b':[20,20,10]}], 'dims':True})
        self.assertIn('path',self.builder.refs)
        self.assertIn(('CreateLine',0,0,0,.02,.02,.01),self.app.calls)
        self.assertEqual(sum(c[0]=='Insert3DSketch' for c in self.app.calls),2)
        self.assertFalse(any(c[0]=='InsertSketch' for c in self.app.calls))
        self.assertTrue(any(c[0]=='DimensionValue' and math.isclose(c[1],math.sqrt(.02**2+.02**2+.01**2),abs_tol=1e-12)
                            for c in self.app.calls), self.app.calls)  # float digits differ across Python versions

    def insert(self, recipe, name, at='default', grounded=False):
        (Path(self.scratch.name)/(recipe+'.sldprt')).write_text('mock native')
        return self.apply(kind='assembly',insert={'recipe':recipe,'name':name,'at':at,'grounded':grounded})

    def test_assembly_load_insert_transform_and_states(self):
        self.insert('P01a','block',at=[10,20,30],grounded=True)
        names = [c[0] for c in self.app.calls]
        self.assertLess(names.index('OpenDoc6'),names.index('ActivateDoc3'))
        self.assertLess(names.index('ActivateDoc3'),names.index('AddComponent5'))
        self.assertLess(names.index('AddComponent5'),names.index('Transform2'))
        transform = next(c[2] for c in self.app.calls if c[0]=='Transform2')
        self.assertEqual(transform[9:13],(.01,.02,.03,1))
        self.assertIn(('FixComponent',),self.app.calls)
        self.apply(kind='assembly',component='block',grounded=False,visible=False,suppressed=True)
        self.assertIn(('UnfixComponent',),self.app.calls)
        self.assertIn(('Visible','P01a',0),self.app.calls)
        self.assertIn(('SetSuppression2','P01a',0),self.app.calls)
        self.app.suppression_status = 3
        with self.assertRaisesRegex(RuntimeError,'suppression failed'):
            self.apply(kind='assembly',component='block',suppressed=True)

    def test_mates_scoped_topology_offsets_angles_and_solver_error(self):
        self.insert('P01a','block',grounded=True)
        self.insert('P02a','ring')
        self.app.bodies = [Body(faces=[Face(self.app)])]
        query = lambda name: {'component':name,'face':{'contains':[0,0,0],'normal':'+Z'}}
        constraint = {'type':'mate','a':query('block'),'b':query('ring'),'offset':5}
        self.app.calls.clear()
        self.apply(kind='assembly',constraint=constraint)
        call = next(c for c in self.app.calls if c[0]=='AddMate5')
        self.assertEqual(call[1:7],(5,1,False,.005,.005,.005))
        self.assertEqual([c[1:] for c in self.app.calls if c[0]=='GetCorrespondingEntity'], [('P01a','Face'),('P02a','Face')])
        self.app.calls.clear()
        constraint.update(type='angle',angle=30,offset=0)
        self.apply(kind='assembly',constraint=constraint)
        call = next(c for c in self.app.calls if c[0]=='AddMate5')
        self.assertEqual(call[1:3],(6,2))
        self.assertAlmostEqual(call[9],math.pi/6)
        self.app.mate_error = 3
        with self.assertRaisesRegex(RuntimeError,'AddMate5 error 3'):
            self.apply(kind='assembly',constraint=constraint)

    def test_insert_constraint_two_native_mates_and_component_pattern(self):
        self.insert('P03a','plate',grounded=True)
        self.insert('P16a','pin')
        self.app.bodies = [Body(edges=[Edge(self.app)])]
        query = lambda name: {'component':name,'edge':{'through':[0,0,0],'tangent':[1,0,0]}}
        self.app.calls.clear()
        self.apply(kind='assembly',constraint={'type':'insert','a':query('plate'),'b':query('pin'),'offset':2})
        self.assertEqual([c[1] for c in self.app.calls if c[0]=='AddMate5'],[1,5])
        self.app.calls.clear()
        self.apply(kind='assembly',pattern={'component':'pin','dir1':{'axis':'X','count':3,'spacing':70}})
        selected = [c for c in self.app.calls if c[0] in ('ComponentSelect4','Select2')]
        self.assertEqual(selected[-2:],[('ComponentSelect4','P16a',False,1,False),('Select2','RefAxis',True,2)])
        self.assertIn(('FeatureLinearPattern3',3,.07,1,0,False,False,'','',False,False),self.app.calls)

    def test_both_frontends_emit_blind_countersink_and_tip_arguments(self):
        spec = {'recipes':[{'id':'T01','scripted':True,'variants':{'a':{'ops':[
            {'type':'hole','hole_type':'countersink','at':[0,0,10],
             'on_face':{'face':{'contains':[0,0,10],'normal':'+Z'}},
             'dia':5,'depth':7,'cs_dia':10,'cs_angle':90,'tip':'angle','tip_angle':118}
        ]}}}]}
        scope, artifacts = runtime(spec)
        self.assertTrue(scope['DESIGNS'][0]['scripted'])
        macro = artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        native = next(line for line in macro.splitlines() if 'Set feature = doc.FeatureManager.HoleWizard5(' in line)
        self.assertIn('HoleWizard5(1, 8, 140, "M5", 0, 0.005#, 0.007#',native)
        self.assertIn('0.01#, 1.5707963267948966#, 0, 0, 2.059488517353309#',native)
        lint_vba(macro)

    def test_missing_assembly_dependency_is_not_scripted_before_document(self):
        design = copy.deepcopy(next(d for d in self.scope['DESIGNS'] if d['id']=='A01a'))
        self.scope['DESIGNS'] = [design]
        rows = self.scope['run'](self.app, self.scratch.name)
        self.assertEqual(rows[0]['status'],'not_scripted')
        self.assertIn('P01a was not built successfully',rows[0]['error'])
        self.assertFalse(any(c[0]=='NewDocument' for c in self.app.calls))

    def test_appearance_part_face_and_component(self):
        self.insert('P01a','block')
        self.app.bodies = [Body(faces=[Face(self.app)])]
        for target,color,rgb in [('part','red',(1,0,0)),
                                 ({'face':{'contains':[0,0,0],'normal':'+Z'}},'blue',(0,0,1)),
                                 ({'component':'block'},'green',(0,1,0))]:
            self.app.calls.clear()
            self.apply(kind='app_specific',app='solidworks',op='appearance',params={'target':target,'color':color})
            values = next(c[1] for c in self.app.calls if c[0]=='MaterialPropertyValues')
            self.assertEqual(values[:3],rgb)
            self.assertIn(('GraphicsRedraw2',),self.app.calls)


if __name__ == '__main__':
    unittest.main()
