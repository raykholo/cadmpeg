"""Round-two native operation and front-end parity regressions."""
import copy
import json
from pathlib import Path
import unittest

try:
    from . import test_fusion as base
except ImportError:
    import test_fusion as base


BLOCK = [
    {'type':'sketch','plane':'XY','dims':True,
     'entities':[{'type':'rect_center','c':[0,0,0],'w':20,'h':30}]},
    {'type':'extrude','distance':10,'op':'new'},
]
TOP = {'face':{'contains':[0,0,10],'normal':'+Z'}}
EDGE = {'edge':{'through':[0,15,10],'dir':'X'}}


class FusionRoundTwoTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def spec(self, *rows):
        return {'recipes':[{'id':'T%02d'%i,'ops':copy.deepcopy(ops)} for i,ops in enumerate(rows)]}

    def assert_order(self, log, calls):
        position = 0
        for call in calls:
            while position < len(log) and log[position] != call:
                position += 1
            self.assertLess(position,len(log),'Missing ordered call: '+repr(call))
            position += 1

    def test_f44_f47_verified_paths_and_constraint_failures(self):
        from unittest.mock import patch
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'].startswith(('F44', 'F47'))]
        _, results, log, _, _ = self.execute({'recipes': rows})
        self.assertEqual([r['status'] for r in results], ['ok'] * 5, results)
        for fault in ('pose', 'rows'):
            import tempfile
            self.tmp = tempfile.TemporaryDirectory(dir=Path(self.tmp.name).parent)
            self.addCleanup(self.tmp.cleanup)
            original = base.mock.ConstraintRows.add
            def wrong(collection, definition):
                row = original(collection, definition)
                if fault == 'rows':
                    collection.pop()
                elif hasattr(definition.e1, 'occurrence'):
                    definition.e1.occurrence.transform2.setCell(0, 3, 1)
                return row
            with patch.object(base.mock.ConstraintRows, 'add', wrong):
                _, results, _, _, _ = self.execute({'recipes': [rows[-1]]})
            self.assertEqual(results[-1]['status'], 'failed', results)
            self.assertIn('read-back failed', results[-1]['error'])
            self.assertFalse(results[-1]['files'])

    def test_appearance_twins_build_and_read_back(self):
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F11a', 'F11b')]
        _, results, log, _, design = self.execute({'recipes': rows})
        self.assertEqual([r['status'] for r in results], ['ok', 'ok'])
        self.assertEqual([c for c in log if c[0] == 'appearance'], [
            ('appearance', 'Paint - Enamel Glossy (Red)'),
            ('appearance', 'Paint - Enamel Glossy (Red)'),
            ('appearance', 'Paint - Enamel Glossy (Blue)')])

    def test_appearance_twins_reject_wrong_geometry(self):
        from unittest.mock import patch
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F11a', 'F11b')]
        for fault in ('volume', 'box'):
            original = base.mock.Body.getPhysicalProperties
            def wrong(body, accuracy):
                if fault == 'volume':
                    return base.mock.NS(volume=7)
                body.preciseBoundingBox.maxPoint.z = 2
                return original(body, accuracy)
            with patch.object(base.mock.Body, 'getPhysicalProperties', wrong):
                _, results, _, _, _ = self.execute({'recipes': rows})
            self.assertEqual([r['status'] for r in results], ['failed', 'failed'])
            self.assertTrue(all(not r['files'] for r in results))
            self.assertTrue(all('read-back failed' in r['error'] for r in results))

    def test_appearance_assignment_failure_is_per_recipe(self):
        from unittest.mock import patch
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F11a', 'F11b')]
        ignored = property(lambda body: None, lambda body, value: None)
        with patch.object(base.mock.Body, 'appearance', ignored, create=True):
            _, results, _, _, _ = self.execute({'recipes': rows})
        self.assertEqual([r['status'] for r in results], ['failed', 'failed'])
        self.assertTrue(all('Body appearance read-back failed' in r['error'] for r in results))
        self.assertTrue(all(not r['files'] for r in results))

    def test_thin_and_body_move_use_native_inputs(self):
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F20d', 'F22c')]
        _, results, log, _, _ = self.execute({'recipes': rows})
        self.assertTrue(all(r['status'] == 'ok' for r in results), results)
        self.assertIn(('thin_extrude', 1, '2 mm'), log)
        self.assertIn(('free_move', 0, 2, 0), log)
        self.assertIn(('feature', 'move'), log)

    def test_open_thin_and_suppressed_recipe_history(self):
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._rows(spec) if r['id'] in
                ('P04f', 'P04g', 'P04h', 'F64a', 'F64b', 'F64c')]
        _, results, log, _, _ = self.execute({'recipes': rows})
        self.assertEqual(len(results), 6)
        self.assertTrue(all(r['status'] == 'ok' for r in results), results)
        self.assertEqual(log.count(('timeline_state', 'isSuppressed', True)), 3)
        self.assertEqual(log.count(('thin_extrude', 1, '2 mm')), 3)
        self.assertFalse(any(c[0] == 'delete' for c in log))

    def test_native_history_refusals_name_api_limit(self):
        source = base.emitter.emit({'recipes': []})['builders/dist/fusion/fixture_job.py']
        ns = {'__name__': 'test'}
        exec(source, ns)
        for action, member in (('primitive', 'TemporaryBRepManager'), ('align', 'AlignFeatures'),
                               ('emboss', 'EmbossFeatures.createInput')):
            with self.assertRaisesRegex(Exception, member):
                ns['translate']([{'type': 'app_specific', 'app': 'fusion', 'op': action, 'params': {}}])

    def test_countersinks_multiple_points_and_native_depth_tips(self):
        points = [[-5,-5,10],[5,5,10]]
        rows = []
        for tip in ('angle','flat'):
            rows.append(BLOCK + [
                {'type':'sketch','on_face':TOP,'dims':True,
                 'entities':[{'type':'point','p':point} for point in points]},
                {'type':'hole','at':points,'on_face':TOP,'hole_type':'countersink',
                 'dia':5,'cs_dia':9,'cs_angle':82,'depth':6,'tip':tip,'tip_angle':118}])
        _,results,log,_,_ = self.execute(self.spec(*rows))
        self.assertTrue(all(r['status']=='ok' for r in results),results)
        self.assert_order(log,[('countersink','5 mm','9 mm','82 deg'),('hole_points',2),
                               ('hole_depth','6 mm','118 deg'),('feature','hole'),
                               ('countersink','5 mm','9 mm','82 deg'),('hole_points',2),
                               ('hole_depth','6 mm','180 deg'),('feature','hole')])
        self.assertEqual(sum(c[0]=='sketch' for c in log),4)  # no duplicate point sketch

    def test_native_rectangular_circular_patterns_and_shell(self):
        hole = {'type':'hole','name':'drill','at':[0,0,10],'on_face':TOP,'dia':4,'through_all':True}
        rect = {'type':'pattern_rect','feature':'drill',
                'dir1':{'axis':'X','count':3,'spacing':5},'dir2':{'axis':'Y','count':2,'spacing':8}}
        circular = {'type':'pattern_circ','feature':'drill','axis':'Z','count':4,'angle':270}
        shell = {'type':'shell','remove_faces':[TOP],'thickness':1.25}
        _,results,log,_,_ = self.execute(self.spec(BLOCK+[hole,rect],BLOCK+[hole,circular],BLOCK+[shell]))
        self.assertTrue(all(r['status']=='ok' for r in results),results)
        self.assert_order(log,[('input_property','directionTwoEntity','Y'),
                               ('input_property','quantityTwo',2),('input_property','distanceTwo','8 mm'),
                               ('feature','rectangularPattern'),
                               ('input_property','quantity',4),('input_property','totalAngle','270 deg'),
                               ('input_property','isSymmetric',False),('feature','circularPattern'),
                               ('input_property','insideThickness','1.25 mm'),('feature','shell')])
        rect_input = next(c for c in log if c[:2]==('input','rectangularPattern'))
        self.assertEqual(rect_input[2:],('X',3,'5 mm',1))

    def test_horizontal_variable_fillet_reversed_endpoints_and_g2(self):
        variable = {'type':'fillet_variable','edge':EDGE,
                    'r_start':{'at':[10,15,10],'r':3},'r_end':{'at':[-10,15,10],'r':1}}
        curvature = {'type':'fillet','edges':[EDGE],'r':2,'continuity':'G2','tangency_weight':1.5}
        _,results,log,_,_ = self.execute(self.spec(BLOCK+[variable],BLOCK+[curvature]))
        self.assertTrue(all(r['status']=='ok' for r in results),results)
        self.assert_order(log,[('variable_fillet',1,'1 mm','3 mm',True),('feature','fillet'),
                               ('constant_fillet',1,'2 mm',True),('edge_property','continuity',2),
                               ('edge_property','tangencyWeight',1.5),('feature','fillet')])

    def test_revolve_symmetric_uses_half_of_recipe_whole_angle(self):
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F15b','F15c','F15d','F15f')]
        _,results,log,_,_ = self.execute({'recipes':rows})
        self.assertTrue(all(r['status']=='ok' for r in results),results)
        self.assert_order(log,[('two_angles','90 deg','45 deg'),('feature','revolve'),
                               ('angle',True,'90.0 deg'),('feature','revolve')])
        self.assertTrue(any(c[0]=='line' for c in log))
        self.assertTrue(any(c[0]=='hole_to_face' and c[1]=='YZ' for c in log))

    def test_yz_sketch_and_native_three_point_arc(self):
        yz = BLOCK + [{'type':'sketch','plane':'YZ','dims':True,
                       'entities':[{'type':'rect_2pt','p1':[0,0,0],'p2':[0,20,30]}]}]
        arc = BLOCK + [{'type':'sketch','plane':'XY','dims':False,
                        'entities':[{'type':'arc','a':[0,0,0],'through':[5,5,0],'b':[10,0,0]}]}]
        _,results,log,_,_ = self.execute(self.spec(yz,arc))
        self.assertTrue(all(r['status']=='ok' for r in results),results)
        self.assert_order(log,[('sketch','YZ'),('rectangle',(0,0,0),(2,3,0))])
        self.assertTrue(any(c[0]=='arc' for c in log))
        self.assertIn(('addFixed',),log)

    def test_f13_explicit_sections_reuse_handed_helix_sweep(self):
        spec = json.loads(base.SPEC.read_text())
        rows = [r for r in base.emitter._recipes(spec) if r['id'] in ('F13a', 'F13b')]
        _, results, log, _, _ = self.execute({'recipes': rows})
        self.assertEqual(len(results), 2)
        for row, right in zip(results, (True, False)):
            self.assertEqual(row['status'], 'ok', row)
            coil = row['observations'][0]['coil']
            self.assertEqual((coil['pitch'], coil['turns'], coil['right_handed']), (5, 4, right))
        self.assertEqual(sum(call == ('feature', 'sweep') for call in log), 2)

    def test_f13_rejects_unmapped_section_and_inconsistent_hand(self):
        spec = json.loads(base.SPEC.read_text())
        original = next(r for r in base.emitter._recipes(spec) if r['id'] == 'F13a')
        for change in ({'section_position': 'inside'}, {'hand': 'left'}, {'angle': 10},
                       {'section_size': 5}):
            row = copy.deepcopy(original)
            row['ops'][0]['params'].update(change)
            scope = {'__name__': 'test'}
            exec(base.emitter.emit({'recipes': [row]}, common=False)[
                'builders/dist/fusion/FixtureBuilder/FixtureBuilder.py'], scope)
            with self.assertRaises(scope['NotScripted']):
                scope['translate'](row['ops'])

    def test_both_front_ends_all_188_designs(self):
        spec = json.loads(base.SPEC.read_text())
        _,standalone,calls,folder,_ = self.execute(spec)
        # Each front end needs its own output parent; preserve the first batch.
        original_tmp = self.tmp
        import tempfile
        self.tmp = tempfile.TemporaryDirectory(dir=Path(original_tmp.name).parent)
        self.addCleanup(self.tmp.cleanup)
        _,queue,queue_calls,_,_ = self.execute(spec,queue=True)
        self.assertEqual([(r['id'],r['status'],r['error'],r['files']) for r in standalone],
                         [(r['id'],r['status'],r['error'],r['files']) for r in queue])
        # F43 adds one not-yet-scripted design (three-level nested placement).
        # F51 adds four scriptable API recipes to both front ends; real Fusion
        # geometry remains manual and Join refusal is tested separately.
        # F45 adds two scripted To Object designs.
        # F48a (one region of two touching line loops) runs since the mock finds line-network regions.
        # F42a adds one more; F44a/b and F47a-c use verified native APIs (checked on a real Fusion); F49a adds one scripted
        # design (split body, later chamfer); F50a/b add two scripted extrudes from named sketches and F46a-c three body
        # attribute designs (all checked on a real Fusion). D20a-c add three not-scripted drawings (Fusion makes no drawing).
        # F52 to F62 add thirty designs: F61b, F61c, F62a and F62b are scripted, the other twenty-six name sheet-metal
        # settings or actions the emitter refuses.
        # F63 to F70 add twenty-seven designs (thin, revolve extents, to-object, through-all, move, remove,
        # projected-edge profiles); sixteen are scripted, the rest name their manual-build reason.
        self.assertEqual(len(queue),263)
        # F13a/b script their coils with the section given in the coil itself.
        # The sixteen scripted F63 to F70 designs build: 167 + 16.
        # F64a-c (open thin extrudes), F52a, F53a-c, F54a/c, F55a-c, F58a/b and F59a/b (the flange path), and F66b/c
        # (extrude to a vertex) and F68b/c (move by rotation) are scripted: 183 + 3 + 13 + 4, and P33a (split face) 1.
        self.assertEqual(sum(r['status']=='ok' for r in queue),217)
        # The other F63 to F70 designs name their manual-build reason: 79 - 16 - 4.
        self.assertEqual(sum(r['status']=='not_scripted' for r in queue),46)
        self.assertTrue(all(r['error'] and not r['files'] for r in queue if r['status']=='not_scripted'))
        def comparable(value):
            # Each front end creates fresh face objects. Compare their geometry,
            # retaining the selected side and bounds rather than object identity.
            if isinstance(value, base.mock.PlanarFace):
                return ('plane', tuple(value.low), tuple(value.high), value.axis, value.sign)
            if isinstance(value, base.mock.CylinderFace):
                return ('cylinder', (value.center.x, value.center.y, value.center.z),
                        value.radius, value.low, value.high, value.internal)
            if isinstance(value, base.mock.Body):
                # extrude to a body (F66c): the body's corner points, not the object.
                return ('body', tuple(sorted((v.geometry.x, v.geometry.y, v.geometry.z) for v in value.vertices)))
            if hasattr(value, 'geometry') and hasattr(value.geometry, 'x') and not hasattr(value, 'vertices'):
                # extrude to a vertex (F66b): its point.
                return ('vertex', (value.geometry.x, value.geometry.y, value.geometry.z))
            if isinstance(value, tuple):
                return tuple(comparable(item) for item in value)
            return value
        self.assertEqual([comparable(c[:2]) for c in calls],
                         [comparable(c[:2]) for c in queue_calls])
        for call in ('joint_rigid','joint_revolute','joint_slider','joint_cylindrical','joint_pin_slot',
                     'joint_planar','joint_ball','circle','plane_offset','plane_midplane','plane_tangent','plane_path'):
            self.assertTrue(any(c[0]==call for c in calls),call)
        self.assertIn(('rotation_limit','minimumValue',-30*3.141592653589793/180),calls)
        self.assertIn(('slide_limit','maximumValue',.5),calls)
        self.assertIn(('input_property','isModeled',True),calls)
        self.assertIn(('input_property','isRightHanded',False),calls)
        self.assertIn(('input_property','threadLength','10 mm'),calls)
        self.assertIn(('input_property','threadOffset','5 mm'),calls)
        self.assertIn(('motion','slideValue',.5),calls)
        self.assertIn(('motion','rotationValue',3.141592653589793/2),calls)
        self.assertIn(('dimension','plate_w'),calls)
        self.assertIn(('extent','plate_w/2',0),calls)
        self.assertIn(('occurrence_property','isGroundToParent',False),calls)
        self.assertIn(('occurrence_property','isLightBulbOn',False),calls)

    def test_thread_orientation_and_guarded_current_thread_info(self):
        ns = {'__name__':'test'}
        exec(base.emitter.emit({'recipes':[]})['builders/dist/fusion/fixture_job.py'],ns)
        ops = [{'type':'sketch','plane':'XY','dims':True,
                'entities':[{'type':'circle','c':[0,0,0],'r':5}]},
               {'type':'extrude','distance':20},
               {'type':'thread','face':{'face':{'contains':[-5,0,10],'normal':'-X'}},
                'spec':{'profile':'ISO Metric profile','size':10,'designation':'M10x1.5',
                        'class':'6g','hand':'left','modeled':True,'full_length':False,'length':10,'offset':5}}]
        for modern in (False,True):
            api,_,design,log = base.mock.make_api()
            if modern:
                def create(*args):
                    log.append(('current_thread_info',)+args)
                    return base.mock.Recorded(log,'thread_info_property',isRightHanded=True)
                api.fusion.ThreadInfo = base.mock.NS(create=create)
            ns['build'](design,ns['translate'](ops),api)
            if modern:
                self.assertIn(('current_thread_info',False,False,'ISO Metric profile','M10x1.5','6g',False),log)
                self.assertIn(('thread_info_property','isRightHanded',False),log)
                self.assertNotIn(('input_property','isRightHanded',False),log)
            else:
                self.assertIn(('thread_info',False,'ISO Metric profile','M10x1.5','6g'),log)
                self.assertIn(('input_property','isRightHanded',False),log)
            self.assert_order(log,[('input_property','isModeled',True),
                                   ('input_property','isFullLength',False),
                                   ('input_property','threadLength','10 mm'),
                                   ('input_property','threadOffset','5 mm'),('feature','thread')])

    def test_internal_thread_rejects_external_class_at_runtime(self):
        spec = json.loads(base.SPEC.read_text())
        recipe = next(r for r in base.emitter._recipes(spec) if r['id'] == 'F17e')
        self.assertEqual(recipe['ops'][-1]['spec']['class'], '6H')
        recipe['ops'][-1]['spec']['class'] = '6g'
        _, rows, log, _, _ = self.execute({'recipes': [recipe]})
        self.assertEqual(rows[0]['status'], 'not_scripted')
        self.assertIn('external class 6g', rows[0]['error'])
        self.assertEqual([c[1] for c in log if c[0] == 'feature'], ['extrude', 'hole'])

    def test_face_selector_requires_trimmed_surface_and_unique_match(self):
        source = base.emitter.emit({'recipes':[]})['builders/dist/fusion/fixture_job.py']
        ns = {'__name__':'test'}
        exec(source,ns)
        for duplicate in (False,True):
            api,_,design,_ = base.mock.make_api()
            ns['build'](design,ns['translate'](BLOCK),api)
            top = design.rootComponent.bRepBodies[0].faces[-1]
            if duplicate:
                design.rootComponent.bRepBodies[0].faces.append(top)
                selection = TOP
            else:
                selection = {'face':{'contains':[100,100,10],'normal':'+Z'}}
            recipe = ns['translate']([{'type':'shell','remove_faces':[selection],'thickness':1}])
            with self.assertRaisesRegex(RuntimeError,'face selection was not unique'):
                ns['build'](design,recipe,api)


if __name__ == '__main__':
    unittest.main()


class FusionF35FixedPointTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def test_point_whose_dimension_fusion_refuses_is_fixed_instead(self):
        # Real Fusion (F35): with points at (+-10, +-10) on a face sketch it refused the x dimension of
        # (-10, 10) and the y dimension of (10, -10) as over-constrained. The builder must remove that
        # point's dimensions, fix the point, and still finish a fully constrained sketch.
        mock_api = base.mock
        refuse = {(-1.0, 1.0, 'x'), (1.0, -1.0, 'y')}
        mock_api.REFUSE_DIMENSIONS.update(refuse)
        self.addCleanup(mock_api.REFUSE_DIMENSIONS.difference_update, refuse)
        points = [[-10,-10,10],[-10,10,10],[10,-10,10],[10,10,10]]
        ops = BLOCK + [
            {'type':'sketch','on_face':TOP,'dims':True,'entities':[{'type':'point','p':p} for p in points]},
            {'type':'hole','at':points,'on_face':TOP,'hole_type':'simple','dia':5,'depth':6,'tip':'flat'}]
        _,results,log,_,_ = self.execute({'recipes':[{'id':'T35','ops':ops}]})
        self.assertEqual(results[0]['status'],'ok',results)
        # (-10, 10) is refused on its first dimension (nothing to delete); (10, -10) loses its accepted x dimension.
        self.assertEqual(sum(c==('dimension_deleted',) for c in log), 1)
        self.assertIn(('hole_points',4), log)
