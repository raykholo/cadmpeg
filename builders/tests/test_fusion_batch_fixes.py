"""Regressions for failures and coverage gaps found in the real Fusion batch."""
import copy
import json
import unittest
from unittest.mock import patch

import test_fusion as base
from test_fusion_round2 import BLOCK, TOP


class FusionBatchFixTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def namespace(self):
        ns = {'__name__':'test'}
        exec(base.emitter.emit({'recipes':[]})['builders/dist/fusion/fixture_job.py'], ns)
        return ns

    def recipes(self, *ids):
        return {'recipes':[r for r in base.emitter._recipes(json.loads(base.SPEC.read_text())) if r['id'] in ids]}

    def test_joint_origins_have_no_health_state(self):
        api, _, design, _ = base.mock.make_api()
        obj = design.rootComponent.jointOrigins.add(design.rootComponent.jointOrigins.createInput(None))
        self.assertFalse(hasattr(obj,'healthState'))
        self.assertIs(design.timeline.items[obj.timelineObject.index], obj)
        _, rows, log, _, _ = self.execute(self.recipes('F18a','F18b','F18c','F18d','F18e'))
        self.assertTrue(all(r['status']=='ok' for r in rows), rows)
        self.assertEqual(sum(c==('feature','jointOrigin') for c in log),5)

    def test_unhealthy_features_still_fail(self):
        original = base.mock.FeatureCollection.add
        def unhealthy(collection, inp):
            obj = original(collection,inp)
            if collection.kind=='extrude':
                obj.healthState = 2
            return obj
        with patch.object(base.mock.FeatureCollection,'add',unhealthy):
            _, rows, _, _, _ = self.execute({'recipes':[{'id':'T01','ops':BLOCK}]})
        self.assertEqual(rows[0]['status'],'failed')
        self.assertEqual(rows[0]['error'],'Feature is not healthy')

    def test_mock_rejects_dimension_on_fixed_or_coincident_coordinate(self):
        sketch = base.mock.Sketch([], 'XY')
        a = sketch.sketchPoints.add(base.mock.Point(1,1,0))
        b = sketch.sketchPoints.add(base.mock.Point(1,2,0))
        sketch.geometricConstraints.addFixed(a)
        with self.assertRaisesRegex(RuntimeError,'VCS_SKETCH_OVER_CONSTRAINTS'):
            sketch.sketchDimensions.addDistanceDimension(sketch.originPoint,a,1,base.mock.Point(0,0,0))
        sketch.geometricConstraints.addVerticalPoints(a,b)
        with self.assertRaisesRegex(RuntimeError,'VCS_SKETCH_OVER_CONSTRAINTS'):
            sketch.sketchDimensions.addDistanceDimension(sketch.originPoint,b,1,base.mock.Point(0,0,0))
        reference = sketch.sketchDimensions.addDistanceDimension(sketch.originPoint,b,1,base.mock.Point(0,0,0),False)
        self.assertFalse(reference.isDriving)

    def test_extrude_offset_and_from_face_starts(self):
        ns = self.namespace()
        for start, offset, expected in [('offset',5,0.5),('offset',-5,-0.5),
                                         ('from_object',0,1),('from_object',2,1.2)]:
            with self.subTest(start=start,offset=offset):
                ops = copy.deepcopy(BLOCK)
                ops += [{'type':'sketch','plane':'XY','entities':[{'type':'circle','c':[0,0,0],'r':3}]},
                        {'type':'extrude','distance':4,'start':start,'start_offset':offset}]
                if start=='from_object':
                    ops[-1]['start_face']=TOP
                api, _, design, log = base.mock.make_api()
                ns['build'](design,ns['translate'](ops),api)
                body = design.rootComponent.bRepBodies[-1]
                self.assertAlmostEqual(body.preciseBoundingBox.minPoint.z,expected)
                self.assertAlmostEqual(body.preciseBoundingBox.maxPoint.z,expected+0.4)
                definitions = [c[2] for c in log if c[:2]==('input_property','startExtent')]
                self.assertEqual(len(definitions),1)
                self.assertEqual(definitions[0].kind,'offset' if start=='offset' else 'entity')
                self.assertEqual(definitions[0].offset,str(offset)+' mm')

    def test_actual_start_recipes_and_remaining_unsupported_semantics(self):
        _, rows, log, _, _ = self.execute(self.recipes('F32a','F32b','F32c',*(f'F37{x}' for x in 'abcdefg')))
        self.assertEqual({r['id'] for r in rows if r['status']=='ok'},
                         {'F32a','F32b','F37a','F37b','F37c'})
        self.assertTrue(all('Unsupported extrude settings' not in r['error'] for r in rows))
        self.assertEqual(sum(c[:2]==('input_property','startExtent') for c in log),5)

    def test_all_six_region_recipes_select_only_requested_profiles(self):
        _, rows, log, _, _ = self.execute(self.recipes('F29a','F29b','F29c','F29d','F33a','F33b'))
        self.assertTrue(all(r['status']=='ok' for r in rows),rows)
        selections = [c[1] for c in log if c[0]=='extrude_profiles']
        self.assertEqual([len(s) for s in selections],[1,1,1,2,1,4,1,2])
        self.assertEqual(selections[:4],[('(True, False)',),('(True, True)',),
                                        ('(False, True)',),('(True, False)','(True, True)')])
        self.assertEqual(selections[4:], [('cell2',),('cell0','cell1','cell3','cell4'),
                                        ('cell1',),('cell0','cell2')])

    def test_profile_boundary_hole_off_plane_and_missing_picks_fail(self):
        ns = self.namespace()
        sketch = {'type':'sketch','plane':'XY','entities':[
            {'type':'rect_center','c':[0,0,0],'w':40,'h':40},
            {'type':'circle','c':[0,0,0],'r':5}]}
        for point, message in [([20,0,0],'boundary'),([5,0,0],'boundary'),
                               ([30,0,0],'not unique'),([10,0,1],'off the sketch plane')]:
            with self.subTest(point=point):
                api, _, design, _ = base.mock.make_api()
                ops = [sketch,{'type':'extrude','distance':10,'profile':{'pick':point}}]
                with self.assertRaisesRegex(RuntimeError,message):
                    ns['build'](design,ns['translate'](ops),api)
        # The annular region excludes the central circle; reversed curves are fine.
        original = base.mock.sketch_profiles
        def reversed_boundaries(sketch):
            profiles = original(sketch)
            for p in profiles:
                for loop in p.profileLoops:
                    loop.profileCurves.reverse()
                    for c in loop.profileCurves:
                        if c.geometry.points:
                            c.geometry.points.reverse()
            return profiles
        with patch.object(base.mock,'sketch_profiles',reversed_boundaries):
            for point, expected in [([0,0,0],('circle1',)),([10,0,0],('cell0',))]:
                api, _, design, log = base.mock.make_api()
                ns['build'](design,ns['translate']([sketch,{'type':'extrude','distance':10,
                             'profile':[{'pick':point},{'pick':point}]}]),api)
                self.assertIn(('extrude_profiles',expected),log)

    def test_invalid_start_and_profile_settings_are_rejected(self):
        ns = self.namespace()
        for settings in [{'start':'from_object'}, {'start':'unknown'}, {'start_face':TOP},
                         {'profile':[]}, {'profile':{'pick':[0,0]}},
                         {'profile':{'sketch':'missing','pick':[0,0,0]}},
                         {'profile':[{'sketch':'a','pick':[0,0,0]},{'sketch':'b','pick':[0,0,0]}]}]:
            with self.subTest(settings=settings), self.assertRaises(ns['NotScripted']):
                ns['translate']([dict(type='extrude',distance=10,**settings)])


if __name__ == '__main__':
    unittest.main()
