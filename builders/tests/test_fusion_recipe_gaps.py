"""F63–F70 analytic keys and native feature sequence, independent of mock geometry."""
import json
import math
import unittest
import test_fusion as base


class RecipeGapsTests(unittest.TestCase):
    setUp = base.FusionTests.setUp
    execute = base.FusionTests.execute

    def designs(self):
        spec = json.loads(base.SPEC.read_text())
        return {'recipes': [r for r in spec['recipes'] if r['id'] in
                            ('F63', 'F64', 'F65', 'F66', 'F67', 'F68', 'F69', 'F70')]}

    def test_native_sequence(self):
        ns, rows, log, _, _ = self.execute(self.designs())
        scripted = {r['id'] for r in base.emitter._recipes(self.designs()) if r['scripted']}
        self.assertGreaterEqual(len(scripted), 10)
        self.assertEqual({r['id'] for r in rows if r['status'] == 'ok'}, scripted, rows)
        # F63a-c plus F64a-c (a thin extrude of an open profile, centred) since Fusion 2026.12.10.4
        self.assertEqual(sum(c[0] == 'thin_extrude' for c in log), 10)
        # F68b rotates; F68c rotates then translates.
        self.assertEqual(sum(c[0] == 'free_move' for c in log), 5)
        self.assertEqual(sum(c[0] == 'remove_body' for c in log), 2)
        self.assertEqual(sum(c[0] == 'project' for c in log), 2)
        expected = {
            'F69a': ['Sketch','Extrude','Sketch','Extrude','RemoveBody'],
            'F69b': ['Sketch','Extrude','Sketch','Extrude','RemoveBody'],
            'F68d': ['Sketch','Extrude','Sketch','Extrude','MoveBody'],
            'F70a': ['Sketch','Extrude','Sketch','Extrude'],
            'F70b': ['Sketch','Extrude','Sketch','Extrude'],
        }
        for row in base.emitter._recipes(self.designs()):
            if row['id'] in expected:
                self.assertEqual([f['type'] for f in ns['translate'](row['ops'])['features']],
                                 expected[row['id']])
        for row in rows:
            if row['id'] not in scripted:
                self.assertEqual(row['status'], 'not_scripted')
                self.assertTrue(row['error'])

    def test_vertex_and_rotation_contracts(self):
        ns, rows, log, _, _ = self.execute(self.designs())
        for did in ('F66b', 'F66c', 'F68b', 'F68c'):
            row = next(r for r in rows if r['id'] == did)
            self.assertEqual(row['status'], 'ok', row)
        recipes = {r['id']: r for r in self.designs()['recipes']}
        for point in ([123, 10, 12], [10, 10, 16]):
            import copy
            spec = copy.deepcopy(recipes['F66'])
            spec['variants'] = {'b': spec['variants']['b']}
            spec['variants']['b']['ops'][-1]['to_vertex']['point'] = point
            # A fresh output folder: the first run's F66b output would otherwise count as already built.
            import tempfile
            from pathlib import Path
            self.tmp = tempfile.TemporaryDirectory(dir=Path(self.tmp.name).parent)
            self.addCleanup(self.tmp.cleanup)
            _, result, _, _, _ = self.execute({'recipes': [spec]})
            self.assertEqual(result[0]['status'], 'failed', result)
        import copy
        from unittest.mock import patch
        original = base.mock.Body.__init__
        def duplicate(body, *args, **kwargs):
            original(body, *args, **kwargs)
            body.vertices.extend(list(body.vertices))
        spec = copy.deepcopy(recipes['F66'])
        spec['variants'] = {'b': spec['variants']['b']}
        self.tmp = tempfile.TemporaryDirectory(dir=Path(self.tmp.name).parent)
        self.addCleanup(self.tmp.cleanup)
        with patch.object(base.mock.Body, '__init__', duplicate):
            _, result, _, _, _ = self.execute({'recipes': [spec]})
        self.assertIn('not unique', result[0]['error'])
        move = recipes['F68']['variants']['b']['ops'][-1]
        self.assertEqual(ns['translate']([move])['features'][0]['rotation'],
                         {'angle': 90, 'axis': [0, 0, 1], 'origin': [0, 0, 0]})

    def test_answer_keys(self):
        """Annulus area π(R²−r²) times height: centered 40π, inner 36π,
        outer 44π; heights 10,14,20. Open walls: 20*2*height.
        Revolve: π(30²−20²)*40*sweep/360, sweeps 135,180,90.
        Through All: seed 20*30*10=6000; prism 8*6*10=480;
        cut 5520, join 6000, new 6480 with two bodies.
        Rigid moves preserve 6000 or cut 5520; +90° swaps X/Y bounds.
        Remove leaves seed 6000 or separate 10³=1000 block.
        Projected strip area 20*5=100: add 500 or 1000 to seed.
        Cylinder target: 2000π + 1600 − 10(4√84 + 100 asin(0.4)).
        Its source lies x−20…−√84, y±4, z5…15; cylinder contributes
        x/y±10 z0…20, union bounds (−20,−10,0)…(10,10,20).
        Vertex/body slab: 20*20*4 + 8*10*12 = 2560, two solids.
        """
        recipes = {r['id']:r for r in self.designs()['recipes']}
        keys = json.loads((base.ROOT/'expect.json').read_text())['files']
        for id,r in recipes.items():
            for letter,k in r['expect'].items():
                self.assertEqual(keys[id+letter], k)
                self.assertIn(k['solids'], (1,2))
                self.assertTrue(all(isinstance(x,(int,float)) for p in k['bbox'] for x in p))
        for id,areas in [('F63',[40*math.pi]*3+[36*math.pi,44*math.pi]),('F64',[40]*5)]:
            for l,a,h in zip('abcde',areas,[10,14,20,10,10]):
                self.assertAlmostEqual(recipes[id]['expect'][l]['volume'],a*h)
        for l,v in zip('abc',[5520,6000,6480]):
            self.assertEqual(recipes['F67']['expect'][l]['volume'],v)
        for l,v in zip('ab',[6500,7000]):
            self.assertEqual(recipes['F70']['expect'][l]['volume'],v)

        for l,angle in zip('abc',[135,180,90]):
            self.assertAlmostEqual(recipes['F65']['expect'][l]['volume'],
                                   math.pi*500*40*angle/360)
        self.assertAlmostEqual(recipes['F66']['expect']['a']['volume'],
                               2000*math.pi+1600-10*(4*math.sqrt(84)+100*math.asin(.4)),places=5)
        for l in 'bc':
            self.assertEqual(recipes['F66']['expect'][l]['volume'],20*20*4+8*10*12)
        for l,v in zip('abcd',[6000,6000,6000,5520]):
            self.assertEqual(recipes['F68']['expect'][l]['volume'],v)
        for l,v in zip('ab',[6000,1000]):
            self.assertEqual(recipes['F69']['expect'][l]['volume'],v)
