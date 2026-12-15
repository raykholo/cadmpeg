"""Analytic isolation checks (dimensions in mm).

Face: 20*30*t. Constant fillet: 6000-10*(1-pi/4);
linear endpoint radii 1,2: 6000-10*(1+2+4)/3*(1-pi/4).
Spherical corner: 6000-(1-pi/6), replacing a unit corner cube.
Chamfer: 6000-20*d1*d2/2; d2=1,2,tan(pi/6).
Coil: circle area pi times circumferential travel 2*pi*10*4=80*pi².
Extrusion: 600*(upper-lower), with bounds (0,10),(-5,5),(-4,10),(0,10).
Rectangular pattern: 12000-n*pi*2²*5, n=3,6,2 (suppressed occurrence).
Revolution: pi*(30²-20²)*40*f, f=1,3/4,1/2.
Shell inside: 6000-17*27*8.5; outside: 23*33*11.5-6000;
two removed faces: 6000-17*27*10.
Circular pattern: pi*30²*5-n*pi*3²*5, n=6,8.
Feature mirror: 6000+2*125; body mirror: 2*(6000+125), two bodies.
Split part/face: 60000; trim negative X: 70*60*10.
Sweep: pi*10 straight or twisted circle; arc: pi*(10*pi/2)=5*pi².
Lofts: 100*10 for two/three identical sections or a straight boundary rail.
Straight contour flange: 20*10; bent: 10*(19+8+(2²-1²)*pi/4).
Bent bounds use the outside corner at (21,0,0); the inside radius is 1.
"""
import json
import math
from builders.tests.test_inventor import InventorContractTests, REAL, generated

class IsolationTests(InventorContractTests):
    # Reuse the recording harness without inheriting its full contract suite.
    pass
for _name in list(vars(InventorContractTests)):
    if _name.startswith('test_'):
        setattr(IsolationTests, _name, None)

def test_calls(self):
    spec=json.loads(REAL.read_text()); module=generated(spec)
    families={'S16':'FaceFeatures.Add','P21':'FilletFeatures.Add',
              'P22':'ChamferFeatures.Add','P23':'CoilFeatures.Add',
              'P24':'ExtrudeFeatures.Add','P25':'RectangularPatternFeatures.Add',
              'P26':'RevolveFeatures.Add','P27':'ShellFeatures.Add',
              'P28':'CircularPatternFeatures.Add','P29':'MirrorFeatures.Add',
              'P30':'SplitFeatures.','P31':'SweepFeatures.Add','P32':'LoftFeatures.Add'}
    for d in module.DESIGNS:
        if d['id'][:-1] not in families or not d['scripted']: continue
        with self.subTest(id=d['id']):
            app,_=self.execute(module,d)
            self.assertTrue(any(c[0].startswith(families[d['id'][:-1]]) for c in app.calls))
IsolationTests.test_isolation_calls=test_calls

def test_answers(self):
    from pathlib import Path
    root=REAL.parents[3]
    answers=json.loads((root/'expect.json').read_text())['files']
    spec=json.loads(REAL.read_text())
    ids={'S16','S17'}|{'P'+str(n) for n in range(21,33)}
    for r in spec['recipes']:
        if r['id'] not in ids: continue
        for letter,e in r['expect'].items():
            with self.subTest(id=r['id']+letter):
                self.assertEqual(e,answers[r['id']+letter])
                self.assertGreater(e['volume'],0)
                self.assertIn(e['solids'],(1,2))
                self.assertEqual(e['size'],[b-a for a,b in zip(*e['bbox'])])
    expected = [6000-10*(1-math.pi/4),
                6000-10*7/3*(1-math.pi/4), 6000-(1-math.pi/6)]
    for letter,volume in zip('abc',expected):
        self.assertAlmostEqual(answers['P21'+letter]['volume'],volume)
    for letter,count in zip('abc',(3,6,2)):
        self.assertAlmostEqual(answers['P25'+letter]['volume'],12000-count*20*math.pi)
    volumes={
        'S16': [600,1200,600], 'S17': [200,10*(27+3*math.pi/4)],
        'P22': [5990,5980,6000-10*math.tan(math.pi/6)],
        'P23': [80*math.pi**2]*3, 'P24': [6000,6000,8400,6000],
        'P26': [20000*math.pi,15000*math.pi,10000*math.pi],
        'P27': [6000-17*27*8.5,23*33*11.5-6000,6000-17*27*10],
        'P28': [(900-n*9)*5*math.pi for n in (6,8)],
        'P29': [6250,12250], 'P30': [60000,60000,42000],
        'P31': [10*math.pi,5*math.pi**2,10*math.pi], 'P32': [1000]*3}
    for rid,values in volumes.items():
        for letter,volume in zip('abcd',values):
            with self.subTest(id=rid+letter):
                self.assertAlmostEqual(answers[rid+letter]['volume'],volume)
IsolationTests.test_isolation_answers=test_answers

def test_case_kinds(self):
    spec=json.loads(REAL.read_text())
    rows={r['id']:r for r in spec['recipes']}
    self.assertEqual(rows['P21']['variants']['b']['ops'][-1]['type'],'fillet_variable')
    self.assertIn('dir2',rows['P25']['variants']['b']['ops'][-1])
    self.assertEqual(rows['P30']['variants']['b']['ops'][-1]['params']['method'],'face')
    self.assertEqual(len(rows['P32']['variants']['b']['ops'][-1]['profiles']),3)
    for rid,letter in [('P21','c'),('P24','d')]:
        variant=rows[rid]['variants'][letter]
        self.assertFalse(variant['scripted'])
        self.assertTrue(variant['why_not'])
    # Scripted on Inventor 2016 since builder 2026.12.14.1.
    for rid,letter in [('P25','c'),('P26','c'),('P29','b'),('P31','c'),('P32','c')]:
        self.assertTrue(rows[rid]['variants'][letter]['scripted'])
IsolationTests.test_case_kinds=test_case_kinds

def test_ascending_isolation_series(self):
    from builders.tests.test_spec import booklet_rows
    spec=json.loads(REAL.read_text())
    for series in ('P','S'):
        actual=[r['id'] for r in spec['recipes'] if r['id'].startswith(series)]
        self.assertEqual(actual,sorted(actual,key=lambda rid:int(rid[1:])))
        self.assertEqual(actual,[rid for rid,_,_,_ in booklet_rows('inventor') if rid.startswith(series)])
IsolationTests.test_ascending_isolation_series=test_ascending_isolation_series
