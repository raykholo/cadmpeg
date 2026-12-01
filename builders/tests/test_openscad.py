"""Static OpenSCAD distribution and STL measurement contract; no CAD executable."""
import importlib.util
import json
from pathlib import Path
import re
import struct
import tempfile
import unittest
import contextlib
import io
from unittest.mock import patch

from builders.tests.test_spec import Booklet

ROOT=Path(__file__).resolve().parents[2]
DIST=ROOT/'builders/openscad'
spec=importlib.util.spec_from_file_location('scad_verify',DIST/'verify.py')
verify=importlib.util.module_from_spec(spec)
spec.loader.exec_module(verify)


class OpenSCADTests(unittest.TestCase):
    def test_distribution(self):
        manifest=json.loads((DIST/'expected.json').read_text())
        self.assertEqual(set(manifest),{'schema','units','files'})
        self.assertEqual(manifest['schema'],1)
        self.assertEqual(manifest['units'],{'length':'mm','volume':'mm3','angle':'deg'})
        # Preserve object pairs for the file map to catch duplicate JSON keys.
        pairs=dict(json.loads((DIST/'expected.json').read_text(),object_pairs_hook=list))['files']
        ids=[key for key,_ in pairs]
        self.assertEqual(ids,sorted(set(ids)))
        expected=manifest['files']
        files=sorted(DIST.glob('*.scad'))
        self.assertEqual([p.stem for p in files],ids)
        for path in files:
            row=expected[path.stem]
            self.assertEqual(set(row),{'recipe','twin','rev','scad','volume_mm3','volume_source','bbox_mm','params','fn','curved','edit'})
            self.assertEqual(row['scad'],path.name)
            self.assertEqual(row['recipe']+row['twin'],path.stem)
            text=path.read_text()
            self.assertTrue(text.startswith(f'// recipe {path.stem} r{row["rev"]}, CAD Fixture Recipes, CC0 1.0, purpose-made\n'))
            declarations=re.findall(r'(?m)^([\w$]+) = .+;$',text)
            self.assertEqual(set(declarations),set(row['params']))
            for name in row['params']:
                self.assertRegex(text,rf'(?m)^{re.escape(name)} = .+;$')
            self.assertIn('$fn',row['params'])
            self.assertEqual(row['fn'],row['params']['$fn'] if row['curved'] else None)
            edit=row['edit']
            self.assertEqual(set(edit),{'param','value','volume_mm3','bbox_mm'})
            self.assertIn(edit['param'],row['params'])
            self.assertNotEqual(edit['value'],row['params'][edit['param']])
            self.assertGreater(edit['volume_mm3'],0)
            self.assertEqual(set(edit['bbox_mm']),{'min','max'})
        parser=Booklet();parser.feed((ROOT/'recipes.html').read_text())
        booklet=set()
        for _,rid,_,_,twins in parser.rows:
            booklet.update(rid+v for v in ['a']+re.findall(r'(?:^|\s·\s)([b-z]):\s*',twins))
        exclusions=re.findall(r'^- ([A-Z]\d+[a-z]): .+$',(DIST/'NOT-EXPRESSIBLE.md').read_text(),re.M)
        self.assertEqual(exclusions,sorted(set(exclusions)))
        self.assertFalse(set(exclusions)&set(ids))
        self.assertEqual(set(exclusions),booklet-set(ids))

    def test_expectations_are_copied(self):
        master=json.loads((ROOT/'expect.json').read_text())['files']
        for did,row in json.loads((DIST/'expected.json').read_text())['files'].items():
            reference=master.get(did,{}).get('volume')
            if row['volume_source']=='expect.json-rounded':
                self.assertEqual(row['volume_mm3'],reference)
            elif row['volume_source']=='exact':
                # exact analytic value; expect.json is rounded to 0.01 mm3 / 0.001 mm
                self.assertLessEqual(abs(row['volume_mm3']-reference),0.005,did)
            else:self.assertEqual(row['volume_source'],'derived');self.assertIsNone(reference)
            bbox=master.get(did,{}).get('bbox')
            if bbox and all(v is not None for point in bbox for v in point):
                exact=[row['bbox_mm']['min'],row['bbox_mm']['max']]
                for a,b in zip(exact,bbox):
                    for x,y in zip(a,b):self.assertLessEqual(abs(x-y),0.0005+1e-12,did)

    def test_exact_values_regenerate(self):
        # exact_values.py must reproduce expected.json byte for byte.
        spec=importlib.util.spec_from_file_location('scad_generate',DIST/'generate.py')
        import sys
        sys.path.insert(0,str(DIST))
        try:
            module=importlib.util.module_from_spec(spec);spec.loader.exec_module(module)
            with tempfile.TemporaryDirectory() as tmp,patch.object(module,'OUT',Path(tmp)),contextlib.redirect_stdout(io.StringIO()):
                module.main()
                self.assertEqual((Path(tmp)/'expected.json').read_text(),(DIST/'expected.json').read_text())
        finally:sys.path.remove(str(DIST))

    def test_o07_dimensions_and_edit(self):
        row=json.loads((DIST/'expected.json').read_text())['files']['O07a']
        self.assertEqual(row['params']['length'],80)
        self.assertEqual(row['params']['width'],80)
        self.assertEqual(row['volume_mm3'],32000)
        self.assertEqual(row['edit']['volume_mm3'],81**3/16)
        self.assertNotRegex((DIST/'O07a.scad').read_text(),r'\blen\b')

    def test_no_unexplained_exclusions(self):
        text=(DIST/'NOT-EXPRESSIBLE.md').read_text()
        self.assertNotIn('implementation gap',text)
        for line in text.splitlines():
            if line.startswith('- '):
                self.assertRegex(line,r': (assemblies|sheet metal|drawings|CAM|true fillets|history-only): .+')

    def test_verifier_renders_base_and_edit_and_propagates_failure(self):
        with tempfile.TemporaryDirectory() as tmp:
            here=Path(tmp)
            entry={'recipe':'P01','twin':'a','rev':1,'scad':'P01a.scad',
                   'volume_mm3':1/6,'bbox_mm':{'min':[0,0,0],'max':[1,1,1]},
                   'curved':False,'edit':{'param':'height','value':2,
                   'volume_mm3':1/3,'bbox_mm':{'min':[0,0,0],'max':[1,1,2]}}}
            (here/'P01a.scad').write_text('// mocked renderer input')
            (here/'expected.json').write_text(json.dumps({'schema':1,'units':{'length':'mm','volume':'mm3','angle':'deg'},'files':{'P01a':entry}}))
            seen=[]
            def render(command,**kwargs):
                seen.append(command)
                height=2 if '-D' in command else 1
                triangles=[(0,0,0,0,1,0,1,0,0),(0,0,0,1,0,0,0,0,height),(0,0,0,0,0,height,0,1,0),(1,0,0,0,1,0,0,0,height)]
                data=b'fixture'.ljust(80,b' ')+struct.pack('<I',4)
                data+=b''.join(struct.pack('<12fH',0,0,0,*t,0) for t in triangles)
                Path(command[command.index('-o')+1]).write_bytes(data)
            with patch.object(verify,'HERE',here),patch.object(verify.subprocess,'run',side_effect=render),patch.dict('os.environ',{'OPENSCAD':'flatpak run org.openscad.OpenSCAD'}),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(verify.main(),0)
                self.assertEqual(seen[0][:3],['flatpak','run','org.openscad.OpenSCAD'])
                self.assertIn('height=2',seen[1])
                report=json.loads((here/'verify-report.json').read_text())
                self.assertEqual([r['case'] for r in report],['base','edit'])
                entry['edit']['volume_mm3']=1
                (here/'expected.json').write_text(json.dumps({'schema':1,'units':{'length':'mm','volume':'mm3','angle':'deg'},'files':{'P01a':entry}}))
                self.assertEqual(verify.main(),1)
            with patch.object(verify,'HERE',here),patch.object(verify.subprocess,'run',side_effect=OSError('renderer unavailable')),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(verify.main(),1)
                self.assertTrue(all(not r['pass'] for r in json.loads((here/'verify-report.json').read_text())))

    def test_ascii_and_binary_tetrahedron(self):
        triangles=[(0,0,0,0,1,0,1,0,0),(0,0,0,1,0,0,0,0,1),(0,0,0,0,0,1,0,1,0),(1,0,0,0,1,0,0,0,1)]
        binary=b'solid binary'.ljust(80,b' ')+struct.pack('<I',4)
        binary+=b''.join(struct.pack('<12fH',0,0,0,*t,0) for t in triangles)
        ascii_stl='solid tetra\n'+''.join('facet normal 0 0 0\nouter loop\n'+''.join('vertex %s %s %s\n'%tuple(t[i:i+3]) for i in (0,3,6))+'endloop\nendfacet\n' for t in triangles)+'endsolid tetra\n'
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'test.stl'
            for data in (binary,ascii_stl.encode()):
                path.write_bytes(data)
                volume,bbox=verify.measure(path)
                self.assertAlmostEqual(volume,1/6)
                self.assertEqual(bbox,[[0,0,0],[1,1,1]])
            path.write_text('solid empty\nendsolid empty\n')
            with self.assertRaises(ValueError):verify.measure(path)

if __name__=='__main__':unittest.main()
