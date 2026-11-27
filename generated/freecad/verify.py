"""CC0-1.0. Verify saved geometry, native history, joints, and relative links.

Edits and solver perturbations are confined to memory. Relocation copies live
under generated/.tmp/. No original fixture is saved by this script.
"""
import hashlib
import json
import math
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

import gen
from gen import App, Gui, V

def verify_in_process(selected_family=None, selected_variant=None, manifest_path=None):
    if selected_family is None or selected_family in ('P15', 'F11') or selected_family.startswith(('A', 'M')):
        App.ParamGet('User parameter:BaseApp/Preferences/General').SetString('AutoloadModule', 'PartDesignWorkbench')
        Gui.showMainWindow()
        Gui.getMainWindow().hide()
        sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
    addon_path, addon_version = gen.sheetmetal_installation()
    if tuple(map(int, App.Version()[:2])) >= (1, 0):
        import Assembly
    manifest = json.loads((Path(manifest_path) if manifest_path else gen.OUT/'manifest.json').read_text())
    assert manifest['schema'] == 1
    assert manifest['freecad']['build'] == ' '.join(App.Version())
    if selected_family is None or selected_family.startswith('S'):
        assert manifest['freecad']['addons']['SheetMetal'] == addon_version
    by_id = {f['id']: f for f in manifest['fixtures']}
    assert len(by_id) == len(manifest['fixtures'])
    import more
    import more_f
    all_ids = {r+v for r, variants in gen.twins('PASFN').items() for v in variants}
    # The X, E and W recipes the generator scripts (more.RECIPES); the booklet's other X, E and W recipes are not in the set.
    all_ids |= {r+v for series in 'XEW' for r, variants in gen.twins(series).items() if r in more.RECIPES for v in variants}
    # The legacy sets predate the two design-only CAM references.
    if any(ident.startswith('M') for ident in by_id):
        all_ids.update({'M01a', 'M07a'})
    omitted = {ident for ident in all_ids if any(ident == o['recipe'] or ident.startswith(o['recipe'])
                                               for o in manifest['not_made'])}
    assert set(by_id).isdisjoint(omitted), 'a fixture is both made and omitted'
    if manifest_path and selected_family:
        family_ids = {ident for ident in all_ids if ident[:3] == selected_family
                      and (not selected_variant or ident[-1] == selected_variant)}
        assert family_ids <= set(by_id) | omitted, 'unaccounted family variants'
    else:
        assert set(by_id) | omitted == all_ids, 'unaccounted booklet variants'
        assert {p.stem for p in gen.OUT.glob('*.FCStd')} == set(by_id), 'extra or missing native files'

    # Compare the existing P files with the merged baseline, without writing .git.
    p_digests = {}
    for p in sorted(gen.OUT.glob('P[0-9][0-9][a-z].FCStd')):
        if selected_family and not p.stem.startswith(selected_family):
            continue
        relative = p.relative_to(gen.ROOT).as_posix()
        result = subprocess.run(['git', '-C', str(gen.ROOT), 'show', 'HEAD:'+relative], capture_output=True)
        if result.returncode == 0:
            assert p.read_bytes() == result.stdout, p.name+': P content differs from HEAD'
        p_digests[p.name] = hashlib.sha256(p.read_bytes()).hexdigest()


    def sheet_value(obj, name):
        normalize = lambda s: s.replace(' ', '').replace('_', '').lower()
        prop = next(p for p in obj.PropertiesList if normalize(p) == normalize(name))
        return getattr(obj, prop)


    def reference_files(path):
        with zipfile.ZipFile(path) as archive:
            assert archive.testzip() is None
            root = ET.fromstring(archive.read('Document.xml'))
        files = {node.attrib['file'] for node in root.iter() if node.attrib.get('file', '').endswith('.FCStd')}
        assert files, path.name+': no external file links'
        assert all(not Path(file).is_absolute() and '/' not in file and '\\' not in file for file in files), files
        return files


    def verify_assembly(d, fixture):
        ident = fixture['id']
        gen.solve_a(d, ident)
        actual = gen.measure_a(d)
        assert actual == (fixture['parts'], fixture['joints'], fixture['measured']), ident+': saved assembly differs'
        assert not gen.a_checks(d, ident), (ident, gen.a_checks(d, ident))
        assert not gen.metric_checks(actual[2], gen.KEY.get(ident, {}))
        assert reference_files(gen.OUT/fixture['file']) == {p['file'] for p in fixture['parts']}
        for link in gen.assembly_links(d):
            source = link.LinkedObject
            assert source.Document.FileName
            assert not gen.metric_checks(gen.shape_measure(source.Shape), gen.KEY[source.Document.Label])
        for joint in gen.joint_objects(d):
            if 'JointType' not in joint.PropertiesList:
                continue
            assert joint.JointType in [j['kind'] for j in fixture['joints']]
            assert len(joint.Reference1[1]) == len(joint.Reference2[1]) == 2
            for obj, refs in [joint.Reference1, joint.Reference2]:
                assert obj.getSubObject(refs[0]) is not None
            limits = gen.joint_limits(joint)
            assert limits is None or (set(limits) == {'min', 'max', 'unit'} and limits['unit'] in ('mm', 'deg'))
        # The solver must restore the recipe relationship after a displacement.
        moving = gen.assembly_links(d)[1]
        if fixture['recipe'] in ('A02', 'A03'):
            moving.Placement.Base += V(0, 0, 7)
            gen.solve_a(d, ident)
            assert not gen.a_checks(d, ident), ident+': distance joint did not solve'
        elif fixture['recipe'] == 'A04':
            moving.Placement.Rotation = App.Rotation(V(1, 0, 0), 22)
            gen.solve_a(d, ident)
            assert not gen.a_checks(d, ident), ident+': angle joint did not solve'
        elif fixture['recipe'] == 'A06':
            moving.Placement = App.Placement(V(0, 0, 15), App.Rotation(V(0, 1, 0), 65))
            gen.solve_a(d, ident)
            assert not gen.a_checks(d, ident), ident+': tangent joint did not solve'
        elif fixture['recipe'] == 'A05':
            moving.Placement.Base = V(3, 4, 19)
            gen.solve_a(d, ident)
            assert not gen.a_checks(d, ident), ident+': insert joint did not solve'


    for fixture in manifest['fixtures']:
        ident = fixture['id']
        if selected_family and fixture['recipe'] != selected_family:
            continue
        if selected_variant and fixture['variant'] != selected_variant:
            continue
        d = App.openDocument(str(gen.OUT/fixture['file']), hidden=True)
        assert d.License == 'CC0-1.0', ident+': license metadata'
        assert d.LicenseURL == 'https://creativecommons.org/publicdomain/zero/1.0/'
        if fixture['kind'] == 'assembly':
            verify_assembly(d, fixture)
            gen.close_documents()
            print(ident, 'assembly verified', flush=True)
            continue
        d.recompute(None, True)
        module = gen.n_module(fixture['recipe']) if ident.startswith('N') else None
        newer = fixture['recipe'] in more.RECIPES or fixture['recipe'] in more_f.F_RECIPES or ident == 'F20d'
        measurer = more.measure_more if newer else gen.measure if ident.startswith('P') else gen.measure_part
        measured = measurer(d, ident) if newer else measurer(d)
        if module:
            assert not gen.n_count_checks(measured, fixture['expected']), ident+': expected counts differ'
        assert measured == fixture['measured'], ident+': saved measurement differs from manifest'
        checker = gen.sheet_checks if ident.startswith('S') else gen.extended_checks
        if module:
            checker = getattr(module, 'checks', checker)
        misses = more.check_more(d, measured, more.wanted_for(ident), ident) if newer else checker(d, measured, gen.KEY.get(ident, {}), ident)
        assert not misses, (ident, misses)
        bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
        if not newer and (not module or not hasattr(module, 'checks')):
            assert len(bodies) == (2 if ident in ('F16b', 'F16c') else 1), ident
        assert all(s['dof'] == 0 for s in measured['sketches']), ident
        if fixture['recipe'] == 'N18':
            assert {b.Name for b in bodies} == {'Body', 'ResultBody'}, ident
            assert all(b.Visibility for b in bodies), ident+': both Bodies must remain visible'
            assert d.Reference.TypeId == 'PartDesign::SubShapeBinder' and not d.Reference.Visibility, ident
            assert set(measured['result_objects']) == {'Body', 'ResultBody'}, ident
            assert measured['solids'] == 2, ident+': source and result must each count once'
        for body in bodies:
            for o in body.Group:
                assert o.TypeId != 'PartDesign::Feature', ident+': static solid replacement'
                if ident.startswith('S') and o.TypeId == 'PartDesign::FeaturePython':
                    assert o.Proxy and type(o.Proxy).__module__.startswith('SheetMetal'), ident+': missing native add-on proxy'
        if fixture['twin_of'] and ident.startswith('P'):
            a = by_id[fixture['twin_of']]['measured']
            assert a['features'] == measured['features'], ident+': twin feature tree differs'
            assert a['sketches'] == measured['sketches'], ident+': twin sketch structure differs'
        if ident == 'P04c':
            assert d.getObject('Fillet').Radius.Value == 2
            assert len(d.getObject('Fillet').Base[1]) == 2
        if ident in ('P12a', 'F02a'):
            d.getObject('Parameters').set('B1', '26 mm')
            d.recompute(None, True)
            box = bodies[0].Shape.copy().cleaned().BoundBox
            assert abs(box.XLength-26) < 1e-7 and abs(box.ZLength-13) < 1e-7
            assert abs(bodies[0].Shape.Volume-10140) < 1e-6
        if ident in ('P07a', 'F05a'):
            d.getObject('LinearPattern').Occurrences = 5
            d.recompute(None, True)
            assert abs(bodies[0].Shape.Volume-(12000-10*math.pi*2**2*5)) < 1e-6
            assert bodies[0].Tip.State == ['Up-to-date']
        if ident.startswith('F04'):
            h = d.getObject('Hole')
            if ident[-1] in 'ce':
                assert h.DepthType == 'Dimension' and abs(h.Depth.Value-6) < 1e-8
                assert h.DrillPoint == ('Angled' if ident[-1] == 'e' else 'Flat')
        if ident.startswith('F13'):
            helix = d.getObject('AdditiveHelix')
            assert helix.LeftHanded == ident.endswith('b')
            assert abs(helix.Pitch.Value-5) < 1e-8 and abs(helix.Turns-4) < 1e-8
            ideal = math.pi * 4 * math.hypot(20*math.pi, 5)
            assert abs(measured['volume_mm3']-ideal)/ideal < gen.TOL['volume_rel']
            if ident.endswith('b'):
                assert abs(measured['volume_mm3']-by_id['F13a']['measured']['volume_mm3'])/ideal < gen.TOL['volume_rel']
        if ident in ('F14b', 'F14d'):
            sketch = next(o for o in d.Objects if o.TypeId == 'Sketcher::SketchObject')
            sketch.setDatum('point_x', App.Units.Quantity('6 mm'))
            d.recompute(None, True)
            box = bodies[0].Shape.copy().cleaned().BoundBox
            assert abs(box.XMin-(6 if ident.endswith('b') else 2)) < 1e-6, ident+': primitive lost its sketch point'
        if ident.startswith('F16') and ident[-1] in 'defgh':
            p = d.getObject('DatumPlane')
            if ident[-1] == 'd':
                assert abs(math.degrees(p.Placement.Rotation.multVec(V(0, 0, 1)).getAngle(V(0, 0, 1)))-30) < .01
                assert abs(p.Placement.Base.y-15) < 1e-6
            elif ident[-1] in 'eh':
                assert abs(p.Placement.Base.z-5) < 1e-6
            elif ident[-1] == 'f':
                assert abs(abs(p.Placement.Base.y)-10) < 1e-6
            elif ident[-1] == 'g':
                normal = p.Placement.Rotation.multVec(V(0, 0, 1))
                assert all(abs(normal.dot(V(*point)-p.Placement.Base)) < 1e-6 for point in [(-10, -15, 10), (10, -15, 10), (10, 15, 0)])
        if ident.startswith('F18') and ident[-1] != 'a':
            origin = d.getObject('JointOrigin')
            target = V(5, 5, 10) if ident[-1] == 'c' else V(0, 0, 15) if ident[-1] == 'd' else V(0, 0, 5) if ident[-1] == 'f' else V(0, 0, 10)
            assert (origin.Placement.Base-target).Length < 1e-6
            if ident[-1] == 'd': assert abs(math.degrees(origin.Placement.Rotation.Angle)-45) < 1e-6
            if ident[-1] == 'e': assert d.getObject('JointOrigin001').Placement.Base.Length < 1e-6
        if ident == 'F20b':
            assert d.getObject('Pad').Type == 'UpToFace'
        if ident == 'F24a':
            assert bodies[0].AllowCompound and d.getObject('BodyPattern').TransformMode == 'Whole shape'
            assert measured['solids'] == 3
        if ident.startswith('S'):
            rules = d.getObject('SheetRules')
            assert rules and abs(rules.get('B2').Value-1) < 1e-8
            assert abs(float(rules.get('B3'))-.44) < 1e-8
            assert abs(rules.get('B4').Value-.5) < 1e-8
            if ident.startswith('S02'):
                bend = d.getObject('Bend')
                assert abs(gen.quantity(sheet_value(bend, 'radius'))-1) < 1e-8
                if ident == 'S02d': assert sheet_value(bend, 'LengthSpec') == 'Inner Sharp'
                if ident == 'S02e': assert sheet_value(bend, 'BendType') == 'Material Outside'
                if ident in ('S02f', 'S02g'):
                    target = (20, 70) if ident.endswith('f') else (10, 70)
                    faces = [face for face in bodies[0].Shape.Faces
                             if face.BoundBox.ZLength > 3 and face.BoundBox.YLength < 1e-6]
                    assert faces and all(abs(face.BoundBox.XMin-target[0]) < .01
                                         and abs(face.BoundBox.XMax-target[1]) < .01 for face in faces), ident+': flange width placement'
            if ident.startswith('S11'):
                assert bool(sheet_value(d.getObject('Bend'), 'unfold')) == ident.endswith('a')
            if ident in ('S05a', 'S13d'):
                assert d.getObject('FlatPattern') and bodies[0].Tip == bodies[0].FoldedTip
                assert not d.getObject('FlatPattern').Visibility
        assert all(o.DoF == 0 for o in d.Objects if o.TypeId == 'Sketcher::SketchObject'), ident+': an auxiliary sketch is not constrained'
        if gen.KEY.get(ident, {}).get('differs_from'):
            base_id = fixture['recipe'] + gen.KEY[ident]['differs_from']
            assert measured != by_id[base_id]['measured'], ident+': required difference is absent'
        gen.close_documents()
        print(ident, 'part verified', flush=True)

    # Move copies to another folder, close every source document, and reopen the
    # copied assemblies. This checks actual relative-link resolution after a move.
    assemblies = [f for f in manifest['fixtures'] if f['kind'] == 'assembly'
                  and (not selected_family or f['recipe'] == selected_family)
                  and (not selected_variant or f['variant'] == selected_variant)]
    if assemblies:
        with tempfile.TemporaryDirectory(prefix='relocated assembly ', dir=str(gen.ROOT/'generated/.tmp')) as temp:
            temp = Path(temp)
            for fixture in assemblies:
                shutil.copyfile(gen.OUT/fixture['file'], temp/fixture['file'])
                for part in fixture['parts']:
                    shutil.copyfile(gen.OUT/part['file'], temp/part['file'])
            for fixture in assemblies:
                d = App.openDocument(str(temp/fixture['file']), hidden=True)
                gen.solve_a(d, fixture['id'])
                assert not gen.a_checks(d, fixture['id'])
                for link in gen.assembly_links(d):
                    assert Path(link.LinkedObject.Document.FileName).parent.resolve() == temp.resolve(), fixture['id']+': external link escaped relocation folder'
                assert gen.measure_a(d) == (fixture['parts'], fixture['joints'], fixture['measured'])
                gen.close_documents()

    assert all(hashlib.sha256((gen.OUT/name).read_bytes()).hexdigest() == digest for name, digest in p_digests.items())
    print(gen.VERSION+': all saved fixtures, solver perturbations, relative-link relocation, parameters, colours, and P bytes verified', flush=True)


def main():
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--only-family')
    parser.add_argument('--only-variant')
    parser.add_argument('--manifest', help='Partial manifest for an isolated --only-family run')
    options = parser.parse_args()
    if options.manifest and not options.only_family:
        parser.error('--manifest requires --only-family')
    if options.only_family:
        verify_in_process(options.only_family, options.only_variant, options.manifest)
        return
    manifest = json.loads((gen.OUT/'manifest.json').read_text())
    jobs = sorted({(f['recipe'], f['variant'] if f['recipe'] == 'A01' else '') for f in manifest['fixtures']})
    scratch = Path(tempfile.mkdtemp(prefix='verify-'+gen.VERSION+'-', dir=str(gen.ROOT/'generated/.tmp')))
    before = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in gen.OUT.glob('P[0-9][0-9][a-z].FCStd')}
    errors = []
    for recipe, variant in jobs:
        arguments = ['--only-family', recipe]
        if variant:
            arguments += ['--only-variant', variant]
        try:
            gen.run_worker(Path(__file__), arguments, scratch/(recipe+variant+'.log'))
            print(recipe+variant+': verified', flush=True)
        except Exception as exc:
            errors.append(recipe+variant+': '+str(exc))
            print(errors[-1], flush=True)
    assert all(hashlib.sha256((gen.OUT/name).read_bytes()).hexdigest() == value for name, value in before.items())
    if errors:
        raise RuntimeError('Fixture verification failed:\n'+'\n'.join(errors))
    print(gen.VERSION+': every saved fixture verified, including relocation and unchanged P bytes', flush=True)


if __name__ == '__main__':
    main()
