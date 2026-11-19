"""CC0-1.0. Native reference parts for the Fusion CAM recipes.

Run: generated/freecad/run.sh 1.1.4 generated/freecad/cam.py
Then: generated/freecad/run.sh 1.1.4 generated/freecad/drawings.py --only M01a M07a
Only the two reference parts and their manifest entries are written. CAM data
belongs to the Fusion files and is checked by hand.
"""
import json
import math
import sys
import gen
from gen import App, Gui, Part, V, C


def top_edges(feature, height):
    return ['Edge'+str(i) for i, edge in enumerate(feature.Shape.Edges, 1)
            if all(abs(v.Point.z-height) < 1e-7 for v in edge.Vertexes)]


def build_plate():
    d, b = gen.new_doc('M01')
    base = gen.pad(b, gen.rectangle(gen.sketch(b), -30, -20, 60, 40, True), 15)
    # A rectangular pocket followed by its four vertical R5 fillets gives
    # precisely the rounded sketch profile, with editable native features.
    s = gen.rectangle(gen.sketch(b), -15, -10, 30, 20, True)
    s.AttachmentOffset = App.Placement(V(0, 0, 15), App.Rotation())
    pocket = b.newObject('PartDesign::Pocket', 'Pocket')
    pocket.Profile = s
    pocket.Length = 5
    d.recompute()
    corners = ['Edge'+str(i) for i, edge in enumerate(pocket.Shape.Edges, 1)
               if len(edge.Vertexes) == 2
               and all(abs(abs(v.Point.x)-15) < 1e-7
                       and abs(abs(v.Point.y)-10) < 1e-7 for v in edge.Vertexes)
               and abs(edge.Length-5) < 1e-7]
    assert len(corners) == 4
    fillet = b.newObject('PartDesign::Fillet', 'PocketCorners')
    fillet.Base = (pocket, corners)
    fillet.Radius = 5
    d.recompute()
    for x, y in [(22,14), (-22,14), (-22,-14), (22,-14)]:
        fillet = gen.hole(b, fillet, x, y, 6)
    d.recompute()
    # 36000 - 5*(600 - (4-pi)*25) - 4*pi*3^2*15.
    assert abs(b.Shape.Volume-(33500-665*math.pi)) < 1e-5
    return d


def build_dome():
    d, b = gen.new_doc('M07')
    base = gen.pad(b, gen.rectangle(gen.sketch(b), -30, -20, 60, 40, True), 20)
    edges = top_edges(base, 20)
    assert len(edges) == 4
    fillet = b.newObject('PartDesign::Fillet', 'TopFillet')
    fillet.Base = (base, edges)
    fillet.Radius = 10
    d.recompute()
    # At z=10+t the edge cylinders meet: the section has sides
    # 40+2*sqrt(100-t*t), 20+2*sqrt(100-t*t), for 0<=t<=10.
    # Integral = 24000 + 8000 + 3000*pi + 8000/3.
    assert abs(b.Shape.Volume-(104000/3+3000*math.pi)) < 1e-5
    return d


def main():
    Gui.showMainWindow()
    Gui.getMainWindow().hide()
    sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
    gen.OUT.mkdir(parents=True, exist_ok=True)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetInt('CountBackupFiles', 0)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetBool('SaveThumbnail', False)
    manifest_path = gen.OUT/'manifest.json'
    manifest = json.loads(manifest_path.read_text())
    errors = []
    made = [gen.record_part(builder(), recipe, 'a', None, errors)
            for recipe, builder in [('M01', build_plate), ('M07', build_dome)]]
    if errors:
        raise ValueError('; '.join(errors))
    manifest['fixtures'] = sorted(
        [f for f in manifest['fixtures'] if f['id'] not in ('M01a','M07a')] + made,
        key=lambda f: f['id'])
    manifest_path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False)+'\n')
    print('CAM: 2 reference parts passed', flush=True)


if __name__ == '__main__':
    main()
