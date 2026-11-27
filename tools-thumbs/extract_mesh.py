# CC0-1.0. Run inside FreeCAD (generated/freecad/run.sh 1.1.4 tools-thumbs/extract_mesh.py OUTDIR).
# For every fixture in generated/freecad-1.1.4/manifest.json: write OUTDIR/<id>.step (our own CC0 reference STEP) and
# OUTDIR/<id>.mesh.json (triangles for the renderer). Assemblies are the placed parts.
import json, os, sys
import FreeCAD as App, Part, MeshPart
root = os.environ.get('CFR_ROOT') or os.getcwd()
gen = os.path.join(root, 'generated', 'freecad-1.1.4')
out = sys.argv[1]
os.makedirs(out, exist_ok=True)
man = json.load(open(os.path.join(gen, 'manifest.json')))
want = set(sys.argv[2:])

def body_shapes(path):
    d = App.openDocument(path)
    try:
        bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
        if bodies:
            return [b.Shape.copy() for b in bodies if b.Shape and not b.Shape.isNull()]
        tops = [o for o in d.Objects if hasattr(o, 'Shape') and not o.InList and o.Shape and not o.Shape.isNull() and o.Shape.Solids]
        return [o.Shape.copy() for o in tops]
    finally:
        App.closeDocument(d.Name)

def fixture_shapes(f):
    if f['kind'] != 'assembly':
        return body_shapes(os.path.join(gen, f['file']))
    shapes = []
    for p in f['parts']:
        pl = p['placement']; ang, ax = pl['rotation_deg_axis']
        place = App.Placement(App.Vector(*pl['base']), App.Rotation(App.Vector(*ax), ang))
        for s in body_shapes(os.path.join(gen, p['file'])):
            s.Placement = place.multiply(s.Placement); shapes.append(s)
    return shapes

def poly_face(pts):
    V = App.Vector
    return Part.Face(Part.makePolygon([V(*p) for p in pts] + [V(*pts[0])]))

def built_from_text(i):
    """Parts whose recipe text gives every number (booklet D04a, D06a); no FreeCAD fixture exists for them."""
    V = App.Vector
    if i == 'D04a':   # L bracket on XZ extruded y 0..30, hole D6 through the base at (25, 15)
        s = poly_face([(0, 0, 0), (40, 0, 0), (40, 0, 5), (5, 0, 5), (5, 0, 30), (0, 0, 30)]).extrude(V(0, 30, 0))
        return [s.cut(Part.makeCylinder(3, 5, V(25, 15, 0), V(0, 0, 1)))]
    if i == 'D06a':   # plate with a sloped corner on XY, 10 up, hole D10 through at (20, 20)
        s = poly_face([(0, 0, 0), (60, 0, 0), (60, 20, 0), (40, 40, 0), (0, 40, 0)]).extrude(V(0, 0, 10))
        return [s.cut(Part.makeCylinder(5, 10, V(20, 20, 0), V(0, 0, 1)))]

# A-family assemblies that have no FreeCAD fixture: the placed parts, from the placements in the recipe text.
# part, (x, y, z), turn about Z in degrees, mirrored across x = 20
PAIR = [('P01a', (0, 0, 0)), ('P16a', (0, 0, 10))]
A_FAMILIES = {
    'A11': [('P01a', (0, 0, 0), 0), ('P01a', (40, 0, 0), 90)],
    'A12': [('P02a', (0, 0, 0), 0), ('P01a', (60, 0, 0), 0), ('P16a', (60, 0, 10), 0)],
    'A13': [('P02a', (0, 0, 0), 0), ('P01a', (0, 0, 0), 0), ('P16a', (0, 0, 10), 0)],
    'A14': [('P01a', (0, 0, 0), 0), ('P01a', (0, 0, 10), 0)],
    'A15': [('P02a', (0, 0, 0), 0), ('P01a', (0, 0, 0), 0)],
    'A16': [('P01a', (0, 0, 0), 0), ('P01a', (0, 0, 10), 0)],
    'A17': [('P02a', (0, 0, 0), 0), ('P01a', (0, 0, 0), 0)],
    'A18': [('P01a', (0, 0, 0), 0), ('P01a', (0, 0, 10), 0)],
    'A19': [('P01a', (0, 0, -10), 0), ('P16a', (0, 0, 0), 0)],
    'A20': [('P04a', (0, 0, 0), 0), ('P04a', None, 0)],
    'A21': [(p, (x + q[0], 0, q[2]), 0) for x in (0, 40, 80) for p, q in PAIR],
    'A22': [(p, (40 + q[0], 0, q[2]), a) for a in (0, 120, 240) for p, q in PAIR],
    'A23': [('P01a', (0, 0, 0), 0), ('P16a', (40, 0, 0), 0)],
    'A24': [(p, (x + q[0], 0, q[2]), 0) for x in (0, 50) for p, q in PAIR],
    'A25': [('P01a', (0, 0, 0), 0), ('P16a', (0, 0, 10), 0), ('P02a', (60, 0, 0), 0)],
    'A26': [('P01b', (0, 0, 0), 0), ('P16a', (0, 0, 12), 0)],
}

def a_family_shapes(fam):
    V = App.Vector; shapes = []
    for k, (part, base, turn) in enumerate(A_FAMILIES[fam]):
        for sh in body_shapes(os.path.join(gen, part + '.FCStd')):
            if fam == 'A20' and base is None:
                sh = sh.mirror(V(20, 0, 0), V(1, 0, 0))   # the mirror image across x = 20
            elif fam == 'A22':
                sh.Placement = App.Placement(V(0, 0, 0), App.Rotation(V(0, 0, 1), turn)).multiply(App.Placement(V(*base), App.Rotation()).multiply(sh.Placement))   # the pair at (40, 0, 0), turned about the world Z axis
            else:
                sh.Placement = App.Placement(V(*base), App.Rotation(V(0, 0, 1), turn)).multiply(sh.Placement)
            shapes.append(sh)
    return shapes

def write(i, shapes):
    Part.makeCompound(shapes).exportStep(os.path.join(out, i + '.step'))
    tris = []
    for s in shapes:
        m = MeshPart.meshFromShape(Shape=s, LinearDeflection=0.05, AngularDeflection=0.2, Relative=False)
        pts = [[p.x, p.y, p.z] for p in m.Points]
        tris += [[pts[k] for k in fa] for fa in m.Topology[1]]
    json.dump({'id': i, 'tris': tris}, open(os.path.join(out, i + '.mesh.json'), 'w'))

done = []
for fam in A_FAMILIES:
    for v in 'abcd':
        i = fam + v
        if want and i not in want: continue
        try: write(i, a_family_shapes(fam)); done.append(i)
        except Exception as e: print('FAIL', i, e)
for i in ('D04a', 'D06a'):
    if want and i not in want: continue
    shapes = built_from_text(i); comp = Part.makeCompound(shapes)
    comp.exportStep(os.path.join(out, i + '.step'))
    tris = []
    for s in shapes:
        m = MeshPart.meshFromShape(Shape=s, LinearDeflection=0.05, AngularDeflection=0.2, Relative=False)
        pts = [[p.x, p.y, p.z] for p in m.Points]
        tris += [[pts[k] for k in fa] for fa in m.Topology[1]]
    json.dump({'id': i, 'tris': tris}, open(os.path.join(out, i + '.mesh.json'), 'w')); done.append(i)
for f in man['fixtures']:
    if want and f['id'] not in want: continue
    try:
        shapes = fixture_shapes(f)
        if not shapes: raise RuntimeError('no solid shapes')
        comp = Part.makeCompound(shapes)
        comp.exportStep(os.path.join(out, f['id'] + '.step'))
        tris = []
        for s in shapes:
            m = MeshPart.meshFromShape(Shape=s, LinearDeflection=0.05, AngularDeflection=0.2, Relative=False)
            pts = [[p.x, p.y, p.z] for p in m.Points]
            tris += [[pts[i] for i in fa] for fa in m.Topology[1]]
        json.dump({'id': f['id'], 'tris': tris}, open(os.path.join(out, f['id'] + '.mesh.json'), 'w'))
        done.append(f['id'])
    except Exception as e:
        print('FAIL', f['id'], e)
print('DONE', len(done))
