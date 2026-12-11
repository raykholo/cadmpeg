"""Recipe spec of the assembly recipes A11 to A26 for FreeCAD, written to builders/spec/recipes/freecad-asm.json.

The recipes are the booklet's A11 to A26 (recipes.html); the Inventor and Fusion builders have their own twins of them,
built from the same expect.json, so nothing is borrowed from those here: FreeCAD gets its own operations.
This file turns each recipe's text into the assembly operations the FreeCAD runtime builds (placements with a turn,
nested subassemblies grounded per level, joints with limits, patterns, a mirror, a file link, a suppressed joint,
a spreadsheet configuration). The expected result of every twin (solids, bounding box, instance placements, free
motion, limits, probe points) is the booklet's answer key, expect.json (assemblies):
the builder checks the file it saved against it, so a wrong construction cannot agree with itself.

Run `python3 builders/gen/freecad_asm_spec.py` to rewrite the JSON; the test suite fails when the file is stale.
"""
import json
from pathlib import Path

SPEC_PATH = Path(__file__).resolve().parents[1] / 'spec' / 'recipes' / 'freecad-asm.json'
EXPECT_PATH = Path(__file__).resolve().parents[2] / 'expect.json'

# A24 is a skip for FreeCAD (recipe text: "Fusion has no flexible subassembly ... FreeCAD has no flexible subassembly").
A24_WHY = ('FreeCAD 1.1 has no flexible subassembly state: a nested Assembly object is either one rigid body of its own '
           '(its parts keep the placements inside it) or its parts are placed in the parent directly; there is no setting '
           'that lets one instance of the same subassembly solve its parts against the parent while another stays rigid '
           '(the AssemblyLink Rigid flag exists only for an assembly linked from another file, and it switches the whole '
           'link, not one instance of a part inside it)')


def ins(name, recipe, at, rot=None, grounded=False, **extra):
    d = {'name': name, 'recipe': recipe, 'at': list(at), 'instance': True}
    if rot:
        d['rot'] = list(rot)
    if grounded:
        d['grounded'] = True
    d.update(extra)
    return {'type': 'assembly', 'insert': d}


def sub(name, at=(0, 0, 0), rot=None, grounded=False, **extra):
    d = {'name': name, 'at': list(at)}
    if rot:
        d['rot'] = list(rot)
    if grounded:
        d['grounded'] = True
    d.update(extra)
    return {'type': 'assembly', 'subassembly': d}


def face(point, normal, component):
    return {'component': component, 'face': {'contains': list(point), 'normal': normal}}


def edge(point, component):
    return {'component': component, 'edge': {'through': list(point)}}


def joint(kind, a, b, base=None, limits=None, axis=None):
    d = {'type': kind, 'a': a, 'b': b}
    if axis:
        d['axis'] = list(axis)
    if base is not None:
        d['base'] = base
    if limits:
        d['limits'] = limits
    return {'type': 'assembly', 'joint': d}


def mate(a, b, offset=0):
    """A planar contact: the Distance joint between two faces (the existing mate relation)."""
    return {'type': 'assembly', 'constraint': {'type': 'mate', 'a': a, 'b': b, 'offset': offset}}


TOP_Z = [0, 0, 10]
BOT_Z = [0, 0, 0]


def design(rid, title, ops, expect, why=''):
    return {'id': rid, 'title': title, 'kind': 'assembly', 'scripted': not why, 'why_not': why, 'ops': ops if not why else [],
            'expect': {}, 'asm_expect': expect[rid]}


def build():
    # A27 is outside FreeCAD's booklet scope; this file covers A11 through A26.
    expect = {k: v for k, v in json.loads(EXPECT_PATH.read_text(encoding='utf-8'))['assemblies'].items() if k != 'A27a'}
    rows = []

    def add(rid, title, ops, why=''):
        rows.append(design(rid, title, ops, expect, why))

    block = ins('block', 'P01a', (0, 0, 0), grounded=True)
    # A11: the same part twice, different placements
    for v, at, rot in (('a', (40, 0, 0), ('Z', 90)), ('b', (40, 0, 20), ('X', 180)), ('c', (40, 0, 0), ('Y', 90))):
        add('A11' + v, 'P01a twice, block2 at %s turned %s %d' % (at, rot[0], rot[1]), [block, ins('block2', 'P01a', at, rot)])
    # A12: nested subassembly, 2 levels
    pair_in = lambda s: [ins('block', 'P01a', (0, 0, 0), grounded=True, **{'in': s}), ins('pin', 'P16a', (0, 0, 10), grounded=True, **{'in': s})]
    ring = ins('ring', 'P02a', (0, 0, 0), grounded=True)
    add('A12a', 'Ring + sub(block, pin) at (60, 0, 0)', [ring, sub('sub', (60, 0, 0))] + pair_in('sub'))
    add('A12b', 'Same, the sub grounded in the top too', [ring, sub('sub', (60, 0, 0), grounded=True)] + pair_in('sub'))
    add('A12c', 'Same as a, the sub turned 90 about Z', [ring, sub('sub', (60, 0, 0), ('Z', 90))] + pair_in('sub'))
    # A13: nested subassembly, 3 levels
    mid = [sub('mid', (0, 0, 0), grounded=True), ins('ring', 'P02a', (0, 0, 0), grounded=True, **{'in': 'mid'}),
           sub('pair', (0, 0, 0), grounded=True, **{'in': 'mid'}),
           ins('block', 'P01a', (0, 0, 0), grounded=True, **{'in': 'mid/pair'}), ins('pin', 'P16a', (0, 0, 10), grounded=True, **{'in': 'mid/pair'})]
    add('A13a', 'mid(ring + pair(block, pin)) grounded at the origin', mid)
    add('A13b', 'Same plus a second instance mid2 at (80, 0, 0) turned 90 about Z',
        mid + [{'type': 'assembly', 'insert': {'name': 'mid2', 'sub_instance': 'mid', 'at': [80, 0, 0], 'rot': ['Z', 90]}}])
    # A14: rigid joint (Fixed): block2's bottom face to block's top face
    fix = lambda at, rot=None: [block, ins('block2', 'P01a', at, rot),
                                joint('fixed', face(TOP_Z, '+Z', 'block'), face(BOT_Z, '-Z', 'block2'))]
    add('A14a', 'block2 on block, Fixed', fix((0, 0, 10)))
    add('A14b', 'block2 shifted 5 along +X inside the joint', fix((5, 0, 10)))
    add('A14c', 'block2 turned 180 about Z', fix((0, 0, 10), ('Z', 180)))
    # A15: turning motion about Z with limits
    ring_edge = edge((30, 0, 0), 'ring')
    block_bottom = face(BOT_Z, '-Z', 'block')
    for v, ang, lim in (('a', 0, [-45, 90]), ('b', 30, [-45, 90]), ('c', 90, [0, 180])):
        add('A15' + v, 'Ring + block free to turn about Z, limits %s, saved at %d' % (lim, ang),
            [ring, ins('block', 'P01a', (0, 0, 0), ('Z', ang) if ang else None),
             joint('revolute', ring_edge, block_bottom, base={'at': [0, 0, 0]}, limits={'rotation_deg': lim}, axis=(0, 0, 1))])
    # A16: slide along X with travel limits
    sx = lambda c: face([10, 0, 5], '+X', c)
    for v, x, lim in (('a', 0, [-20, 20]), ('b', 20, [-20, 20]), ('c', 40, [0, 40])):
        add('A16' + v, 'block2 on block, slides along X %s, saved at %d' % (lim, x),
            [block, ins('block2', 'P01a', (x, 0, 10)),
             joint('slider', sx('block'), sx('block2'), base={'at': [0, 0, 10]}, limits={'travel_mm': lim}, axis=(1, 0, 0))])
    # A17: slide along Z and turn about Z
    for v, z, ang in (('a', 0, 0), ('b', 35, 45)):
        add('A17' + v, 'Ring + block, slide 0..40 and turn about Z, saved at %d / %d deg' % (z, ang),
            [ring, ins('block', 'P01a', (0, 0, z), ('Z', ang) if ang else None),
             joint('cylindrical', ring_edge, block_bottom, base={'at': [0, 0, 0]}, limits={'travel_mm': [0, 40]}, axis=(0, 0, 1))])
    # A18: planar motion: the Distance joint between the touching faces (FreeCAD has no planar limits)
    for v, at, ang in (('a', (0, 0, 10), 0), ('b', (15, 5, 10), 30), ('c', (20, -20, 10), 90)):
        add('A18' + v, 'block2 on block, slides in X and Y and turns about Z, saved at %s / %d deg' % (at, ang),
            [block, ins('block2', 'P01a', at, ('Z', ang) if ang else None),
             mate(face(BOT_Z, '-Z', 'block2'), face(TOP_Z, '+Z', 'block'))])
    # A19: ball: the pin's origin on the origin point
    blk19 = ins('block', 'P01a', (0, 0, -10), grounded=True)
    for v, rot in (('a', None), ('b', ('X', 30)), ('c', ('Y', 45))):
        add('A19' + v, 'Pin held on the origin, turned %s' % (rot,),
            [blk19, ins('pin', 'P16a', (0, 0, 0), rot),
             joint('ball', face(TOP_Z, '+Z', 'block'), face(BOT_Z, '-Z', 'pin'), base={'at': [0, 0, 0]})])
    # A20: mirror
    fil = ins('fillet', 'P04a', (0, 0, 0), grounded=True)
    mir = lambda n, off: {'type': 'assembly', 'mirror': {'component': 'fillet', 'name': 'fillet_m', 'normal': n, 'offset': off}}
    add('A20a', 'P04a mirrored across the plane x = 20', [fil, mir('X', 20)])
    add('A20b', 'P04a mirrored across the plane y = 40', [fil, mir('Y', 40)])
    add('A20c', 'P04a plus the new mirrored part file P04a-mirrored at (40, 0, 0)',
        [fil, {'type': 'assembly', 'insert': {'name': 'fillet_m', 'recipe': 'P04a', 'at': [40, 0, 0], 'instance': True,
                                              'external': 'P04a-mirrored.FCStd', 'mirror_part': 'X'}}])
    # A21, A22: patterns of a subassembly
    def pair(at):
        return [sub('pair#1', at, grounded=True)] + [ins('block', 'P01a', (0, 0, 0), grounded=True, **{'in': 'pair#1'}),
                                                      ins('pin', 'P16a', (0, 0, 10), grounded=True, **{'in': 'pair#1'})]
    lin = lambda n, sp, ax: {'type': 'assembly', 'subpattern': {'component': 'pair#1', 'kind': 'linear', 'count': n, 'spacing': sp, 'axis': ax}}
    add('A21a', 'pair pattern, 3 along +X, spacing 40', pair((0, 0, 0)) + [lin(3, 40, 'X')])
    add('A21b', 'pair pattern, 2 along +X, spacing 25', pair((0, 0, 0)) + [lin(2, 25, 'X')])
    add('A21c', 'pair pattern, 3 along +Y, spacing 40', pair((0, 0, 0)) + [lin(3, 40, 'Y')])
    circ = lambda n, ang: {'type': 'assembly', 'subpattern': {'component': 'pair#1', 'kind': 'circular', 'count': n, 'step_deg': ang, 'axis': 'Z'}}
    add('A22a', 'pair at (40, 0, 0), circular pattern about Z, 3 x 120 degrees', pair((40, 0, 0)) + [circ(3, 120)])
    add('A22b', 'pair at (40, 0, 0), circular pattern about Z, 2 x 180 degrees', pair((40, 0, 0)) + [circ(2, 180)])
    # A23: linked parts
    ext = lambda n, rid, at, f, g=False: ins(n, rid, at, grounded=g, external=f)
    add('A23a', 'block and pin linked from P01a.FCStd and P16a.FCStd',
        [ext('block', 'P01a', (0, 0, 0), 'P01a.FCStd', True), ext('pin', 'P16a', (40, 0, 0), 'P16a.FCStd')])
    add('A23b', 'The link on the pin is broken: a local copy',
        [ext('block', 'P01a', (0, 0, 0), 'P01a.FCStd', True), ext('pin', 'P16a', (40, 0, 0), 'P16a.FCStd'),
         {'type': 'assembly', 'break_link': 'pin'}])
    add('A23c', 'The source of the block edited to 12 high, the link updated',
        [ext('block', 'P01a', (0, 0, 0), 'A23c-P01a.FCStd', True), ext('pin', 'P16a', (40, 0, 0), 'P16a.FCStd'),
         {'type': 'assembly', 'edit_external': {'file': 'A23c-P01a.FCStd', 'height': 12}}])
    add('A24a', 'Flexible subassembly, one instance', [], A24_WHY)
    add('A24b', 'Flexible subassembly, both instances', [], A24_WHY)
    # A25: suppression
    pin_mate = mate(face(BOT_Z, '-Z', 'pin'), face(TOP_Z, '+Z', 'block'))
    base25 = [block, ins('pin', 'P16a', (0, 0, 0)), ins('ring', 'P02a', (60, 0, 0), grounded=True), pin_mate]
    add('A25a', 'block, pin mated on it, ring: nothing suppressed', base25)
    add('A25b', 'The pin suppressed', base25 + [{'type': 'assembly', 'component': 'pin', 'suppressed': True}])
    add('A25c', 'The ring suppressed', base25 + [{'type': 'assembly', 'component': 'ring', 'suppressed': True}])
    add('A25d', 'The pin\'s mate suppressed', base25 + [{'type': 'assembly', 'joint_suppressed': {'a': 'pin', 'b': 'block'}}])
    # A26: a part configuration switched in the assembly (a spreadsheet drives the pad height)
    for v, active, h in (('a', 'Tall', 12), ('b', 'Default', 10)):
        # the answer key names the 12 high block P01b (P01a edited to 12): the part id stamped on the body says so
        extra = {'part_id': 'P01b'} if active == 'Tall' else {}
        add('A26' + v, 'Part with Default (10) and Tall (12) configurations, %s active' % active,
            [ins('block', 'P01a', (0, 0, 0), grounded=True, config={'active': active, 'table': {'Default': 10, 'Tall': 12}}, **extra),
             ins('pin', 'P16a', (0, 0, 0)), mate(face(BOT_Z, '-Z', 'pin'), face([0, 0, h], '+Z', 'block'))])
    ids = [r['id'] for r in rows]
    if len(ids) != 44 or len(set(ids)) != 44 or set(ids) != set(expect):
        raise ValueError('the A11 to A26 spec must cover the 44 twins of the expectation file, built %d' % len(ids))
    return {'schema_version': 1, 'app': 'freecad', 'family': 'A', 'units': 'mm', 'recipes': rows}


def render():
    return json.dumps(build(), indent=1, sort_keys=True) + '\n'


if __name__ == '__main__':
    SPEC_PATH.write_text(render(), encoding='utf-8')
    print(len(build()['recipes']), 'designs written to', SPEC_PATH)
