"""Independent check of the FreeCAD A11 to A26 assembly files against the shared expectation (expect.json, assemblies).

Run inside FreeCAD, headless:   CHECK_DIR=<folder with the A*.FCStd files> CHECK_EXPECT=<expect json> [CHECK_IDS=A11a,A11b]
                                freecadcmd freecad_asm_v2_check.py
It reads the SAVED files with its own code (no part of the builder is imported): solids, bounding box (with the twin's
tolerance), instance origins and matrices where scored, each instance's part id (the Label2 stamp 'part:<id>' the builder puts on
the body) and grounded flag (a GroundedJoint on its own link), the file links (external_refs), the nesting depth (levels), the pattern
copies, the mirror plane (the two instances are reflections of each other), probe points, the free motion (measured with the solver),
the stored joint limits and whether a mate is suppressed. One line per twin: PASS, FAIL with actual against expected, or SKIP with the reason.
"""
import json
import math
import os
import sys

import FreeCAD as App

ASSEMBLY = 'Assembly::AssemblyObject'


def part_id(obj):
    label = getattr(obj, 'Label2', '') or ''
    return label[5:] if label.startswith('part:') else None


def walk(container, prefix, parent, out, via_link=False, depth=1, ancestors=()):
    """Leaves as dicts. via_link: reached through a link to a subassembly (a copy: never grounded in the top). ancestors: the Assembly objects above (all must be grounded for the leaf to be grounded in the top). depth: Assembly objects deep, top counted."""
    for child in container.Group:
        if child.TypeId == 'App::Link':
            target = child.LinkedObject
            pl = parent.multiply(child.Placement)
            if target is not None and target.TypeId == ASSEMBLY:
                walk(target, prefix + child.Label + '/', pl, out, True, depth + 1, ancestors + (child,))
            else:
                out.append(dict(path=prefix + child.Label, body=target, pl=pl, sup=bool(getattr(child, 'Suppressed', False)), link=child,
                                via_link=via_link, depth=depth, ancestors=ancestors, part=part_id(target),
                                external=target is not None and target.Document.Name != child.Document.Name))
        elif child.TypeId == ASSEMBLY:
            walk(child, prefix + child.Label + '/', parent.multiply(child.Placement), out, via_link, depth + 1, ancestors + (child,))


def matrix(pl):
    cols = [pl.Rotation.multVec(App.Vector(*e)) for e in ((1, 0, 0), (0, 1, 0), (0, 0, 1))]
    return [[cols[c][r] for c in range(3)] for r in range(3)]


def pattern_problems(asm, want):
    """The pattern copies (links labelled 'pattern copy' to the source subassembly), source first, then in label order."""
    copies = [o for o in asm.Group if o.TypeId == 'App::Link' and o.Label2 == 'pattern copy']
    if not copies:
        return ['no pattern copies in the file, expected a %s pattern' % want['kind']]
    src = copies[0].LinkedObject
    pls = [asm.Placement.multiply(src.Placement)] + [asm.Placement.multiply(o.Placement) for o in sorted(copies, key=lambda o: int(o.Label.rsplit('#', 1)[1]))]
    out = []
    if len(pls) != want['count']:
        out.append('pattern has %d instances, expected %d' % (len(pls), want['count']))
    for k, pl in enumerate(pls):
        if want['kind'] == 'linear':
            ex = App.Vector(*[pls[0].Base[i] + k * want['spacing_mm'] * want['direction'][i] for i in range(3)])
            rot_ok = (pl.Rotation.multiply(pls[0].Rotation.inverted())).Angle < 1e-6
        else:
            axis = App.Vector(*[1.0 if c == want['axis'][0].upper() else 0.0 for c in 'XYZ'])
            turn = App.Rotation(axis, k * want['step_deg'])
            ex = turn.multVec(pls[0].Base)
            rot_ok = (pl.Rotation.multiply(turn.multiply(pls[0].Rotation).inverted())).Angle < 1e-6
        if (pl.Base - ex).Length > 0.01 or not rot_ok:
            out.append('pattern copy %d at %s, expected %s' % (k, [round(v, 4) for v in pl.Base], [round(v, 4) for v in ex]))
    return out


def mirror_problems(plane, boxes, tol):
    """boxes: bounding boxes of the two live instances; each is the reflection of the other across the plane ('x = 20')."""
    axis, value = plane.replace(' ', '').split('=')
    a, c = 'xyz'.index(axis), float(value)
    if len(boxes) != 2:
        return ['mirror twin has %d instances, expected 2' % len(boxes)]
    one, two = boxes
    lo, hi = list(one[0]), list(one[1])
    lo[a], hi[a] = 2 * c - one[1][a], 2 * c - one[0][a]
    if any(abs(lo[k] - two[0][k]) > tol or abs(hi[k] - two[1][k]) > tol for k in range(3)):
        return ['the two instances are not mirror images across ' + plane]
    return []


def free_axes(asm):
    doc = asm.Document
    grounded = {o.ObjectToGround.Name for o in doc.Objects if hasattr(o, 'ObjectToGround') and o.ObjectToGround is not None}
    found = {}
    for child in list(asm.Group):
        if child.TypeId not in ('App::Link', ASSEMBLY) or child.Name in grounded or child.Label2 == 'pattern copy' or getattr(child, 'Suppressed', False):
            continue
        p0 = App.Placement(child.Placement.Base, child.Placement.Rotation)
        rot, trans = [], []
        for ax in 'XYZ':
            v = App.Vector(*[1.0 if c == ax else 0.0 for c in 'XYZ'])
            child.Placement = App.Placement(p0.Base + v, p0.Rotation)
            doc.recompute()
            asm.solve()
            doc.recompute()
            if (child.Placement.Base - p0.Base).dot(v) > 0.5:
                trans.append(ax)
            child.Placement = App.Placement(p0.Base, App.Rotation(v, 3.0).multiply(p0.Rotation))
            doc.recompute()
            asm.solve()
            doc.recompute()
            q = child.Placement.Rotation.multiply(p0.Rotation.inverted())
            ang = math.degrees(q.Angle)
            ang = ang if ang < 180 else ang - 360
            if abs(q.Axis.dot(v) * ang) > 1.5:
                rot.append(ax)
            child.Placement = App.Placement(p0.Base, p0.Rotation)
            doc.recompute()
            asm.solve()
            doc.recompute()
        found[child.Label] = (sorted(rot), sorted(trans))
    return found


def joints_of(doc, axis):
    rows = []
    for o in doc.Objects:
        if hasattr(o, 'JointType') and hasattr(o, 'Reference1') and o.Reference1 and o.Reference2:
            lim = {}
            if axis is not None and o.JointType in ('Revolute', 'Slider', 'Cylindrical'):
                z = o.Reference1[0].Placement.multiply(o.Placement1).Rotation.multVec(App.Vector(0, 0, 1))
                s = 1.0 if z.dot(App.Vector(*axis)) > 0 else -1.0
                for key, pre in (('rotation_deg', 'Angle'), ('travel_mm', 'Length')):
                    if getattr(o, 'Enable' + pre + 'Min', False) and getattr(o, 'Enable' + pre + 'Max', False):
                        lo, hi = float(getattr(o, pre + 'Min')), float(getattr(o, pre + 'Max'))
                        lim[key] = [lo, hi] if s > 0 else [-hi, -lo]
            rows.append((o.JointType, bool(getattr(o, 'Suppressed', False)), lim))
    return rows


KIND = {'rigid': 'Fixed', 'revolute': 'Revolute', 'slider': 'Slider', 'cylindrical': 'Cylindrical', 'planar': 'Distance', 'ball': 'Ball'}
STORED = {'Revolute': ('rotation_deg',), 'Slider': ('travel_mm',), 'Cylindrical': ('travel_mm', 'rotation_deg')}


def check(path, exp):
    fails, skips = [], []
    doc = App.openDocument(path)
    try:
        asm = next(o for o in doc.Objects if o.TypeId == ASSEMBLY and not o.getParentGeoFeatureGroup())
        leaves = []
        walk(asm, '', asm.Placement, leaves)
        live = []
        live_leaves = []
        for x in leaves:
            if not x['sup']:
                sh = x['body'].Shape.copy()
                sh.transformShape(x['pl'].toMatrix())
                live.append(sh)
                live_leaves.append(x)
        if len(live) != exp['solids']:
            fails.append('solids %d expected %d' % (len(live), exp['solids']))
        lo, hi = [1e9] * 3, [-1e9] * 3
        for sh in live:
            bb = sh.optimalBoundingBox(False, False)
            for i, (a, b) in enumerate(((bb.XMin, bb.XMax), (bb.YMin, bb.YMax), (bb.ZMin, bb.ZMax))):
                lo[i], hi[i] = min(lo[i], a), max(hi[i], b)
        tol = exp.get('bbox_tol', 0.01)
        for i in range(3):
            if abs(lo[i] - exp['bbox'][0][i]) > tol or abs(hi[i] - exp['bbox'][1][i]) > tol:
                fails.append('bbox %s..%s expected %s..%s (tol %g)' % ([round(v, 4) for v in lo], [round(v, 4) for v in hi], exp['bbox'][0], exp['bbox'][1], tol))
                break
        # cross-check with FreeCAD's own shapes of the top-level children
        top = [c for c in asm.Group if c.TypeId in ('App::Link', ASSEMBLY) and not getattr(c, 'Suppressed', False) and getattr(c, 'Shape', None) is not None and not c.Shape.isNull()]
        if top:
            blo = [min(c.Shape.BoundBox.XMin for c in top), min(c.Shape.BoundBox.YMin for c in top), min(c.Shape.BoundBox.ZMin for c in top)]
            bhi = [max(c.Shape.BoundBox.XMax for c in top), max(c.Shape.BoundBox.YMax for c in top), max(c.Shape.BoundBox.ZMax for c in top)]
            if any(abs(blo[i] - exp['bbox'][0][i]) > max(tol, 0.1) or abs(bhi[i] - exp['bbox'][1][i]) > max(tol, 0.1) for i in range(3)):
                fails.append('FreeCAD link shapes span %s..%s, expected %s..%s' % ([round(v, 3) for v in blo], [round(v, 3) for v in bhi], exp['bbox'][0], exp['bbox'][1]))
        by = {x['path']: (x['pl'], x['sup']) for x in leaves}
        leaf_of = {x['path']: x for x in leaves}
        grounded = {o.ObjectToGround.Name for o in doc.Objects if hasattr(o, 'ObjectToGround') and o.ObjectToGround is not None}
        for inst in exp['instances']:
            if inst['path'] not in by:
                fails.append('missing instance ' + inst['path'])
                continue
            pl, sup = by[inst['path']]
            if bool(inst.get('suppressed')) != sup:
                fails.append('%s suppressed %s expected %s' % (inst['path'], sup, bool(inst.get('suppressed'))))
            leaf = leaf_of[inst['path']]
            if 'part' in inst and leaf['part'] != inst['part']:
                fails.append('%s is part %s expected %s' % (inst['path'], leaf['part'], inst['part']))
            is_grounded = (not leaf['via_link']) and leaf['link'].Name in grounded and all(a.Name in grounded for a in leaf['ancestors'])
            if 'grounded' in inst and is_grounded != bool(inst['grounded']):
                fails.append('%s grounded %s expected %s' % (inst['path'], is_grounded, bool(inst['grounded'])))
            if 'external' in inst and leaf['external'] != bool(inst['external']):
                fails.append('%s external %s expected %s' % (inst['path'], leaf['external'], inst['external']))
            if exp.get('score_t', True) and any(abs(pl.Base[i] - inst['t'][i]) > 0.01 for i in range(3)):
                fails.append('%s at %s expected %s' % (inst['path'], [round(pl.Base[i], 4) for i in range(3)], inst['t']))
            if exp.get('score_R', True) and inst.get('R_scored', True):
                cols = [pl.Rotation.multVec(App.Vector(*e)) for e in ((1, 0, 0), (0, 1, 0), (0, 0, 1))]
                R = [[cols[c][r] for c in range(3)] for r in range(3)]
                if any(abs(R[r][c] - inst['R'][r][c]) > 1e-4 for r in range(3) for c in range(3)):
                    fails.append('%s matrix %s expected %s' % (inst['path'], [[round(v, 5) for v in row] for row in R], inst['R']))
        if len(by) != len(exp['instances']):
            fails.append('%d instances, expected %d' % (len(by), len(exp['instances'])))
        if 'external_refs' in exp and sorted({x['part'] for x in leaves if x['external']}) != sorted(exp['external_refs']):
            fails.append('file links to %s expected %s' % (sorted({x['part'] for x in leaves if x['external']}), sorted(exp['external_refs'])))
        if 'levels' in exp and max([x['depth'] for x in leaves] or [0]) != exp['levels']:
            fails.append('%d assembly levels expected %d' % (max([x['depth'] for x in leaves] or [0]), exp['levels']))
        if 'pattern' in exp:
            fails += pattern_problems(asm, exp['pattern'])
        if 'mirror_plane' in exp:
            boxes = []
            for sh in live:
                bb = sh.optimalBoundingBox(False, False)
                boxes.append(([bb.XMin, bb.YMin, bb.ZMin], [bb.XMax, bb.YMax, bb.ZMax]))
            fails += mirror_problems(exp['mirror_plane'], boxes, tol)
        for x, y, z, want in exp.get('probes', []):
            pt = App.Vector(x, y, z)
            got = any(sh.isInside(pt, 1e-6, True) for sh in live)
            if got != (want == 'in'):
                fails.append('probe %s is %s expected %s' % ([x, y, z], 'in' if got else 'out', want))
        if exp.get('dof_scored', True) and 'free' in exp:
            got = free_axes(asm)
            for name, (rot, trans) in got.items():
                want = exp['free'].get(name, {'rot': [], 'trans': []})
                if rot != sorted(want['rot']) or trans != sorted(want['trans']):
                    fails.append('free %s rot %s trans %s expected %s %s' % (name, rot, trans, sorted(want['rot']), sorted(want['trans'])))
            for name in exp['free']:
                if name not in got:
                    fails.append('free motion of %s not measurable' % name)
        elif not exp.get('dof_scored', True):
            skips.append('DOF recorded, not scored (recipe)')
        if exp.get('joint'):
            typ = KIND[exp['joint']]
            rows = [r for r in joints_of(doc, exp.get('joint_axis')) if r[0] == typ and not r[1]]
            if not rows:
                fails.append('no %s joint' % typ)
            else:
                for key, want in (exp.get('limits') or {}).items():
                    if key not in STORED.get(typ, ()):
                        if want is not None:
                            skips.append('limit %s not stored by FreeCAD (%s joint)' % (key, typ))
                        continue
                    got = rows[0][2].get(key)
                    if (want is None) != (got is None) or (want is not None and any(abs(a - b) > 1e-6 for a, b in zip(got, want))):
                        fails.append('limit %s %s expected %s' % (key, got, want))
        if 'mate_suppressed' in exp:
            any_sup = any(r[1] for r in joints_of(doc, None))
            if bool(exp['mate_suppressed']) != any_sup:
                fails.append('mate suppressed %s expected %s' % (any_sup, bool(exp['mate_suppressed'])))
    finally:
        App.closeDocument(doc.Name)
    return fails, skips


def main():
    folder = os.environ['CHECK_DIR']
    expect = json.load(open(os.environ['CHECK_EXPECT']))['assemblies']
    only = [x for x in os.environ.get('CHECK_IDS', '').split(',') if x]
    for rid in sorted(expect):
        if only and rid not in only:
            continue
        path = os.path.join(folder, rid + '.FCStd')
        if not os.path.exists(path):
            print('CHECK %s SKIP no file' % rid)
            continue
        try:
            fails, skips = check(path, expect[rid])
        except Exception as exc:
            fails, skips = ['check crashed: %r' % exc], []
        print('CHECK %s %s %s' % (rid, 'FAIL' if fails else 'PASS', ' | '.join(fails + (['(' + '; '.join(skips) + ')'] if skips else []))))
    sys.stdout.flush()
    os._exit(0)


main()
