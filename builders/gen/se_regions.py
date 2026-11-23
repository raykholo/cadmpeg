"""Closed regions of a sketch that a recipe picks by a point, rebuilt as profiles of their own.

Solid Edge extrudes every closed region of the profile it is given, so a pick of some regions of one sketch is made by
drawing only the wanted region (or the outline of several adjacent regions) as its own profile. The geometry here is
plain planar arithmetic on the recipe's rectangles, circles and straight chords; a sketch it cannot split exactly raises
ValueError with the reason, and the recipe stays not scripted.
"""
import math

EPS = 1e-9


def _rect(e):
    if e['type'] == 'rect_2pt':
        (x1, y1, _), (x2, y2, _) = e['p1'], e['p2']
    else:
        (cx, cy, _), w, h = e['c'], e['w'], e['h']
        x1, y1, x2, y2 = cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2
    return (min(x1, x2), min(y1, y2), max(x1, x2), max(y1, y2))


def _picks(spec):
    items = spec if isinstance(spec, list) else [spec]
    points = []
    for item in items:
        if 'pick' not in item:
            raise ValueError('A region pick needs a point')
        points.append((item['pick'][0], item['pick'][1]))
    return points


def _clean(points):
    """Drop repeated and collinear vertices of a closed polygon."""
    pts = [(round(x, 9), round(y, 9)) for x, y in points]
    changed = True
    while changed and len(pts) > 3:
        changed = False
        for i in range(len(pts)):
            a, b, c = pts[i - 1], pts[i], pts[(i + 1) % len(pts)]
            if a == b or abs((b[0] - a[0]) * (c[1] - b[1]) - (b[1] - a[1]) * (c[0] - b[0])) < EPS:
                del pts[i]
                changed = True
                break
    return pts


def _area(poly):
    return sum(poly[i][0] * poly[(i + 1) % len(poly)][1] - poly[(i + 1) % len(poly)][0] * poly[i][1] for i in range(len(poly))) / 2


def _poly(points, z=0):
    return dict(type='polygon', pts=[[x, y, z] for x, y in points])


def _grid_regions(rects, picks):
    xs = sorted({v for r in rects for v in (r[0], r[2])})
    ys = sorted({v for r in rects for v in (r[1], r[3])})
    nx, ny = len(xs) - 1, len(ys) - 1

    def signature(i, j):
        cx, cy = (xs[i] + xs[i + 1]) / 2, (ys[j] + ys[j + 1]) / 2
        return frozenset(k for k, r in enumerate(rects) if r[0] < cx < r[2] and r[1] < cy < r[3])

    sig = {(i, j): signature(i, j) for i in range(nx) for j in range(ny)}
    chosen = set()
    for px, py in picks:
        cell = None
        for i in range(nx):
            for j in range(ny):
                if xs[i] < px < xs[i + 1] and ys[j] < py < ys[j + 1]:
                    cell = (i, j)
        if cell is None or not sig[cell]:
            raise ValueError('A region pick at (%g, %g) is not inside any closed region of the sketch' % (px, py))
        stack = [cell]
        while stack:
            c = stack.pop()
            if c in chosen:
                continue
            chosen.add(c)
            for d in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                n = (c[0] + d[0], c[1] + d[1])
                if n in sig and n not in chosen and sig[n] == sig[cell]:
                    stack.append(n)
    edges = {}
    for i, j in chosen:
        x1, x2, y1, y2 = xs[i], xs[i + 1], ys[j], ys[j + 1]
        for (a, b), (di, dj) in (((( x1, y1), (x2, y1)), (0, -1)), (((x2, y1), (x2, y2)), (1, 0)), (((x2, y2), (x1, y2)), (0, 1)), (((x1, y2), (x1, y1)), (-1, 0))):
            if (i + di, j + dj) not in chosen:
                if a in edges:
                    raise ValueError('The picked regions touch at a corner only, so one outline cannot be drawn')
                edges[a] = b
    loops = []
    while edges:
        start = next(iter(edges))
        loop, p = [], start
        while True:
            loop.append(p)
            p = edges.pop(p)
            if p == start:
                break
        loops.append(_clean(loop))
    outers = [l for l in loops if _area(l) > 0]
    holes = [l for l in loops if _area(l) < 0]
    profiles = []
    for outer in outers:
        inside = [h for h in holes if _inside(h[0], outer)]
        profiles.append([_poly(outer)] + [_poly(h) for h in inside])
    return profiles


def _inside(point, poly):
    x, y = point
    odd = False
    for i in range(len(poly)):
        (x1, y1), (x2, y2) = poly[i - 1], poly[i]
        if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
            odd = not odd
    return odd


def _nested_regions(rects, circles, picks):
    loops = [dict(kind='rect', r=r, area=(r[2] - r[0]) * (r[3] - r[1])) for r in rects] + [dict(kind='circle', c=c, area=math.pi * c[2] ** 2) for c in circles]

    def holds(outer, inner):
        if outer['kind'] == 'rect':
            r = outer['r']
            if inner['kind'] == 'rect':
                q = inner['r']
                return r[0] <= q[0] and r[1] <= q[1] and q[2] <= r[2] and q[3] <= r[3]
            cx, cy, rad = inner['c']
            return r[0] <= cx - rad and r[1] <= cy - rad and cx + rad <= r[2] and cy + rad <= r[3]
        cx, cy, rad = outer['c']
        pts = [(inner['r'][0], inner['r'][1]), (inner['r'][2], inner['r'][1]), (inner['r'][2], inner['r'][3]), (inner['r'][0], inner['r'][3])] if inner['kind'] == 'rect' else None
        if pts:
            return all(math.hypot(x - cx, y - cy) <= rad for x, y in pts)
        ix, iy, ir = inner['c']
        return math.hypot(ix - cx, iy - cy) + ir <= rad

    def crosses(a, b):
        return not holds(a, b) and not holds(b, a) and overlaps(a, b)

    def overlaps(a, b):
        ba, bb = box(a), box(b)
        return ba[0] < bb[2] and bb[0] < ba[2] and ba[1] < bb[3] and bb[1] < ba[3]

    def box(l):
        if l['kind'] == 'rect':
            return l['r']
        cx, cy, r = l['c']
        return (cx - r, cy - r, cx + r, cy + r)

    for i, a in enumerate(loops):
        for b in loops[i + 1:]:
            if crosses(a, b):
                raise ValueError('The sketch loops cross each other in a way that is not a rectangle and circles nested inside it')
    for i, a in enumerate(loops):
        parents = [j for j, b in enumerate(loops) if j != i and holds(b, a)]
        a['parent'] = min(parents, key=lambda j: loops[j]['area']) if parents else None

    def contains(l, x, y):
        if l['kind'] == 'rect':
            r = l['r']
            return r[0] < x < r[2] and r[1] < y < r[3]
        cx, cy, rad = l['c']
        return math.hypot(x - cx, y - cy) < rad

    chosen = set()
    for x, y in picks:
        owners = [i for i, l in enumerate(loops) if contains(l, x, y)]
        if not owners:
            raise ValueError('A region pick at (%g, %g) is not inside any closed region of the sketch' % (x, y))
        chosen.add(min(owners, key=lambda i: loops[i]['area']))
    boundary = [i for i, l in enumerate(loops) if (i in chosen) != (l['parent'] in chosen)]

    def entity(i):
        l = loops[i]
        if l['kind'] == 'rect':
            r = l['r']
            return _poly([(r[0], r[1]), (r[2], r[1]), (r[2], r[3]), (r[0], r[3])])
        cx, cy, rad = l['c']
        return dict(type='circle', c=[cx, cy, 0], r=rad)

    outers = [i for i in boundary if i in chosen]
    profiles = {i: [entity(i)] for i in outers}
    for i in boundary:
        if i not in chosen:
            up = loops[i]['parent']
            while up is not None and up not in profiles:
                up = loops[up]['parent']
            if up is None:
                raise ValueError('A hole of the picked regions has no outline to belong to')
            profiles[up].append(entity(i))
    return list(profiles.values())


def _union(polys):
    """Outline loops of convex polygons that share whole or partial edges (cancelling the shared parts)."""
    polys = [p if _area(p) > 0 else p[::-1] for p in polys]
    vertices = [v for p in polys for v in p]

    def split(a, b):
        cuts = [(0.0, a), (1.0, b)]
        dx, dy = b[0] - a[0], b[1] - a[1]
        for v in vertices:
            t = ((v[0] - a[0]) * dx + (v[1] - a[1]) * dy) / (dx * dx + dy * dy)
            if EPS < t < 1 - EPS and abs((v[0] - a[0]) * dy - (v[1] - a[1]) * dx) < 1e-7 * math.hypot(dx, dy):
                cuts.append((t, v))
        cuts.sort()
        return [(cuts[i][1], cuts[i + 1][1]) for i in range(len(cuts) - 1)]

    edges = {}
    for p in polys:
        for i in range(len(p)):
            for a, b in split(p[i - 1], p[i]):
                key = (round(a[0], 7), round(a[1], 7)), (round(b[0], 7), round(b[1], 7))
                back = (key[1], key[0])
                if back in edges:
                    del edges[back]
                else:
                    edges[key] = True
    nxt = {}
    for a, b in edges:
        if a in nxt:
            raise ValueError('The picked regions touch at a corner only, so one outline cannot be drawn')
        nxt[a] = b
    loops = []
    while nxt:
        start = next(iter(nxt))
        loop, q = [], start
        while True:
            loop.append(q)
            q = nxt.pop(q)
            if q == start:
                break
        loops.append(_clean(loop))
    return loops


def _chord_regions(rect, chords, picks):
    x1, y1, x2, y2 = rect
    seen, pieces = [], []
    for px, py in picks:
        signs = []
        for (ax, ay), (bx, by) in chords:
            s = (bx - ax) * (py - ay) - (by - ay) * (px - ax)
            if abs(s) < EPS:
                raise ValueError('A region pick lies on a sketch line')
            signs.append(1 if s > 0 else -1)
        if not (x1 < px < x2 and y1 < py < y2):
            raise ValueError('A region pick at (%g, %g) is not inside any closed region of the sketch' % (px, py))
        if signs in seen:
            continue
        seen.append(signs)
        poly = [(x1, y1), (x2, y1), (x2, y2), (x1, y2)]
        for ((ax, ay), (bx, by)), sign in zip(chords, signs):
            def side(p):
                return sign * ((bx - ax) * (p[1] - ay) - (by - ay) * (p[0] - ax))
            out = []
            for i in range(len(poly)):
                p, q = poly[i - 1], poly[i]
                sp, sq = side(p), side(q)
                if sp >= -EPS:
                    out.append(p)
                if (sp > EPS and sq < -EPS) or (sp < -EPS and sq > EPS):
                    t = sp / (sp - sq)
                    out.append((p[0] + t * (q[0] - p[0]), p[1] + t * (q[1] - p[1])))
            poly = out
        poly = _clean(poly)
        if len(poly) < 3 or abs(_area(poly)) < EPS:
            raise ValueError('A picked region of the sketch is empty')
        pieces.append(poly)
    loops = _union(pieces)
    return [[_poly(l)] for l in loops if _area(l) > 0]


def region_profiles(entities, spec):
    """The profiles (each a list of loop entities, outer loop first) that together are the regions picked by spec."""
    picks = _picks(spec)
    real = [e for e in entities if not e.get('construction')]
    rects = [_rect(e) for e in real if e['type'] in ('rect_2pt', 'rect_center')]
    circles = [(e['c'][0], e['c'][1], e['r']) for e in real if e['type'] == 'circle']
    lines = [e for e in real if e['type'] == 'line']
    others = [e for e in real if e['type'] not in ('rect_2pt', 'rect_center', 'circle', 'line')]
    if others or any(e.get('plane') for e in real):
        raise ValueError('Region picks are rebuilt for rectangles, circles and straight chords only')
    if lines:
        if len(rects) != 1 or circles:
            raise ValueError('Region picks split a rectangle by straight chords only')
        return _chord_regions(rects[0], [((l['a'][0], l['a'][1]), (l['b'][0], l['b'][1])) for l in lines], picks)
    if circles:
        return _nested_regions(rects, circles, picks)
    if rects:
        return _grid_regions(rects, picks)
    raise ValueError('The sketch has no closed region')
