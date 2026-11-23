"""Recording stand-in for the Alibre Design API call plan (no Alibre needed).

SIGNATURES lists, for every AlibreX member the generated builder calls, its argument count as read from the
installed Alibre Design 28.1.1 (alibre-api.dll, IADPartFeatures and friends). Tests count the arguments of every
call in the generated script against this table, so the script cannot drift from the real signatures.
plan() is the ordered list of those members a design needs; run() is the coverage oracle: it accepts a design when
its whole plan is made of known members and carries the not_scripted reasons through unchanged.
"""
import re

SIGNATURES = {
    'CreateEmptyPart': 2,
    'AddSketch': 3,
    'CreateAtOffsetToPlane': 4,
    'AddRectangle': 4,
    'AddCircle': 3,
    'AddSketchPoint': 2,
    'AddExtrudedBoss': 15,
    'AddRevolvedBoss': 5,
    'AddSimpleHole': 11,
    'AddConstantRadiusFilletFeature': 5,
    'AddEdgeChamferFeature': 10,
    'PhysicalProperties': 1,
    'GetExtents': 2,
    'SaveAs': 2,
    'ExportAP214': 1,
    'Close': 1,
}

_OPS = {
    'rect_center': ['AddRectangle'], 'rect_2pt': ['AddRectangle'], 'circle': ['AddCircle'], 'point': ['AddSketchPoint'],
}


def plan(design):
    """Ordered AlibreX members one scripted design calls (names only)."""
    calls = ['CreateEmptyPart']
    for op in design['ops']:
        t = op['type']
        if t == 'sketch':
            if isinstance(op.get('plane'), dict):
                calls.append('CreateAtOffsetToPlane')
            calls.append('AddSketch')
            for e in op['entities']:
                calls += _OPS[e['type']]
        elif t == 'extrude':
            calls.append('AddExtrudedBoss')
        elif t == 'revolve':
            calls.append('AddRevolvedBoss')
        elif t == 'hole':
            calls += ['AddSketch', 'AddSketchPoint', 'AddSimpleHole']
        elif t == 'fillet':
            calls.append('AddConstantRadiusFilletFeature')
        elif t == 'chamfer':
            calls.append('AddEdgeChamferFeature')
        else:
            raise ValueError('no plan for ' + t)
    return calls + ['PhysicalProperties', 'GetExtents', 'SaveAs', 'ExportAP214', 'Close']


def argument_counts(script):
    """{member: set of argument counts} for every SIGNATURES member called as .Member( in a PowerShell script."""
    found = {}
    for name in SIGNATURES:
        for m in re.finditer(r'\.' + name + r'\(', script):
            depth, args, i, seen = 1, 1, m.end(), False
            quote = None
            while depth and i < len(script):
                c = script[i]
                if quote:
                    if c == quote:
                        quote = None
                elif c in '\'"':
                    quote = c
                elif c in '([{':
                    depth += 1
                elif c in ')]}':
                    depth -= 1
                elif c == ',' and depth == 1:
                    args += 1
                if c not in ' \t\n)' or depth > 1:
                    seen = True
                i += 1
            found.setdefault(name, set()).add(args if seen else 0)
    return found


class Application:
    """Marker for the coverage harness; the plan check needs no state."""


def run(designs, app, output):
    rows = []
    for d in designs:
        row = dict(id=d['id'], app='Alibre Design', status='ok', error='', files=[d['id'] + '.AD_PRT', d['id'] + '.step'], seconds=0)
        if 'not_scripted' in d:
            row.update(status='not_scripted', error=d['not_scripted'], files=[])
        else:
            unknown = [c for c in plan(d) if c not in SIGNATURES]
            if unknown:
                row.update(status='failed', error='unknown members ' + ', '.join(unknown), files=[])
        rows.append(row)
    return rows
