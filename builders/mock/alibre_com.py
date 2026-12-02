"""Recording stand-in for the Alibre Design API call plan (no Alibre needed).

SIGNATURES lists, for every AlibreX member the generated builder calls, its argument count as read from the
installed Alibre Design 28.1.1 (AlibreX.dll interop interfaces, listed through reflection on the test PC). Tests count the arguments
of every call in the generated script (Python, parsed with ast) against this table, so the script cannot drift from the real signatures.
ENUM_ARGS lists the argument positions that are AlibreX enumerations: IronPython does not turn a number into an enum value, so every one of
them must be passed through en(...) (a test checks it).
plan() is the ordered list of those members a design needs; run() is the coverage oracle: it accepts a design when
its whole plan is made of known members and carries the not_scripted reasons through unchanged.
"""
import ast
import re

SIGNATURES = {
    'CreateEmptyPartEx': 3,
    'AddSketch': 3,
    'CreateAtOffsetToPlane': 4,
    'AddRectangle': 4,
    'AddCircle': 3,
    'AddLine': (4, 6),
    'AddCircularArcByCenterStartEnd': 6,
    'AddSketchPoint': 2,
    'AddExtrudedBoss': 15,
    'AddExtrudedCutout': 15,
    'AddRevolvedBoss': 5,
    'AddSimpleHole': 11,
    'AddCounterBoredHole': 13,
    'AddSweptBoss': 10,
    'AddLoftBoss': 11,
    'Add3DSketch': 1,
    'AddVariableRadiusFilletFeature': 5,
    'AddConstantRadiusFilletFeature': 5,
    'AddEdgeChamferFeature': 10,
    'PhysicalProperties': 1,
    'GetExtents': 2,
    'GetCenterOfGravity': 3,
    'SaveAs': 2,
    'ExportAP214': 1,
    'Close': 1,
    'CreateEmptyAssemblyEx': 2,
    'CreateTranslationTransformByXYZ': 3,
    'Occurrences.Add': 2,
    'NewTargetProxy': 2,
    'AddConstraint': 7,
    'AddConstraintEx': 10,
    'CreateTransform': 1,
    'SuppressConstraints': 1,
    'AddConfiguration': 2,
    'OpenFileEx': 2,
    'RegenerateDesign': 1,
    'Save': 0,
    'Delete': 0,
    'NewParameter': 2,
    'PlaceLinearDimension': 2,
}

_OPS = {
    'rect_center': ['AddRectangle'], 'rect_2pt': ['AddRectangle'], 'circle': ['AddCircle'], 'point': ['AddSketchPoint'],
    'line': ['AddLine'], 'arc': ['AddCircularArcByCenterStartEnd'],
}


def _assembly_calls(ops):
    """AlibreX members the assembly steps of an op list call, in order (a subassembly or part file is its own document)."""
    calls = []
    for op in ops:
        if 'subassembly' in op:
            calls += ['CreateEmptyAssemblyEx'] + _assembly_calls(op['subassembly']['ops']) + ['SaveAs', 'ExportAP214', 'Close']
        elif 'part_file' in op:
            calls += ['CreateEmptyPartEx', 'PhysicalProperties']
            for _ in op['part_file']['configurations']:
                calls += ['AddConfiguration', 'RegenerateDesign', 'PhysicalProperties', 'RegenerateDesign', 'PhysicalProperties']
            calls += ['SaveAs', 'Close']
        elif 'insert' in op:
            calls += ['CreateTransform' if 'rotate' in op['insert'] else 'CreateTranslationTransformByXYZ', 'Occurrences.Add']
        elif 'constraint' in op:
            c = op['constraint']
            two = ['NewTargetProxy', 'NewTargetProxy']
            if c['type'] == 'insert':
                calls += two + ['AddConstraint'] + two + ['AddConstraint']
            elif c['type'] in ('angle_limit', 'axis_offset') or (c['type'] == 'flush' and 'limit' in c):
                calls += two + ['AddConstraintEx']
            else:
                calls += two + ['AddConstraint']
        elif 'configuration' in op:
            calls.append('AddConfiguration')
        elif 'suppress_constraint' in op:
            calls.append('SuppressConstraints')
        elif 'reopen' in op:
            calls += ['SaveAs', 'Close', 'OpenFileEx']
        elif 'source_edit' in op:
            calls += ['SaveAs', 'Close', 'OpenFileEx', 'RegenerateDesign', 'Save', 'Close', 'OpenFileEx', 'GetExtents']
    return calls


def plan(design):
    """Ordered AlibreX members one scripted design calls (names only)."""
    ops = design['ops']
    if ops and ops[0]['type'] == 'assembly':
        return ['CreateEmptyAssemblyEx'] + _assembly_calls(ops) + ['SaveAs', 'ExportAP214', 'Close']
    calls = ['CreateEmptyPartEx']
    for op in ops:
        t = op['type']
        if t == 'sketch':
            if isinstance(op.get('plane'), dict) and 'base' in op['plane']:
                calls.append('CreateAtOffsetToPlane')
            calls.append('AddSketch')
            for e in op['entities']:
                calls += _OPS[e['type']]
            if 'width_expression' in op:
                calls.append('PlaceLinearDimension')
        elif t == 'extrude':
            calls.append('AddExtrudedCutout' if op.get('op') == 'cut' else 'AddExtrudedBoss')
        elif t == 'revolve':
            calls.append('AddRevolvedBoss')
        elif t == 'sweep':
            calls.append('AddSweptBoss')
        elif t == 'loft':
            calls.append('AddLoftBoss')
        elif t == 'hole':
            calls += ['AddSketch', 'AddSketchPoint', 'AddCounterBoredHole' if op.get('hole_type') == 'counterbore' else 'AddSimpleHole']
        elif t == 'fillet':
            calls.append('AddConstantRadiusFilletFeature')
        elif t == 'fillet_variable':
            calls.append('AddVariableRadiusFilletFeature')
        elif t == 'chamfer':
            calls.append('AddEdgeChamferFeature')
        elif t == 'app_specific' and op.get('op') == 'sketch3d':
            calls.append('Add3DSketch')
            calls += ['AddLine'] * len(op['params']['entities'])
        elif t == 'app_specific' and op.get('op') == 'appearance':
            pass
        elif t == 'app_specific' and op.get('op') == 'parameter':
            calls.append('NewParameter')
        else:
            raise ValueError('no plan for ' + t)
    return calls + ['PhysicalProperties', 'GetExtents', 'SaveAs', 'ExportAP214', 'Close']


ENUM_ARGS = {
    'PhysicalProperties': (0,), 'AddConstraint': (2,), 'AddConstraintEx': (2, 3), 'AddEdgeChamferFeature': (1,), 'NewParameter': (1,),
    'AddExtrudedBoss': (2, 6), 'AddExtrudedCutout': (2, 6), 'AddSweptBoss': (3,), 'AddLoftBoss': (5,), 'AddCounterBoredHole': (7,), 'AddSimpleHole': (5,),
}


def _member_name(func):
    """'Add' of x.Occurrences.Add is the member 'Occurrences.Add'; any other x.Member is 'Member'."""
    if not isinstance(func, ast.Attribute):
        return None
    if func.attr == 'Add' and isinstance(func.value, ast.Attribute) and func.value.attr == 'Occurrences':
        return 'Occurrences.Add'
    return func.attr


def calls_of(script):
    """[(member, [argument nodes])] for every call of an AlibreX member name (SIGNATURES) in a Python script."""
    out = []
    for node in ast.walk(ast.parse(script)):
        if isinstance(node, ast.Call):
            name = _member_name(node.func)
            if name in SIGNATURES:
                if any(isinstance(a, ast.Starred) for a in node.args):
                    raise ValueError('a starred argument hides the argument count of ' + name)
                out.append((name, node.args))
    return out


def argument_counts(script):
    """{member: set of argument counts} for every SIGNATURES member called as x.Member(...) in the Python script."""
    found = {}
    for name, args in calls_of(script):
        found.setdefault(name, set()).add(len(args))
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
