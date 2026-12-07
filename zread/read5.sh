#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import csv
import io
import json
import math
import os
from pathlib import Path
import re
import struct
import subprocess

store = Path(os.environ['SE_PRIVATE_DR'])
out = Path('.lane/dr1103c-read2')
out.mkdir(parents=True, exist_ok=True)
binary = str(Path('zread/bin/cadmpeg').resolve())

# Known inputs of the dr1103c builder run (LANE-variants.md).
TAPER_SIDE = {'side1': 1, 'side2': 2, 'side4': 4, 'side5': 5,
              'side1-clear': 1, 'side2-clear': 2, 'side4-clear': 4, 'side5-clear': 5,
              'angle5-side1': 1, 'angle5-side2': 2}
SIDE_CONTROL = {'side1': 'taper', 'side2': 'taper', 'side4': 'taper', 'side5': 'taper',
                'side1-clear': 'base', 'side2-clear': 'base', 'side4-clear': 'base',
                'side5-clear': 'base', 'angle5-side1': 'angle5', 'angle5-side2': 'angle5'}
SIDE_GROUPS = {'radius-taper': ['side1', 'side2', 'side4', 'side5'],
               'clear': ['side1-clear', 'side2-clear', 'side4-clear', 'side5-clear'],
               'angle-taper': ['angle5-side1', 'angle5-side2']}
FROM_DISTANCE_MM = {'planes0': 0.0, 'planes3': 3.0, 'planes6': 6.0}
HEIGHT_MM = 24.0
PITCH_MM = 6.0
TURNS = 4.0
END_PITCH_MM = {'endpitch8': 8.0, 'endpitch10': 10.0}
PITCH_RATIO = {'ratio05': 0.5, 'ratio15': 1.5}
# Helix profile: circle radius 1 mm centred 12 mm from the axis, in a plane through the axis.
# Coaxial rod: radius 11.5 mm, longer than the helix.
PROFILE_RADIUS_MM = 1.0
PROFILE_CENTRE_MM = 12.0
ROD_RADIUS_MM = 11.5
TOLERANCES = [1e-6, 1e-3]

FIELD = 380
FIRST_LIMIT = 296

stems = sorted(set(TAPER_SIDE) | set(SIDE_CONTROL.values()) | set(FROM_DISTANCE_MM)
               | set(END_PITCH_MM) | set(PITCH_RATIO) | {'base'})

class Table:
    def __init__(self, name, header):
        self.file = (out / (name + '.counts.tsv')).open('w')
        self.used = 0
        self.write(header)

    def write(self, row):
        buffer = io.StringIO()
        csv.writer(buffer, delimiter='\t', lineterminator='\n').writerow(row)
        line = buffer.getvalue()
        self.used += len(line.encode())
        if self.used > 900000:
            raise RuntimeError('table limit')
        self.file.write(line)
        self.file.flush()

def yn(value):
    if value is None:
        return 'na'
    return 'yes' if value else 'no'

status = Table('status', ['variant', 'operation', 'status'])
side_tests = Table('taper-side', [
    'control', 'variant', 'u16_le_380_eq_arg', 'bytes_380_381_le_eq_arg',
    'byte_380_eq_arg', 'byte_381_eq_arg', 'u16_be_380_eq_arg', 'u32_380_eq_arg',
    'u16_delta_from_control_eq_arg', 'control_u16_380_zero', 'control_u32_380_zero',
    'variant_u32_names_object', 'object_class', 'object_length',
    'object_has_f64_eq_arg', 'object_last_f64_eq_arg', 'object_has_u32_eq_arg_after_header',
    'control_u32_names_object', 'control_object_class', 'control_object_length'])
side_groups = Table('taper-side-groups', [
    'group', 'saves', 'u16_380_distinct_across_args', 'u16_380_order_matches_args',
    'u32_380_object_classes_equal', 'object_lengths_equal'])
plane_tests = Table('from-plane', [
    'saves', 'f64_21_finite', 'strictly_increasing_with_distance',
    'strictly_decreasing_with_distance', 'constant', 'affine_in_distance_rel_1e-6',
    'eq_distance_mm_rel_1e-6', 'eq_distance_m_rel_1e-6', 'eq_negated_distance_mm_rel_1e-6',
    'eq_negated_distance_m_rel_1e-6'])
pitch_tests = Table('pitch-law', [
    'source', 'family', 'law', 'held', 'rel_tol', 'saves_with_volume', 'law_feasible',
    'ordering_matches', 'difference_ratio_matches', 'absolute_difference_matches'])
volume_source = Table('volume-source', ['source', 'variant', 'volume_readable', 'note'])

def u16(data, at):
    return struct.unpack_from('<H', data, at)[0]

def u32(data, at):
    return struct.unpack_from('<I', data, at)[0]

def extract(stem, path, member):
    try:
        result = subprocess.run([binary, 'inspect', 'extract', str(path), member],
                                capture_output=True, timeout=60)
        status.write([stem, 'extract', result.returncode])
        if result.returncode:
            raise ValueError('extract')
        return result.stdout
    except subprocess.TimeoutExpired:
        status.write([stem, 'extract', 124])
        raise ValueError('timeout')

def load(stem, path):
    data = extract(stem, path, 'PSMcluster0')
    space = extract(stem, path, 'PSMspacemap/0x00000000')
    table = extract(stem, path, 'PSMtypetable')
    assert space[:4] == b'sseg'
    declarations = []
    at = 20
    for _ in range(u16(table, 10)):
        size = u16(table, at + 28)
        declarations.append(table[at + 30:at + 30 + size].rstrip(b'\0'))
        extra = u16(table, at + 30 + size)
        at += 32 + size + extra
    assert table[at:at + 4] == b'ePyT'
    compact = [u16(table, at + 20 + 26 * i + 18)
               for i in range(u16(table, at + 10))]
    at = 12 + 2 * u16(space, 10)
    items = []
    for _ in range(u16(space, 4)):
        items.append((u32(space, at + 2), u32(space, at + 6),
                      u16(space, at + 10) >> 6, u16(space, at + 16)))
        at += 2 + u16(space, at)
    assert at == len(space)
    objects = {}
    for i, (start, ident, form, flags) in enumerate(items):
        end = items[i + 1][0] if i + 1 < len(items) else len(data)
        body = data[start:end]
        assert u16(body, 0) == 0x5151 and u32(body, 4) == ident
        declaration = form
        if not flags & 0x2000 and form < len(compact) and compact[form] != 0xffff:
            declaration = compact[form]
        objects[ident] = (declarations[declaration], body)
    found = []
    for cls, body in objects.values():
        if cls != b'CLSID_JMPart' or len(body) < 136:
            continue
        at = 136 + u32(body, 132)
        if at + 4 > len(body):
            continue
        end = at + 4 + u32(body, at)
        if body[at + 4:end] == b'JMHelixProtrusionFunction\0':
            found.append(body[end:])
    assert len(found) == 1
    return found[0], objects

def class_name(cls):
    return ''.join(c if c.isprintable() else '?' for c in cls.decode('latin-1'))

def target(model, slot):
    tail, objects = model
    if slot + 4 > len(tail):
        return None
    return objects.get(u32(tail, slot))

def close(a, b, tol):
    return abs(a - b) <= tol * max(abs(a), abs(b), 1e-300)

def f64_values(body, start):
    for at in range(start, len(body) - 7):
        yield struct.unpack_from('<d', body, at)[0]

paths = {}
models = {}
for stem in stems:
    found = [p for p in (store / 'native').glob('dr1103c-' + stem + '.*')
             if p.suffix.lower() == '.par']
    status.write([stem, 'save-count', len(found)])
    if len(found) != 1:
        continue
    paths[stem] = found[0]
    try:
        models[stem] = load(stem, found[0])
        status.write([stem, 'parse', 0])
    except (ValueError, AssertionError, IndexError, struct.error, KeyError):
        status.write([stem, 'parse', 2])

# Field 380 against the TaperSide argument.
field = {}
for variant, arg in TAPER_SIDE.items():
    control = SIDE_CONTROL[variant]
    if variant not in models or control not in models:
        status.write([variant, 'taper-side', 125])
        continue
    tail, objects = models[variant]
    ctail, cobjects = models[control]
    if FIELD + 4 > len(tail) or FIELD + 4 > len(ctail):
        status.write([variant, 'taper-side', 126])
        continue
    value16 = u16(tail, FIELD)
    control16 = u16(ctail, FIELD)
    named = target(models[variant], FIELD)
    cnamed = target(models[control], FIELD)
    field[variant] = (value16, None if named is None else class_name(named[0]),
                      None if named is None else len(named[1]))
    has_f64 = last_f64 = has_u32 = None
    if named is not None:
        body = named[1]
        has_f64 = any(v == float(arg) for v in f64_values(body, 8))
        last_f64 = len(body) >= 16 and struct.unpack_from('<d', body, len(body) - 8)[0] == float(arg)
        has_u32 = any(u32(body, at) == arg for at in range(8, len(body) - 3))
    side_tests.write([
        control, variant,
        yn(value16 == arg),
        yn((tail[FIELD] | tail[FIELD + 1] << 8) == arg),
        yn(tail[FIELD] == arg),
        yn(tail[FIELD + 1] == arg),
        yn(struct.unpack_from('>H', tail, FIELD)[0] == arg),
        yn(u32(tail, FIELD) == arg),
        yn((value16 - control16) & 0xffff == arg),
        yn(control16 == 0),
        yn(u32(ctail, FIELD) == 0),
        yn(named is not None),
        '' if named is None else class_name(named[0]),
        -1 if named is None else len(named[1]),
        yn(has_f64), yn(last_f64), yn(has_u32),
        yn(cnamed is not None),
        '' if cnamed is None else class_name(cnamed[0]),
        -1 if cnamed is None else len(cnamed[1])])
    status.write([variant, 'taper-side', 0])

for group, members in SIDE_GROUPS.items():
    present = [m for m in members if m in field]
    if len(present) < 2:
        side_groups.write([group, len(present), 'na', 'na', 'na', 'na'])
        continue
    values = [field[m][0] for m in present]
    args = [TAPER_SIDE[m] for m in present]
    order = all((values[i] < values[j]) == (args[i] < args[j])
                for i in range(len(present)) for j in range(len(present)) if i != j)
    classes = {field[m][1] for m in present}
    lengths = {field[m][2] for m in present}
    side_groups.write([group, len(present), yn(len(set(values)) == len(values)), yn(order),
                       yn(None not in classes and len(classes) == 1),
                       yn(None not in lengths and len(lengths) == 1)])

# Bytes [21, 29) of the first limit object in the FromPlane saves.
plane_values = []
for stem in sorted(FROM_DISTANCE_MM, key=FROM_DISTANCE_MM.get):
    if stem not in models:
        continue
    named = target(models[stem], FIRST_LIMIT)
    if named is None or len(named[1]) < 29:
        status.write([stem, 'from-plane', 126])
        continue
    plane_values.append((FROM_DISTANCE_MM[stem], struct.unpack_from('<d', named[1], 21)[0]))
    status.write([stem, 'from-plane', 0])
if len(plane_values) == 3:
    d = [p[0] for p in plane_values]
    v = [p[1] for p in plane_values]
    finite = all(math.isfinite(x) for x in v)
    affine = finite and v[2] != v[0] and close((v[1] - v[0]) / (v[2] - v[0]),
                                                (d[1] - d[0]) / (d[2] - d[0]), 1e-6)
    def matches(scale):
        return finite and all(close(x, scale * y, 1e-6) if y else abs(x) <= 1e-12
                              for x, y in zip(v, d))
    plane_tests.write([3, yn(finite),
                       yn(finite and v[0] < v[1] < v[2]),
                       yn(finite and v[0] > v[1] > v[2]),
                       yn(finite and v[0] == v[1] == v[2]),
                       yn(affine), yn(matches(1.0)), yn(matches(1e-3)),
                       yn(matches(-1.0)), yn(matches(-1e-3))])
else:
    plane_tests.write([len(plane_values)] + ['na'] * 9)

# Pitch law. A helical sweep of a profile in a plane through the axis has
# volume = turns * 2 pi * (first moment of the profile area about the axis),
# independent of pitch. Union with the rod keeps only the profile part
# outside the rod, so V(save) = V(rod) + turns * K, K below in mm^3 per turn.
def first_moment_outside_rod():
    c, r, a = PROFILE_CENTRE_MM, PROFILE_RADIUS_MM, ROD_RADIUS_MM
    lo, hi = max(a - c, -r), r
    def area(u):
        return u * math.sqrt(r * r - u * u) + r * r * math.asin(u / r)
    def moment(u):
        return -(2.0 / 3.0) * (r * r - u * u) ** 1.5
    return c * (area(hi) - area(lo)) + (moment(hi) - moment(lo))
PER_TURN = 2.0 * math.pi * first_moment_outside_rod()

def turns_constant(held, variant):
    return TURNS

def turns_linear_end_pitch(held, variant):
    if held == 'turns':
        return TURNS
    end = END_PITCH_MM.get(variant)
    if end is None:
        end = PITCH_MM * PITCH_RATIO[variant]
    return 2.0 * HEIGHT_MM / (PITCH_MM + end)

def turns_ratio_per_turn(held, variant):
    if held == 'turns':
        return TURNS
    ratio = PITCH_RATIO.get(variant)
    if ratio is None:
        ratio = END_PITCH_MM[variant] / PITCH_MM
    if ratio == 1.0:
        return HEIGHT_MM / PITCH_MM
    inner = 1.0 + HEIGHT_MM * (ratio - 1.0) / PITCH_MM
    if inner <= 0.0:
        return None
    return math.log(inner) / math.log(ratio)

def turns_ratio_continuous(held, variant):
    if held == 'turns':
        return TURNS
    ratio = PITCH_RATIO.get(variant)
    if ratio is None:
        ratio = END_PITCH_MM[variant] / PITCH_MM
    if ratio == 1.0:
        return HEIGHT_MM / PITCH_MM
    inner = 1.0 + HEIGHT_MM * math.log(ratio) / PITCH_MM
    if inner <= 0.0:
        return None
    return math.log(inner) / math.log(ratio)

LAWS = {'constant-pitch': turns_constant,
        'linear-start-to-end-pitch': turns_linear_end_pitch,
        'pitch-times-ratio-per-turn': turns_ratio_per_turn,
        'pitch-times-ratio-continuous': turns_ratio_continuous}
FAMILIES = {'end-pitch': sorted(END_PITCH_MM, key=END_PITCH_MM.get),
            'pitch-ratio': sorted(PITCH_RATIO, key=PITCH_RATIO.get)}

def find_volume(value):
    found = []
    def walk(node, key=None):
        if isinstance(node, dict):
            for k, child in node.items():
                if k == 'volume':
                    number = scalar(child)
                    if number is not None:
                        found.append(number)
                        continue
                walk(child, k)
        elif isinstance(node, list):
            for child in node:
                walk(child, key)
    def scalar(node):
        if isinstance(node, (int, float)) and not isinstance(node, bool):
            return float(node)
        if isinstance(node, dict) and 'value' in node:
            return scalar(node['value'])
        return None
    walk(value)
    return found

def measure_volumes():
    volumes = {}
    for stem in ['base'] + [s for f in FAMILIES.values() for s in f]:
        if stem not in paths:
            volume_source.write(['measure', stem, 'no', 'no save'])
            continue
        try:
            result = subprocess.run([binary, 'measure', str(paths[stem]), '--json'],
                                    capture_output=True, timeout=600)
        except subprocess.TimeoutExpired:
            volume_source.write(['measure', stem, 'no', 'timeout'])
            continue
        try:
            found = find_volume(json.loads(result.stdout))
        except ValueError:
            volume_source.write(['measure', stem, 'no', 'exit %d, no JSON' % result.returncode])
            continue
        if len(found) == 0:
            volume_source.write(['measure', stem, 'no', 'exit %d, no measured volume' % result.returncode])
        elif len(set(found)) > 1:
            volume_source.write(['measure', stem, 'no', '%d distinct volumes' % len(set(found))])
        else:
            volume_source.write(['measure', stem, 'yes', ''])
            volumes[stem] = found[0]
    return volumes

def log_volumes():
    logs = [p for p in store.rglob('*') if p.is_file() and p.suffix.lower() in ('.log', '.txt')]
    pattern = re.compile(r'REOPEN dr1103c-([a-z0-9-]+)\.par VOLUME_mm3=([-+0-9.eE]+)')
    volumes = {}
    seen = 0
    for path in logs:
        try:
            text = path.read_text(errors='replace')
        except OSError:
            continue
        if 'dr1103c-' not in text:
            continue
        seen += 1
        for match in pattern.finditer(text):
            volumes.setdefault(match.group(1), set()).add(float(match.group(2)))
    result = {}
    for stem in ['base'] + [s for f in FAMILIES.values() for s in f]:
        values = volumes.get(stem, set())
        if len(values) == 1:
            result[stem] = values.pop()
            volume_source.write(['builder-log', stem, 'yes', '%d logs' % seen])
        else:
            volume_source.write(['builder-log', stem, 'no',
                                 '%d logs, %d values' % (seen, len(values))])
    return result

def order_signs(values, tol):
    signs = []
    for i in range(len(values)):
        for j in range(i + 1, len(values)):
            a, b = values[i], values[j]
            signs.append(0 if close(a, b, tol) else (1 if a < b else -1))
    return signs

def compare(source, volumes):
    for family, members in FAMILIES.items():
        stems_used = ['base'] + members
        observed = [volumes.get(s) for s in stems_used]
        complete = None not in observed
        for law, turns in LAWS.items():
            for held in ('height', 'turns'):
                predicted_turns = [TURNS] + [turns(held, s) for s in members]
                feasible = None not in predicted_turns
                for tol in TOLERANCES:
                    row = [source, family, law, held, tol,
                           sum(v is not None for v in observed), yn(feasible)]
                    if not complete or not feasible:
                        pitch_tests.write(row + ['na', 'na', 'na'])
                        continue
                    predicted = [t * PER_TURN for t in predicted_turns]
                    ordering = order_signs(observed, tol) == order_signs(predicted, 1e-12)
                    od = [v - observed[0] for v in observed[1:]]
                    pd = [v - predicted[0] for v in predicted[1:]]
                    if all(abs(x) <= tol * abs(observed[0]) for x in od) and all(abs(x) <= 1e-12 for x in pd):
                        ratio = True
                    elif abs(od[1]) > tol * abs(observed[0]) and abs(pd[1]) > 1e-12:
                        ratio = close(od[0] / od[1], pd[0] / pd[1], tol)
                    else:
                        ratio = False
                    absolute = all(abs(x - y) <= tol * abs(observed[0]) for x, y in zip(od, pd))
                    pitch_tests.write(row + [yn(ordering), yn(ratio), yn(absolute)])

compare('measure', measure_volumes())
compare('builder-log', log_volumes())
PY
