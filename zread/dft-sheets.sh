#!/usr/bin/env bash
set -euo pipefail
cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.."
exec python3 - <<'PY'
import collections
import csv
import json
import math
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile

OUT = Path('.lane/dft-b')
BIN = Path('zread/bin/cadmpeg').resolve()
ROLES = 'base sheet-a4 sheet-a2 sheet-ansi-b scale-2 scale-5 move proj-right proj-top proj-3 first-angle section detail note 2sheets rot repeat-a repeat-b'.split()
CLASSES = ('JSheet Object', 'JSheets Object', 'SheetView', 'CLSID_JSheetGroup',
           'CLSID_JBackgroundSheetWrapper', 'View Set Object')
PAIRS = [('base', role) for role in ('sheet-a4', 'sheet-a2', 'sheet-ansi-b', '2sheets')] + [('repeat-a', 'repeat-b')]
status = []


def step(role, name, action):
    try:
        result = action()
    except Exception as exc:
        status.append((role, name, 'failed', type(exc).__name__))
        return None
    status.append((role, name, 'OK', ''))
    return result


def run(*args):
    return subprocess.run([str(BIN), 'inspect', *map(str, args)],
                          check=True, stdout=subprocess.PIPE,
                          stderr=subprocess.PIPE, timeout=120).stdout


def u16(data, at):
    return struct.unpack_from('<H', data, at)[0]


def u32(data, at):
    return struct.unpack_from('<I', data, at)[0]


def require(condition):
    if not condition:
        raise ValueError()


# Fixed layouts: docs/layouts/solidedge.toml.
def section(data, at):
    require(at + 20 <= len(data) and data[at:at + 4] == b'ePyT')
    count = u16(data, at + 10)
    require(count == u16(data, at + 14))
    return count


def type_table(data):
    count = section(data, 0)
    at = 20
    names = []
    for index in range(count):
        require(at + 30 <= len(data) and u32(data, at + 16) == index)
        parent = u16(data, at + 22)
        require(u16(data, at + 20) == 1 and (parent == 65535 or parent < index))
        size = u16(data, at + 28)
        start = at + 30
        end = start + size
        require(size > 0 and end + 2 <= len(data) and data[end - 1] == 0)
        names.append(data[start:end - 1].decode('ascii'))
        at = end + 2 + u16(data, end)
        require(at <= len(data))
    count = section(data, at)
    at += 20
    require(at + count * 26 == len(data))
    return names, [u16(data, at + i * 26 + 18) for i in range(count)]


def space_map(data):
    require(len(data) >= 12 and data[:4] == b'sseg')
    count = u16(data, 4)
    at = 12 + 2 * u16(data, 10)
    require(at <= len(data) and count <= (len(data) - at) // 18)
    items = []
    for _ in range(count):
        size = u16(data, at) + 2
        require(size >= 18 and at + size <= len(data))
        items.append((u32(data, at + 2), u32(data, at + 6),
                      u16(data, at + 10) >> 6, u16(data, at + 16)))
        at += size
    require(at == len(data))
    return items


def inventory(file, scratch):
    listing = json.loads(run('container', '--json', file))['entries']
    members = []
    for entry in listing:
        name = entry.get('path', entry.get('name'))
        require(isinstance(name, str))
        if entry.get('kind') != 'storage' and not name.endswith('/'):
            members.append(name)

    def extract(name):
        destination = scratch / 'stream'
        destination.unlink(missing_ok=True)
        run('extract', file, name, '-o', destination)
        return destination.read_bytes()

    tables = sorted(n for n in members if n.split('/')[-1].lower() == 'psmtypetable')
    require(bool(tables))
    records = []
    for scope, table in enumerate(tables, 1):
        names, links = type_table(extract(table))
        require(all(re.fullmatch(r'[A-Za-z0-9_ .-]+', n) for n in names))
        prefix = table[:-len('PSMtypetable')]
        maps = sorted(n for n in members if re.fullmatch(
            re.escape(prefix) + r'PSMspacemap/0x[0-9a-fA-F]{8}', n, re.IGNORECASE))
        require(bool(maps))
        for name in maps:
            items = space_map(extract(name))
            cluster = int(name.rsplit('/', 1)[1], 16)
            require(cluster & 8191 == 0)
            data = extract(prefix + 'PSMcluster' + str(cluster >> 13))
            require(len(data) >= 8 and u32(data, 0) == 0x6C90F544)
            require(u32(data, 4) == len(items))
            for i, (start, identity, form, flags) in enumerate(items):
                end = items[i + 1][0] if i + 1 < len(items) else len(data)
                require(8 <= start <= end <= len(data) and end - start >= 8)
                require(u16(data, start) == 0x5151 and u16(data, start + 2) == form)
                require(u32(data, start + 4) == identity)
                declaration = form
                if not flags & 0x2000 and form < len(links) and links[form] != 65535:
                    declaration = links[form]
                require(declaration < len(names))
                records.append((identity, scope, names[declaration], data[start:end]))
    records.sort(key=lambda r: (r[0], r[1]))
    require(len({(r[1], r[0]) for r in records}) == len(records))
    ranks = collections.Counter()
    result = []
    for id_rank, (identity, scope, klass, data) in enumerate(records, 1):
        ranks[klass] += 1
        result.append((identity, scope, klass, data, ranks[klass], id_rank))
    return result


def groups(records):
    result = collections.defaultdict(list)
    for record in records:
        result[record[2]].append(record)
    return result


def sheets(role, records):
    targets = {(r[1], r[0]): r for r in records}
    for identity, scope, klass, data, rank, id_rank in records:
        if klass != 'JSheet Object':
            continue
        offsets = list(range(0, len(data) - 3, 4)) or [None]
        for offset in offsets:
            target = targets.get((scope, u32(data, offset))) if offset is not None else None
            if target is not None and target[0] == identity:
                target = None
            yield (role, rank, id_rank, len(data), '' if offset is None else offset,
                   int(target is not None), target[2] if target else '', target[5] if target else '')


def changed_ranges(a, b):
    start = None
    for i in range(max(len(a), len(b)) + 1):
        changed = i < max(len(a), len(b)) and (i >= min(len(a), len(b)) or a[i] != b[i])
        if changed and start is None:
            start = i
        elif not changed and start is not None:
            yield start, i
            start = None


def diffs(all_records):
    for left, right in PAIRS:
        require(left in all_records and right in all_records)
        a, b = groups(all_records[left]), groups(all_records[right])
        for klass in CLASSES:
            aa, bb = a[klass], b[klass]
            yield (left, right, klass, len(aa), len(bb), '', '', '', 'count')
            for i in range(max(len(aa), len(bb))):
                ad = aa[i][3] if i < len(aa) else b''
                bd = bb[i][3] if i < len(bb) else b''
                ranges = list(changed_ranges(ad, bd))
                for start, end in ranges:
                    yield (left, right, klass, len(aa), len(bb), i + 1, start, end, 'changed')
                if not ranges:
                    yield (left, right, klass, len(aa), len(bb), i + 1, '', '', 'equal')


DIMENSIONS = [(str(v) + '-mm', v, 'mm') for v in (420, 297, 210, 594, 431.8, 279.4)]
DIMENSIONS += [(str(v) + '-m', v, 'm') for v in (0.42, 0.297, 0.21, 0.594, 0.4318, 0.2794)]
DIMENSIONS += [('17-inch', 17, 'inch'), ('11-inch', 11, 'inch')]


def sizes(all_records):
    for role, records in all_records.items():
        for _, _, klass, data, rank, _ in records:
            for kind, fmt, width in (('f64', '<d', 8), ('f32', '<f', 4)):
                for offset in range(len(data) - width + 1):
                    value = struct.unpack_from(fmt, data, offset)[0]
                    for label, dimension, unit in DIMENSIONS:
                        if math.isclose(value, dimension, rel_tol=1e-9, abs_tol=0):
                            yield (role, '', klass, rank, offset, kind, label, unit, '')
    for left, right in PAIRS[:3]:
        require(left in all_records and right in all_records)
        a, b = groups(all_records[left]), groups(all_records[right])
        for klass in sorted(a.keys() & b.keys()):
            for ar, br in zip(a[klass], b[klass]):
                for kind, fmt, width in (('u32', '<I', 4), ('u16', '<H', 2)):
                    for offset in range(min(len(ar[3]), len(br[3])) - width + 1):
                        av = struct.unpack_from(fmt, ar[3], offset)[0]
                        bv = struct.unpack_from(fmt, br[3], offset)[0]
                        if av != bv:
                            yield (left, right, klass, ar[4], offset, kind, '', '', av)
                            yield (right, left, klass, br[4], offset, kind, '', '', bv)


def category(text):
    folded = text.casefold()
    if folded in ('sheet1', 'sheet2'):
        return 'working-sheet-name'
    if folded == '2d model':
        return '2d-model'
    if folded.startswith('background'):
        return 'background'
    if re.match(r'^(section|view|detail)(\b|[0-9_-])', folded):
        return 'view-section'
    return 'other'


def names(role, records):
    for _, _, klass, data, rank, _ in records:
        if klass != 'JSheet Object':
            continue
        found = []
        for parity in (0, 1):
            start = None
            text = ''
            for offset in range(parity, len(data) - 1, 2):
                code = u16(data, offset)
                if code and chr(code).isprintable() and not 0xD800 <= code <= 0xDFFF:
                    if start is None:
                        start = offset
                    text += chr(code)
                else:
                    if start is not None and len(text) >= 3:
                        found.append((start, len(text), category(text)))
                    start, text = None, ''
            if start is not None and len(text) >= 3:
                found.append((start, len(text), category(text)))
        if not found:
            yield role, rank, 0, '', '', ''
        for offset, length, label in sorted(found):
            yield role, rank, 1, offset, length, label


def write(name, header, rows):
    with (OUT / (name + '.counts.tsv')).open('w', encoding='utf-8', newline='') as target:
        writer = csv.writer(target, delimiter='\t', lineterminator='\n')
        writer.writerow(header)
        writer.writerows(rows)


scratch = None
try:
    OUT.mkdir(parents=True, exist_ok=True)
    def inputs():
        root = os.environ['SE_PRIVATE_DR']
        require(bool(root))
        return Path(root) / 'native'
    native = step('all', 'input', inputs)
    scratch = Path(tempfile.mkdtemp(dir='.lane'))
    all_records = {}
    if native is not None:
        for role in ROLES:
            result = step(role, 'inventory', lambda: inventory(native / ('dft1-' + role + '.dft'), scratch))
            if result is not None:
                all_records[role] = result
    for table, header, action in (
        ('sheets', ('role', 'sheet_rank', 'object_id_rank', 'length', 'offset', 'reference_candidate', 'target_class', 'target_id_rank'),
         lambda: [row for role, records in all_records.items() for row in sheets(role, records)]),
        ('sheetdiff', ('left', 'right', 'class', 'left_count', 'right_count', 'object_rank', 'start', 'end_exclusive', 'kind'), lambda: list(diffs(all_records))),
        ('sizes', ('role', 'paired_role', 'class', 'object_rank', 'offset', 'type', 'dimension', 'unit', 'code_candidate_value'), lambda: list(sizes(all_records))),
        ('names', ('role', 'sheet_rank', 'present_candidate', 'offset', 'length_utf16_units', 'category'),
         lambda: [row for role, records in all_records.items() for row in names(role, records)]),
    ):
        rows = step('all', table, action)
        step('all', 'write_' + table, lambda: write(table, header, rows or []))
finally:
    if scratch is not None:
        step('all', 'cleanup', lambda: shutil.rmtree(scratch))
    write('status', ('role', 'step', 'result', 'exception_type'), status)
PY
