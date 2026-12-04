#!/usr/bin/env bash
set -euo pipefail
umask 077
cd "$(dirname "$0")/.."
: "${SE_PRIVATE_DR:?set SE_PRIVATE_DR}"
python3 - <<'PY'
import collections
import json
import os
from pathlib import Path
import re
import subprocess
import tomllib

root = Path.cwd()
store = Path(os.environ['SE_PRIVATE_DR'])
out = root / '.lane/dr1027b-counts'
out.mkdir(parents=True, exist_ok=True)
cli = root / 'zread/bin/cadmpeg'
layout = tomllib.loads((root / 'docs/layouts/solidedge.toml').read_text())
records = {r['name']: r for r in layout['record']}
def offset(record, field):
    return next(f['offset'] for f in records[record]['field'] if f['name'] == field)

# Each table stops before the private-job return limit.
tables = {}
truncated = set()
def row(table, *cells):
    line = '\t'.join(str(c).replace('\t', ' ').replace('\n', ' ') for c in cells) + '\n'
    handle, size = tables.get(table, (None, 0))
    if handle is None:
        handle = (out / (table + '.counts.tsv')).open('w')
    size += len(line.encode())
    if size > 950000:
        # A full table stops growing; the run continues and status records it.
        if table != 'truncated':
            truncated.add(table)
        return
    handle.write(line)
    handle.flush()
    tables[table] = handle, size

def run(variant, member, operation, args, fds=()):
    try:
        result = subprocess.run([str(cli), *map(str, args)], stdout=subprocess.PIPE,
                                stderr=subprocess.DEVNULL, pass_fds=fds, timeout=180)
        status, data = result.returncode, result.stdout
    except subprocess.TimeoutExpired:
        status, data = 124, b''
    except OSError:
        status, data = 127, b''
    row('status', variant, member, operation, status)
    return status, data

def memory(data):
    fd = os.memfd_create('dr-read', 0)
    with os.fdopen(os.dup(fd), 'wb') as handle:
        handle.write(data)
    return fd, '/proc/self/fd/' + str(fd)

def forms(variant, member, data):
    import struct
    def u16(at):
        return struct.unpack_from('<H', data, at)[0]
    try:
        count = u16(offset('space_map_header', 'item_count'))
        free = u16(offset('space_map_header', 'free_count'))
        cursor = records['space_map_header']['size'] + 2 * free
        counts = collections.Counter()
        for _ in range(count):
            length = u16(cursor + offset('space_map_item', 'length'))
            if length < 16 or cursor + 2 + length > len(data):
                raise ValueError('space map bounds')
            counts[u16(cursor + offset('space_map_item', 'form_word')) >> 6] += 1
            cursor += 2 + length
        if cursor != len(data):
            raise ValueError('space map end')
    except (ValueError, struct.error, KeyError, StopIteration):
        row('status', variant, member, 'read_forms', 3)
        return
    row('status', variant, member, 'read_forms', 0)
    for form, total in sorted(counts.items()):
        row('types', variant, member, form, total)

import struct

def number(data, kind, at):
    return struct.unpack_from('<' + kind, data, at)[0]

def field(data, record, name, kind, at=0):
    return number(data, kind, at + offset(record, name))

def objects(variant, file):
    def extract(member):
        status, data = run(variant, member, 'extract', ['inspect', 'extract', file, member, '-o', '-'])
        if status:
            raise ValueError('extract')
        return data
    types = extract('PSMtypetable')
    names = []
    at = records['type_table_section_header']['size']
    for _ in range(field(types, 'type_table_section_header', 'count', 'H')):
        n = field(types, 'type_declaration', 'name_len', 'H', at)
        start = at + records['type_declaration']['size']
        names.append(types[start:start+n].rstrip(b'\0').decode('ascii'))
        end = start + n
        at = end + 2 + number(types, 'H', end)
    count = field(types, 'type_table_section_header', 'count', 'H', at)
    first = at + records['type_table_section_header']['size']
    links = [field(types, 'type_compact_record', 'link', 'H',
                   first + i * records['type_compact_record']['size']) for i in range(count)]
    space = extract('PSMspacemap/0x00000000')
    cluster = extract('PSMcluster0')
    at = records['space_map_header']['size'] + 2 * field(space, 'space_map_header', 'free_count', 'H')
    items = []
    for _ in range(field(space, 'space_map_header', 'item_count', 'H')):
        items.append((field(space, 'space_map_item', 'object_offset', 'I', at),
                      field(space, 'space_map_item', 'form_word', 'H', at) >> 6,
                      field(space, 'space_map_item', 'flags', 'H', at)))
        at += 2 + field(space, 'space_map_item', 'length', 'H', at)
    result = collections.defaultdict(list)
    for i, (start, form, flags) in enumerate(items):
        end = items[i+1][0] if i+1 < len(items) else len(cluster)
        if start < records['cluster_header']['size'] or end-start < records['object_frame']['size']:
            continue
        data = cluster[start:end]
        if field(data, 'object_frame', 'tag', 'H') != 0x5151 or field(data, 'object_frame', 'form', 'H') != form:
            raise ValueError('frame')
        declaration = links[form] if form < len(links) and not flags & 0x2000 and links[form] != 65535 else form
        name = names[declaration]
        if name == 'CLSID_JMHolePropData':
            result[name].append((form, data))
    row('objects', variant, sum(map(len, result.values())))
    return result

row('status', 'variant', 'member', 'operation', 'exit_status')
row('objects', 'variant', 'count')
row('object_runs', 'variant', 'type_id', 'ordinal', 'base_length', 'variant_length', 'offset', 'length')
row('method_candidates', 'variant', 'type_id', 'ordinal', 'offset', 'count')
row('log_counts', 'event', 'count')
try:
    files = sorted(p for p in (store / 'native').glob('dr1027a-*.par')
                   if re.fullmatch(r'dr1027a-(base|equal|cb635|td16|method\d+)\.par', p.name))
    base = objects('base', store / 'native/dr1027a-base.par')
    for file in files:
        variant = file.stem.removeprefix('dr1027a-')
        current = base if variant == 'base' else objects(variant, file)
        for name, entries in current.items():
            controls = base.get(name, [])
            if len(entries) != len(controls):
                row('status', variant, '-', 'object_pair', 3)
                continue
            for ordinal, ((form, data), (_, control)) in enumerate(zip(entries, controls)):
                # Compare offsets inside the object; cluster shifts cannot enter these runs.
                a, ap = memory(control)
                b, bp = memory(data)
                try:
                    status, text = run(variant, '-', 'object_cmp',
                        ['inspect', 'cmp', ap, bp, '--gap', '0', '--max-runs', '0', '--context', '0'], (a, b))
                finally:
                    os.close(a)
                    os.close(b)
                if status not in (0, 1):
                    continue
                runs = re.findall(rb'^  0x([0-9a-f]+)\.\.0x[0-9a-f]+\s+(\d+) bytes$', text, re.M)
                for start, length in runs:
                    row('object_runs', variant, form, ordinal, len(control), len(data), int(start,16), int(length))
                if not runs:
                    row('object_runs', variant, form, ordinal, len(control), len(data), 0, 0)
                if variant.startswith('method'):
                    method = int(variant.removeprefix('method'))
                    for at in range(records['object_frame']['size'], len(data)-3):
                        if number(data, 'I', at) == method and data[at:at+4] != control[at:at+4]:
                            row('method_candidates', variant, form, ordinal, at, 1)
    log = store / 'results/dr1027a.log'
    if log.is_file():
        lines = log.read_text(errors='replace').splitlines()
        for event, pattern in [('failure', r'\bFAIL\b'),
                               ('method_failure', r'FAIL.*ThreadDepthMethod|ThreadDepthMethod.*FAIL'),
                               ('method_readback', r'ThreadDepthMethod'),
                               ('reopen', r'reopen'), ('volume', r'volume')]:
            row('log_counts', event, sum(bool(re.search(pattern, line, re.I)) for line in lines))
    for table in sorted(truncated):
        row('status', 'all', table, 'truncated', 1)
    row('status', 'all', '-', 'complete', 0 if files and not truncated else 2)
except Exception:
    row('status', 'all', '-', 'script', 1)
    raise SystemExit(1)
finally:
    for handle, _ in tables.values():
        handle.close()
PY
