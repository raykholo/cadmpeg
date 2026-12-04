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
out = root / '.lane/dr1027a-counts'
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

row('status', 'variant', 'member', 'operation', 'exit_status')
row('saves', 'variant', 'count')
row('readback', 'variant', 'event', 'count')
row('members', 'variant', 'member', 'length')
row('runs', 'variant', 'member', 'offset', 'length')
row('comparisons', 'variant', 'member', 'base_length', 'variant_length', 'run_count')
row('types', 'variant', 'member', 'type_id', 'count')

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

try:
    files = sorted(p for p in (store / 'native').glob('dr1027a-*.par')
                   if re.fullmatch(r'dr1027a-(base|equal|cb635|td16|method\d+)\.par', p.name))
    variants = [p.stem.removeprefix('dr1027a-') for p in files]
    log = store / 'results/dr1027a.log'
    if log.is_file():
        lines = log.read_text(errors='replace').splitlines()
        logged = set(re.findall(r'dr1027a-(base|equal|cb635|td16|method\d+)(?![\w-])', '\n'.join(lines)))
        for variant in ['all', *sorted(set(variants) | logged)]:
            selected = lines if variant == 'all' else [line for line in lines
                if re.search(r'dr1027a-' + re.escape(variant) + r'(?![\w-])', line)]
            for event, pattern in [('FAIL', r'\bFAIL\b'), ('save', r'\bsave(?:d)?\b')]:
                row('readback', variant, event,
                    sum(bool(re.search(pattern, line, re.I)) for line in selected))
        row('status', 'all', '-', 'readback_log', 0)
    else:
        row('status', 'all', '-', 'readback_log', 2)
    base = store / 'native/dr1027a-base.par'
    base_members = {}
    for file in files:
        variant = file.stem.removeprefix('dr1027a-')
        row('saves', variant, 1)
        run(variant, '-', 'dump', ['dump', file, '-o', '/dev/null'])
        run(variant, '-', 'measure', ['measure', file, '--json'])
        status, listing = run(variant, '-', 'container', ['inspect', 'container', file, '--json'])
        if status:
            continue
        envelope = json.loads(listing)
        # The report wraps the command payload; locate its entries array.
        def entries(value):
            if isinstance(value, dict):
                if isinstance(value.get('entries'), list):
                    return value['entries']
                for child in value.values():
                    found = entries(child)
                    if found is not None:
                        return found
            return None
        members = entries(envelope)
        if members is None:
            raise RuntimeError('container report shape')
        for entry in members:
            if entry.get('kind') != 'stream':
                continue
            member = entry['path']
            row('members', variant, member, entry['size'])
            status, data = run(variant, member, 'extract', ['inspect', 'extract', file, member, '-o', '-'])
            if status:
                continue
            if member.startswith('PSMspacemap/'):
                forms(variant, member, data)
            if file == base:
                base_members[member] = data
                continue
            if member not in base_members and base.is_file():
                status, base_data = run('base', member, 'extract',
                    ['inspect', 'extract', base, member, '-o', '-'])
                if status == 0:
                    base_members[member] = base_data
            if member not in base_members:
                continue
            a, ap = memory(base_members[member])
            b, bp = memory(data)
            try:
                status, text = run(variant, member, 'cmp',
                    ['inspect', 'cmp', ap, bp, '--gap', '0', '--max-runs', '0', '--context', '0'], (a, b))
            finally:
                os.close(a)
                os.close(b)
            if status not in (0, 1):
                continue
            runs = re.findall(rb'^  0x([0-9a-f]+)\.\.0x[0-9a-f]+\s+(\d+) bytes$', text, re.M)
            row('comparisons', variant, member, len(base_members[member]), len(data), len(runs))
            for start, length in runs[:8]:
                row('runs', variant, member, int(start, 16), int(length))
            common = min(len(base_members[member]), len(data))
            tail = abs(len(base_members[member]) - len(data))
            if tail:
                row('runs', variant, member, common, tail)
    row('saves', 'all', len(files))
    for table in sorted(truncated):
        row('status', 'all', table, 'truncated', 1)
    row('status', 'all', '-', 'complete', 0 if files else 2)
except Exception:
    row('status', 'all', '-', 'script', 1)
    raise SystemExit(1)
finally:
    for handle, _ in tables.values():
        handle.close()
PY
