#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import csv
import io
import json
import os
from pathlib import Path
import re
import subprocess
import struct

store = Path(os.environ['SE_PRIVATE_DR'])
out = Path('.lane/dr1103d')
out.mkdir(parents=True, exist_ok=True)
binary = str(Path('zread/bin/cadmpeg').resolve())
# Stable numeric indices follow the private basename sort order.
paths = sorted(p for p in (store / 'native').glob('dr1103d-*')
               if p.suffix.lower() == '.par')

class Table:
    def __init__(self, name, header):
        self.file = (out / (name + '.counts.tsv')).open('w')
        self.used = 0
        self.rows = 0
        self.write(header)

    def write(self, row):
        buffer = io.StringIO()
        csv.writer(buffer, delimiter='\t', lineterminator='\n').writerow(row)
        text = buffer.getvalue()
        self.used += len(text.encode())
        if self.used > 900000:
            raise RuntimeError('count table exceeds return limit')
        self.file.write(text)
        self.file.flush()
        self.rows += 1

status = Table('status', ['variant', 'operation', 'status'])
members = Table('members', ['variant', 'member', 'length'])
runs = Table('runs', ['control', 'variant', 'member', 'start', 'end', 'length'])
summary = Table('comparisons', ['control', 'variant', 'member', 'status', 'runs', 'omitted'])

def run(index, operation, args, fds=()):
    try:
        result = subprocess.run([binary, *map(str, args)], capture_output=True,
                                timeout=60, pass_fds=fds)
        status.write([index, operation, result.returncode])
        return result.returncode, result.stdout
    except subprocess.TimeoutExpired:
        status.write([index, operation, 124])
        return 124, b''


def entries(value):
    if isinstance(value, dict):
        if isinstance(value.get('entries'), list):
            return value['entries']
        for child in value.values():
            found = entries(child)
            if found is not None:
                return found
    return None

files = {}
streams = {}
status.write([-1, 'save-count', len(paths)])
for index, path in enumerate(paths):
    candidates = [path]
    files[index] = candidates[0]
    code, data = run(index, 'container', ['inspect', 'container', files[index], '--json'])
    if code:
        continue
    try:
        listing = entries(json.loads(data))
        if listing is None:
            raise ValueError('missing entries')
        streams[index] = {entry['path']: entry['size'] for entry in listing
                          if entry.get('kind') == 'stream'}
        for member, size in sorted(streams[index].items()):
            members.write([index, member, size])
    except (ValueError, KeyError, TypeError):
        status.write([index, 'container-schema', 2])

objects_table = Table('objects', ['variant', 'record_type', 'offset', 'length'])
object_runs = Table('object-runs', ['control', 'variant', 'record_type',
                                  'ordinal', 'start', 'length'])
models = {}
for index, path in files.items():
    payloads = []
    for member in ['PSMcluster0', 'PSMspacemap/0x00000000']:
        code, data = run(index, 'extract-objects', ['inspect', 'extract', path, member])
        if code:
            break
        payloads.append(data)
    if len(payloads) != 2:
        continue
    try:
        cluster, space = payloads
        if space[:4] != b'sseg':
            raise ValueError('space header')
        u16 = lambda at: struct.unpack_from('<H', space, at)[0]
        at = 12 + 2 * u16(10)
        records = []
        for _ in range(u16(4)):
            length = u16(at)
            if length < 16 or at + 2 + length > len(space):
                raise ValueError('space record')
            start = struct.unpack_from('<I', space, at + 2)[0]
            records.append((start, u16(at + 10) >> 6))
            at += 2 + length
        if at != len(space):
            raise ValueError('space end')
        grouped = {}
        for ordinal, (start, kind) in enumerate(records):
            end = records[ordinal + 1][0] if ordinal + 1 < len(records) else len(cluster)
            if not 0 <= start <= end <= len(cluster):
                raise ValueError('cluster bounds')
            objects_table.write([index, kind, start, end - start])
            grouped.setdefault(kind, []).append(cluster[start:end])
        models[index] = grouped
        status.write([index, 'object-index', 0])
    except (ValueError, IndexError, struct.error):
        status.write([index, 'object-index', 2])

pairs = [(a, b) for a in range(len(paths)) for b in range(a + 1, len(paths))]
for control, variant in pairs:
    if control in models and variant in models:
        for kind in sorted(set(models[control]) & set(models[variant])):
            left, right = models[control][kind], models[variant][kind]
            # Pair records only when their type multiplicities agree.
            if len(left) != len(right):
                continue
            for ordinal, (a, b) in enumerate(zip(left, right)):
                start = None
                for offset in range(max(len(a), len(b)) + 1):
                    changed = (offset < max(len(a), len(b)) and
                               (offset >= len(a) or offset >= len(b) or a[offset] != b[offset]))
                    if changed and start is None:
                        start = offset
                    elif not changed and start is not None:
                        object_runs.write([control, variant, kind, ordinal, start, offset - start])
                        start = None
    if control not in streams or variant not in streams:
        summary.write([control, variant, '', 125, 0, 0])
        continue
    for member in sorted(set(streams[control]) | set(streams[variant])):
        if member not in streams[control] or member not in streams[variant]:
            summary.write([control, variant, member, 126, 0, 0])
            continue
        fds = []
        try:
            for index in [control, variant]:
                code, data = run(index, 'extract', ['inspect', 'extract', files[index], member])
                if code:
                    break
                fd = os.memfd_create('se-probe')
                fds.append(fd)
                with os.fdopen(os.dup(fd), 'wb') as sink:
                    sink.write(data)
            if len(fds) != 2:
                summary.write([control, variant, member, 127, 0, 0])
                continue
            code, data = run(variant, 'cmp', ['inspect', 'cmp',
                *['/proc/self/fd/' + str(fd) for fd in fds],
                '--gap', '0', '--max-runs', '256', '--context', '0'], tuple(fds))
            text = data.decode('utf-8', errors='replace')
            spans = re.findall(r'^  0x([0-9a-f]+)\.\.0x([0-9a-f]+)  (\d+) bytes$', text, re.M)
            for start, end, length in spans:
                runs.write([control, variant, member, int(start, 16), int(end, 16), int(length)])
            omitted = re.search(r'… (\d+) more runs', text)
            summary.write([control, variant, member, code, len(spans),
                           int(omitted.group(1)) if omitted else 0])
        finally:
            for fd in fds:
                os.close(fd)
PY
