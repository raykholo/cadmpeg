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

store = Path(os.environ['SE_PRIVATE_DR'])
out = Path('.lane/dr1103-read')
out.mkdir(parents=True, exist_ok=True)
binary = str(Path('zread/bin/cadmpeg').resolve())
variants = ['base', 'base2', 'taper-base', 'side1', 'side2', 'endpitch8',
            'endpitch10', 'endpitch-clear', 'increment05', 'increment1',
            'increment-clear', 'angle30', 'angle60', 'angle-clear',
            'planes0', 'planes3', 'planes6']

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
for index, suffix in enumerate(variants):
    candidates = sorted((store / 'native').glob('dr1103a-' + suffix + '.*'))
    candidates = [p for p in candidates if p.suffix.lower() == '.par']
    status.write([index, 'save-count', len(candidates)])
    if len(candidates) != 1:
        continue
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

# Index 1 is the independent equality control. Side and plane edits use their own controls.
pairs = [(0, i) for i in [1, 2, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14]]
pairs += [(2, 3), (2, 4), (14, 15), (14, 16)]
for control, variant in pairs:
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
            for start, end, length in spans[:32]:
                runs.write([control, variant, member, int(start, 16), int(end, 16), int(length)])
            omitted = re.search(r'… (\d+) more runs', text)
            summary.write([control, variant, member, code, len(spans),
                           int(omitted.group(1)) if omitted else 0])
        finally:
            for fd in fds:
                os.close(fd)
PY
