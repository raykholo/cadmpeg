#!/usr/bin/env bash
set -eu
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
python3 - <<'PY'
import json
import os
from pathlib import Path
import re
import subprocess

store = Path(os.environ['SE_PRIVATE_DR'])
cli = Path('zread/bin/cadmpeg').resolve()
out = Path('.lane/dr1028-read')
out.mkdir(parents=True, exist_ok=True)

class Table:
    def __init__(self, name, header):
        self.file = (out / (name + '.counts.tsv')).open('w')
        self.size = 0
        self.rows = 0
        self.write(*header)

    def write(self, *cells):
        line = '\t'.join(str(c).replace('\t', ' ').replace('\r', ' ').replace('\n', ' ') for c in cells) + '\n'
        size = len(line.encode())
        if self.size + size <= 1000000 and self.rows < 5000:
            self.file.write(line)
            self.file.flush()
            self.size += size
            self.rows += 1

status = Table('status', ['variant', 'operation', 'exit_status'])
listing = Table('members', ['variant', 'member', 'length'])
runs = Table('differences', ['variant', 'member', 'offset', 'length'])
summary = Table('comparisons', ['variant', 'member', 'length_a', 'length_b', 'differing_bytes', 'run_count', 'listed_runs'])
api = Table('api', ['variant', 'saved_count', 'fail_count', 'unavailable_count'])


def call(variant, operation, args, fds=()):
    try:
        result = subprocess.run([str(cli), *map(str, args)], stdout=subprocess.PIPE,
                                stderr=subprocess.DEVNULL, timeout=90, pass_fds=fds)
        status.write(variant, operation, result.returncode)
        return result.returncode, result.stdout
    except subprocess.TimeoutExpired:
        status.write(variant, operation, 124)
    except OSError:
        status.write(variant, operation, 127)
    return 127, b''


def entries(value):
    if isinstance(value, dict):
        if isinstance(value.get('entries'), list):
            return value['entries']
        for child in value.values():
            found = entries(child)
            if found is not None:
                return found
    return None


def compare(variant, member, a, b, fds=()):
    code, data = call(variant, 'compare', ['inspect', 'cmp', a, b, '--gap', '0', '--max-runs', '256', '--context', '0'], fds)
    if code not in (0, 1):
        return
    text = data.decode('utf-8', errors='replace')
    lengths = re.findall(r'^[ab]: .* \((\d+) bytes\)$', text, re.M)
    changed = re.search(r'^differing bytes: (\d+) of \d+$', text, re.M)
    total = re.search(r'^runs \(gap 0\): (\d+)$', text, re.M)
    spans = re.findall(r'^  0x([0-9a-f]+)\.\.0x[0-9a-f]+  (\d+) bytes$', text, re.M)
    if len(lengths) == 2:
        summary.write(variant, member, *lengths, changed[1] if changed else 0,
                      total[1] if total else 0, len(spans))
    for start, length in spans:
        runs.write(variant, member, int(start, 16), length)


stems = ['base', 'base-equal', 'ruled', 'centreline']
files = [store / 'native' / ('dr1028a-' + stem + '.par') for stem in stems]
members = []
for variant, path in enumerate(files):
    status.write(variant, 'present', 0 if path.is_file() else 2)
    current = set()
    if path.is_file():
        code, data = call(variant, 'container', ['inspect', 'container', path, '--json'])
        if code == 0:
            try:
                rows = entries(json.loads(data))
                if rows is None:
                    status.write(variant, 'container_schema', 2)
                for row in rows or []:
                    if row.get('kind') == 'stream':
                        name = row['path']
                        current.add(name)
                        listing.write(variant, name, row['size'])
            except (ValueError, KeyError, TypeError):
                status.write(variant, 'container_schema', 2)
    members.append(current)

for variant in range(1, len(files)):
    if not (files[0].is_file() and files[variant].is_file()):
        continue
    compare(variant, 'container', files[0], files[variant])
    for member in sorted(members[0] & members[variant]):
        buffers = []
        try:
            for index in (0, variant):
                code, data = call(index, 'extract', ['inspect', 'extract', files[index], member])
                if code != 0:
                    break
                fd = os.memfd_create('se-member')
                buffers.append(fd)
                with os.fdopen(os.dup(fd), 'wb') as target:
                    target.write(data)
            if len(buffers) == 2:
                compare(variant, member, *[f'/proc/self/fd/{fd}' for fd in buffers], tuple(buffers))
        finally:
            for fd in buffers:
                os.close(fd)

log = store / 'results' / 'dr1028a.log'
status.write(0, 'readback_log', 0 if log.is_file() else 2)
if log.is_file():
    text = log.read_text(errors='replace')
    for variant, stem in enumerate(stems):
        marker = re.compile(r'dr1028a-' + re.escape(stem) + r'(?![a-z-])')
        lines = [line for line in text.splitlines() if marker.search(line)]
        api.write(variant, *[sum(bool(re.search(r'\b' + word + r'\b', line)) for line in lines)
                             for word in ('SAVED', 'FAIL', 'UNAVAILABLE')])
PY
