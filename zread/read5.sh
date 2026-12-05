#!/usr/bin/env bash
set -euo pipefail
: "${SE_PRIVATE_DR:?SE_PRIVATE_DR must name the private store}"
export PYTHONDONTWRITEBYTECODE=1
python3 - <<'PY'
import json
import os
import re
import subprocess
from pathlib import Path

store = Path(os.environ['SE_PRIVATE_DR'])
binary = Path('zread/bin/cadmpeg').resolve()
out = Path('.lane/dr1053b-read')
out.mkdir(parents=True, exist_ok=True)
variants = ('src-d30', 'src-d30b', 'src-d15', 'src-d60', 'src-rev', 'base', 'equal',
            'depth15', 'depth60', 'reverse', 'factor3', 'unit', 'zonly2', 'draft5')
comparisons = ('equal', 'factor3', 'unit', 'zonly2', 'depth15', 'depth60', 'reverse', 'draft5')
member = 'PARASOLID/STREAM0.P_B'
SWEEP = re.compile(r'structure sweep (\S+) (\d+) ([012]) ([+\-?]{3}) (\d+) ([012]) ([012])')
PARTITION = re.compile(r'structure partition (\S+) (\d+) (\d+) (\d+)')
FLAG = {'0': 'no', '1': 'yes', '2': 'absent'}
SCALE_NULL = {'0': 'yes', '1': 'no', '2': 'unread'}

def invoke(args):
    try:
        p = subprocess.run([str(binary), *args], stdout=subprocess.PIPE,
                           stderr=subprocess.DEVNULL, timeout=90, check=False)
        return p.returncode, p.stdout
    except subprocess.TimeoutExpired:
        return 124, b''
    except OSError:
        return 127, b''

def row(f, *fields):
    line = '\t'.join(map(str, fields)) + '\n'
    if f.tell() + len(line.encode('ascii')) > 1024 * 1024:
        raise RuntimeError('structural table limit')
    f.write(line)

def runs(base, equal, data, lo, hi):
    """Runs in [lo, hi) where base and equal agree and data differs."""
    count = 0
    inside = False
    for i in range(lo, hi):
        changed = (i < min(len(base), len(equal), len(data))
                   and base[i] == equal[i] and base[i] != data[i])
        if changed and not inside:
            count += 1
        inside = changed
    return count

saves = {}
with (out / 'status.counts.tsv').open('w', encoding='ascii') as status, \
     (out / 'sweeps.counts.tsv').open('w', encoding='ascii') as sweeps:
    row(status, 'save', 'operation', 'exit_status')
    row(sweeps, 'save', 'sweep', 'scale_null', 'signs', 'section_type',
        'pcurve_span_equals_displacement', 'edge_span_equals_displacement')
    for stem in variants:
        native = store / 'native' / f'dr1053b-{stem}.par'
        if not native.is_file():
            row(status, stem, 'present', 2)
            continue
        rc, payload = invoke(['inspect', str(native), '--json'])
        row(status, stem, 'inspect', rc)
        found = []
        swept_ranges = []
        if rc == 0:
            try:
                for note in json.loads(payload)['summary']['notes']:
                    match = SWEEP.fullmatch(note)
                    if match and match[1] == member:
                        found.append(match.group(3, 4, 5, 6, 7))
                    match = PARTITION.fullmatch(note)
                    if match and match[1] == member and match[2] == '67':
                        at, length = int(match[3]), int(match[4])
                        swept_ranges.append((at, at + length))
                row(status, stem, 'notes', 0 if found else 2)
            except (ValueError, KeyError, TypeError):
                row(status, stem, 'notes', 1)
        for ordinal, (state, signs, section, pcurve, edge) in enumerate(found):
            row(sweeps, stem, ordinal, SCALE_NULL[state], signs, section,
                FLAG[pcurve], FLAG[edge])
        rc, data = invoke(['inspect', 'extract', str(native), member])
        row(status, stem, 'extract', rc)
        saves[stem] = {'sweeps': found, 'ranges': swept_ranges,
                       'data': data if rc == 0 else None}

with (out / 'comparisons.counts.tsv').open('w', encoding='ascii') as table:
    row(table, 'save', 'against', 'sweep', 'swept_records_equal_count',
        'scale_null_same', 'signs_same', 'section_type_same',
        'pcurve_flag_same', 'edge_flag_same', 'masked_runs_in_swept_record')
    base = saves.get('base')
    equal = saves.get('equal')
    for stem in comparisons:
        other = saves.get(stem)
        if base is None or other is None:
            row(table, stem, 'base', '-', 'absent', '-', '-', '-', '-', '-', '-')
            continue
        same_count = 'yes' if len(base['sweeps']) == len(other['sweeps']) else 'no'
        for ordinal in range(max(len(base['sweeps']), len(other['sweeps']))):
            if ordinal >= len(base['sweeps']) or ordinal >= len(other['sweeps']):
                row(table, stem, 'base', ordinal, same_count, '-', '-', '-', '-', '-', '-')
                continue
            a, b = base['sweeps'][ordinal], other['sweeps'][ordinal]
            same = ['yes' if x == y else 'no' for x, y in zip(a, b)]
            masked = '-'
            if (stem != 'equal' and equal is not None and ordinal < len(other['ranges'])
                    and all(s['data'] is not None for s in (base, equal, other))):
                lo, hi = other['ranges'][ordinal]
                masked = runs(base['data'], equal['data'], other['data'], lo, hi)
            row(table, stem, 'base', ordinal, same_count, *same, masked)
PY
