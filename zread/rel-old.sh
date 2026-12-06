#!/usr/bin/env bash
set -eu
: "${BBQ_ZIP:?BBQ_ZIP is required}"
cd "$(dirname "$0")/.."
python3 - <<'PYTHON'
import collections
import json
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile
import zipfile

binary = 'zread/bin/cadmpeg'
out = Path('.lane/rel-old')
out.mkdir(parents=True, exist_ok=True)

def u16(b, p):
    return struct.unpack_from('<H', b, p)[0]


def u32(b, p):
    return struct.unpack_from('<I', b, p)[0]


def run_binary(args, timeout):
    return subprocess.run([binary] + args, stdout=subprocess.PIPE,
                          stderr=subprocess.DEVNULL, timeout=timeout, check=False)


def extract(path, member):
    result = run_binary(['inspect', 'extract', str(path), member], 60)
    if result.returncode:
        raise ValueError('extract')
    return result.stdout


def streams(path):
    result = run_binary(['inspect', 'container', str(path), '--json'], 60)
    if result.returncode:
        raise ValueError('container')
    document = json.loads(result.stdout)
    names = [e.get('name') or e.get('path') for e in document.get('entries', []) if (e.get('name') or e.get('path')) in {'PSMtypetable', 'PSMspacemap/0x00000000', 'PSMcluster0'}]
    return {name: extract(path, name) for name in names}


def records(members):
    table = members['PSMtypetable']
    assert table[:4] == b'ePyT'
    n = u16(table, 10)
    assert n == u16(table, 14)
    names = []
    at = 20
    for index in range(n):
        assert u32(table, at + 16) == index
        length = u16(table, at + 28)
        names.append(table[at + 30:at + 30 + length].rstrip(b'\0').decode('ascii'))
        at += 32 + length + u16(table, at + 30 + length)
    assert table[at:at + 4] == b'ePyT'
    k = u16(table, at + 10)
    assert k == u16(table, at + 14)
    compact = [u16(table, at + 20 + 26 * i + 18) for i in range(k)]
    assert at + 20 + 26 * k == len(table)
    space = members['PSMspacemap/0x00000000']
    cluster = members['PSMcluster0']
    assert space[:4] == b'sseg'
    assert u32(cluster, 0) == 0x6c90f544
    count = u16(space, 4)
    assert u32(cluster, 4) == count
    at = 12 + 2 * u16(space, 10)
    items = []
    for _ in range(count):
        length = u16(space, at)
        assert length >= 16 and at + length + 2 <= len(space)
        items.append((u32(space, at + 2), u32(space, at + 6),
                      u16(space, at + 10) >> 6, u16(space, at + 16)))
        at += length + 2
    assert at == len(space)
    result = collections.defaultdict(list)
    for i, (start, ident, form, flags) in enumerate(items):
        end = items[i + 1][0] if i + 1 < count else len(cluster)
        assert 8 <= start <= end <= len(cluster)
        data = cluster[start:end]
        assert len(data) >= 8
        assert (u16(data, 0), u16(data, 2), u32(data, 4)) == (0x5151, form, ident)
        decl = form if flags & 0x2000 or form >= k or compact[form] == 0xffff else compact[form]
        result[names[decl]].append(data)
    return result



def checked(args, timeout=120):
    result = run_binary(args, timeout)
    if result.returncode:
        raise RuntimeError('command failed: ' + args[0])
    return result.stdout


def normalized(message):
    return re.sub(r'\d+', 'N', re.sub(r'0[xX][0-9a-fA-F]+', 'H', message))


def write(path, header, counts):
    with path.open('w') as stream:
        stream.write(header + '\n')
        for key, count in sorted(counts.items()):
            stream.write('\t'.join(str(v).replace('\t', ' ').replace('\n', ' ')
                                   for v in (*key, count)) + '\n')


scratch = Path(tempfile.mkdtemp(dir='/tmp'))
try:
    with zipfile.ZipFile(os.environ['BBQ_ZIP']) as archive:
        for index, entry in enumerate(archive.infolist()):
            if entry.is_dir() or Path(entry.filename).suffix.lower() != '.asm':
                continue
            path = scratch / (str(index) + '.asm')
            with archive.open(entry) as src, path.open('wb') as dst:
                shutil.copyfileobj(src, dst)
            objects = records(streams(path))
            counts = collections.Counter()
            for name, group in objects.items():
                if 'Constraint' in name:
                    for data in group:
                        counts[(name, len(data))] += 1
            stem = str(index)
            write(out / (stem + '.relations.counts.tsv'), 'class\tlength\tcount', counts)
            report = scratch / (stem + '.report.json')
            checked(['dump', str(path), '-o', str(scratch / (stem + '.cadir.json')),
                     '--report', str(report)])
            document = json.loads(checked(['query', 'losses', str(report), '--json']))
            rows = document['payload']
            losses = collections.Counter((row['code'], normalized(row['message'] or ''))
                                         for row in rows)
            write(out / (stem + '.losses.counts.tsv'), 'code\tmessage\tcount', losses)
finally:
    shutil.rmtree(scratch)
PYTHON
