#!/usr/bin/env bash
set -eu
: "${BBQ_ZIP:?BBQ_ZIP is required}"
cd "$(dirname "$0")/.."
export PYTHONDONTWRITEBYTECODE=1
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

binary = 'zread/bin/cadmpeg'
out = Path('.lane/rel-old4')
out.mkdir(parents=True, exist_ok=True)
source = Path('crates/cadmpeg-codec-solidedge/src/assembly/relations.rs').read_text()
known = set(re.findall(r'const \w+_CLASS: &str = "(CLSID_[^"\n]*Constraint)";', source))
known = {c.removeprefix('CLSID_') for c in known}

def relation(c):
    return c.endswith('Constraint')


def label(c):
    return 'withheld' if any(x in c for x in ('/', '\\', '@')) else c


def accepted(c):
    return c.removeprefix('CLSID_') in known | {'JMembassy', 'JAsmReference'}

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
    names = [e['path'] for e in document.get('entries', []) if e.get('kind') == 'stream']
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


def write(name, header, rows):
    text = header + '\n' + ''.join('\t'.join(map(str, row)) + '\n' for row in rows)
    data = text.encode('utf-8')
    if len(data) >= 1024 * 1024:
        raise ValueError('table exceeds size limit')
    (out / (name + '.counts.tsv')).write_bytes(data)


def references(b, ids):
    for at in range(8, len(b) - 3):
        target = u32(b, at)
        if target in ids:
            yield at, target


prefix, entries = [], []
classes = collections.Counter()
# The lane's scratch restriction takes precedence over the older /tmp convention.
scratch = Path(tempfile.mkdtemp(dir=out))
try:
    archive = Path(os.environ['BBQ_ZIP'])
    result = run_binary(['inspect', 'container', str(archive), '--json'], 60)
    if result.returncode:
        raise ValueError('archive container failed')
    names = sorted(e['name'] for e in json.loads(result.stdout)['entries']
                   if e['name'].lower().endswith('.asm'))
    if len(names) != 4:
        raise ValueError('expected four assembly members')
    for fi, name in enumerate(names):
        path = scratch / (str(fi) + '.asm')
        path.write_bytes(extract(archive, name))
        groups = records({s: extract(path, s) for s in
                          ('PSMtypetable', 'PSMspacemap/0x00000000', 'PSMcluster0')})
        ids = {u32(b, 4): (c, b) for c, group in groups.items() for b in group}
        relations = {i for i, (c, b) in ids.items() if relation(c)}
        lists = groups.get('Constraints Collection Object', [])
        if not lists:
            raise ValueError('relation collection absent')
        for li, b in enumerate(lists):
            for at in range(min(len(b), 64)):
                short = u16(b, at) if at + 2 <= len(b) else '-'
                word = u32(b, at) if at + 4 <= len(b) else None
                target = ids.get(word)
                prefix.append((fi, li, int(li == 0), 'Constraints Collection Object',
                               len(b), at, b[at], short, word if word is not None else '-',
                               int(target is not None), label(target[0]) if target else '-'))
            for start in range(41):
                for stride in (4, 5, 8, 9):
                    at, hits, seen = start, 0, set()
                    while at + 4 <= len(b) and u32(b, at) in relations:
                        seen.add(u32(b, at))
                        hits += 1
                        at += stride
                    entries.append((fi, li, int(li == 0), start, stride, hits,
                                    len(seen), len(relations), int(seen == relations)))
        picks = {i for i, (c, b) in ids.items()
                 if c.removeprefix('CLSID_') == 'JMembassy'}
        # Shifted slots can resolve to alternate pick classes.
        picks |= {target for ident in relations
                  for at, target in references(ids[ident][1], ids)
                  if not accepted(ids[target][0])}
        for role, selected in (('relation', relations), ('pick-candidate', picks - relations)):
            for ident in sorted(selected):
                for at, target in references(ids[ident][1], ids):
                    c = ids[target][0]
                    if not accepted(c):
                        classes[(fi, role, label(c))] += 1
finally:
    shutil.rmtree(scratch)

write('prefix', 'file\tlist_ordinal\tdecoder_selected\tclass\tlength\toffset\tu8\tu16_le\tu32_le\tresolves\ttarget_class', prefix)
write('entries', 'file\tlist_ordinal\tdecoder_selected\tstart\tstride\tconsecutive\tunique_relations\ttotal_relations\tcovers_all', entries)
write('classes', 'file\tsource_role\ttarget_class\treference_slots',
      [(*key, count) for key, count in sorted(classes.items())])
PYTHON
