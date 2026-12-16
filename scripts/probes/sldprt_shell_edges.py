# SPDX-License-Identifier: Apache-2.0
"""Count shell-edge witnesses. Print counts only; retain no source identifiers.

Pass --binary, --inputs and --scratch. Optional --graph-helper is the
cadmpeg-parasolid shell_edge_graph example. Without it source causes stay unread.
The helper reads inflated primary streams; incomplete or delta-only evidence
must not establish a missing BODY or FIN. Run each revision with the same inputs.
"""
import argparse
import base64
import collections
import concurrent.futures
import json
import pathlib
import subprocess
import tempfile
import zlib


def run(binary, args, data=None):
    return subprocess.run(
        ['nice', '-n', '10', 'timeout', '120', str(binary), *map(str, args)],
        input=data, stdin=subprocess.DEVNULL if data is None else None,
        capture_output=True, check=False,
    )


def walk(value):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from walk(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk(child)


def key(value):
    return str(value).rsplit('#', 1)[-1]


def source_graph(ir, helper):
    if not helper:
        return None
    source = ir.get('source', {}).get('attributes', {})
    active = source.get('active_parasolid_block')
    # A snapshot alone cannot prove that a delta removed or retained a node.
    retained = [r for r in walk(ir) if r.get('stream') == active and 'bytes' in r]
    graphs = []
    for record in retained:
        payload = record['bytes']
        if payload.get('kind') != 'inline':
            continue
        raw = base64.b64decode(payload['data'])
        candidates = [raw]
        magic = bytes.fromhex('231dd571da8148a2a85898b21b89ef99')
        if raw.startswith(magic) and len(raw) >= 24:
            size = int.from_bytes(raw[20:24], 'little')
            candidates.append(zlib.decompress(raw[24:24 + size]))
        for candidate in candidates:
            result = run(helper, [], candidate)
            if result.returncode == 0:
                graph = json.loads(result.stdout)
                if graph['complete']:
                    graphs.append(graph['nodes'])
    return graphs[0] if len(graphs) == 1 else None


def analyze(g, nodes):
    out = collections.Counter()
    for arena in ('faces', 'edges', 'coedges'):
        out['decoded:' + arena] = len(g[arena])
    bodies = {x['id']: x for x in g['bodies']}
    regions = {x['id']: x for x in g['regions']}
    shells = {x['id']: x for x in g['shells']}
    faces = {x['id']: x for x in g['faces']}
    loops = {x['id']: x for x in g['loops']}
    edges = {x['id']: x for x in g['edges']}
    uses = collections.defaultdict(list)
    for c in g['coedges']:
        face = faces[loops[c['owner_loop']]['face']]
        uses[face['shell'], c['edge']].append(c)
    by_kind_id = collections.defaultdict(list)
    by_xmt = {}
    for n in nodes or []:
        by_kind_id[n['kind'], str(n.get('id'))].append(n)
        by_xmt[n['xmt']] = n

    def unique(kind, identity):
        found = by_kind_id[kind, key(identity)]
        return found[0] if len(found) == 1 else {}

    for (sid, eid), coedges in uses.items():
        if len(coedges) != 1:
            continue
        out['one-use-edges'] += 1
        body = bodies[regions[shells[sid]['region']]['body']]
        out['projected-kind:' + body['kind']] += 1
        source_body = unique(12, body['id'])
        if source_body:
            out['body-source:stored-type-' + str(source_body.get('body_type', 'unread'))] += 1
        else:
            out['body-source:unresolved'] += 1
        ends = edges[eid].get('ends', {})
        out['ends:' + ('closed' if ends.get('start') and ends.get('start') == ends.get('end') else 'open-or-unread')] += 1
        edge = unique(16, eid)
        fin = by_xmt.get(int(key(coedges[0]['id'])), {})
        if fin.get('kind') != 17 or fin.get('edge') != edge.get('xmt'):
            fin = by_xmt.get(edge.get('halfedge'), {})
        other = by_xmt.get(fin.get('other'), {})
        loop = by_xmt.get(other.get('loop'), {})
        face = by_xmt.get(loop.get('face'), {})
        shell = by_xmt.get(face.get('shell'), {})
        if not edge or not fin:
            cause = 'source-unread'
        elif not other:
            cause = 'partner-null' if fin.get('other') == 1 else 'partner-unresolved'
        elif other.get('edge') != edge['xmt']:
            cause = 'partner-other-edge'
        elif other.get('loop') == 1:
            cause = 'partner-no-loop'
        elif not face:
            cause = 'partner-face-unresolved'
        else:
            decoded = [f for f in g['faces'] if key(f['id']) == str(face.get('id'))]
            if not decoded:
                cause = 'partner-face-not-projected'
            elif len(decoded) > 1:
                cause = 'partner-face-multiple-projections'
            elif decoded[0]['shell'] != sid:
                source_shell = unique(13, sid)
                cause = ('partner-other-region' if shell.get('region') != source_shell.get('region') else 'partner-other-shell')
            else:
                cause = 'partner-same-shell-use-missing'
        out['cause:' + cause] += 1
        if edge:
            out['source-curve:' + ('null' if edge.get('curve') == 1 else 'present-or-unread')] += 1
            out['source-fins:' + str(sum(n.get('kind') == 17 and n.get('edge') == edge['xmt'] for n in nodes))] += 1
        duplicates = [e for e in g['edges'] if e['id'] != eid and ends and {e.get('ends', {}).get('start'), e.get('ends', {}).get('end')} == {ends.get('start'), ends.get('end')}]
        out['duplicate-endpoint-pair:' + ('candidate' if duplicates else 'none')] += 1
    return out


def one(path, args):
    try:
        result = run(args.binary, ['check', path, '--json'])
        report = json.loads(result.stdout)
        codes = [o['code'].get('value', {}).get('code') for o in walk(report)
                 if 'message' in o and isinstance(o.get('code'), dict)]
        out = collections.Counter({'parts': 1})
        affected = 'topology.shell-edge-unpaired' in codes
        out['affected-parts' if affected else 'unaffected-parts'] += 1
        with tempfile.TemporaryDirectory(dir=args.scratch) as temp:
            dest = pathlib.Path(temp) / 'model.json'
            result = run(args.binary, ['dump', path, '-o', dest])
            if result.returncode or not dest.exists():
                return out + collections.Counter({'dump-failed': 1})
            ir = json.loads(dest.read_text())
            ir = ir.get('document', ir)
            g = ir['geometry']
            for arena in ('faces', 'edges', 'coedges'):
                out['all-parts:' + arena] += len(g[arena])
            if affected:
                nodes = source_graph(ir, args.graph_helper)
                out['source-graph:read' if nodes is not None else 'source-graph:unread'] += 1
                out.update(analyze(g, nodes))
        return out
    except Exception:
        return collections.Counter({'probe-failed': 1})


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ('binary', 'inputs', 'scratch'):
        parser.add_argument('--' + name, type=pathlib.Path, required=True)
    parser.add_argument('--graph-helper', type=pathlib.Path)
    args = parser.parse_args()
    args.scratch.mkdir(parents=True, exist_ok=True)
    files = [p for p in args.inputs.rglob('*') if p.suffix.lower() == '.sldprt']
    total = collections.Counter()
    with concurrent.futures.ThreadPoolExecutor(4) as pool:
        for counts in pool.map(lambda p: one(p, args), files):
            total.update(counts)
    for name, count in sorted(total.items()):
        print(name, count)
    if not total['affected-parts'] or total['probe-failed']:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
