#!/usr/bin/env bash
set -euo pipefail
umask 077
# Keep the archive and all decoded material out of the result directory.
if [[ ${1:-} != --worker ]]; then
    exec timeout --signal=TERM --kill-after=10 2690 bash "$0" --worker
fi
root=$PWD
mkdir -p "$root/.lane/zout"
[[ -x zread/bin/cadmpeg && -f .lane/in.zip ]] || exit 2
scratch=$(mktemp -d "$root/.lane/inv-de15-XXXXXX")
trap 'rm -rf -- "$scratch"' EXIT
trap 'exit 124' TERM INT
python3 -I -c 'import zipfile,sys; zipfile.ZipFile(sys.argv[1]).extractall(sys.argv[2])' "$root/.lane/in.zip" "$scratch/input" >/dev/null 2>&1
python3 -I - "$root" "$scratch" <<'PY'
import collections, json, pathlib, re, subprocess, sys, time, zlib
root, tmp = map(pathlib.Path, sys.argv[1:])
cli = str(root/'zread/bin/cadmpeg')
out = root/'.lane/zout'
start = time.monotonic()
limit = 20_000_000
used = sum(p.stat().st_size for p in out.iterdir() if p.is_file())

def emit(name, data):
    global used
    data = data.encode() if isinstance(data, str) else data
    old = (out/name).stat().st_size if (out/name).exists() else 0
    if used-old+len(data) > limit:
        raise RuntimeError('output_cap')
    (out/name).write_bytes(data)
    used += len(data)-old

def run(*args):
    if time.monotonic()-start > 2600:
        raise RuntimeError('time_cap')
    p = subprocess.run(['timeout','60',cli,*map(str,args)], stdout=subprocess.PIPE,
                       stderr=subprocess.DEVNULL, timeout=65)
    return p.returncode, p.stdout

def payload(data):
    obj = json.loads(data)
    # Query command reports wrap the view and payload in the report body.
    def find(x):
        if isinstance(x, dict):
            if 'payload' in x and 'view' in x:
                return x['payload']
            for v in x.values():
                y = find(v)
                if y is not None:
                    return y
        return None
    return find(obj)

def query(*args):
    rc, b = run('query',*args,'--json')
    if rc: raise RuntimeError('query_failed')
    return payload(b)

def items(doc, arena, count):
    return query('item',doc,arena,'--head',count) or []

kinds = {
 '0c0074958f4a8f367f67fe821329cdbd':'hole_owner',
 '1c0ecfdd56421a02b314569215e830b1':'hole_value',
 '37e2b7caf54eea9d7f984ba83f1c1ab1':'frame_owner',
 '261b9fa9bc4dafc38f0570970a8313ce':'frame_row',
 '1184705be740b0fa1b2fceb7098af87d':'datum_frame',
 '7ed84d53':'datum_entry',
 '7a8f42a5':'datum_definition',
 '7b023e033049cd9ef91b87a259829c67':'datum_feature',
 '47596f34434bd3ef768f599a02d0efab':'datum_owner',
 'a7d4b06f6d472bf657d38bab5ce59050':'leader',
}
seed = {'hole_owner','hole_value','frame_row','datum_frame','leader'}
def kind(r):
    return next((v for k,v in kinds.items() if r['type_id'].startswith(k)), None)

emit('summary.tsv','label\tstatus\tcounts\n')
summary = 'label\tstatus\tcounts\n'
selected = []
# Paths and decoder diagnostics never enter exported output.
for i, src in enumerate(sorted((tmp/'input').rglob('*'))):
    if not src.is_file() or src.suffix.lower() != '.ipt': continue
    doc, report = tmp/'doc.json', tmp/'report.json'
    doc.unlink(missing_ok=True); report.unlink(missing_ok=True)
    rc, _ = run('dump',src,'-o',doc,'--report',report,'--force')
    if not doc.exists():
        summary += 'unselected\tdump_failed\t{}\n'
        emit('summary.tsv',summary); continue
    try:
        counts = query('counts',doc)
        arena = next(a for a in counts if a.endswith('.rse_records'))
        records = items(doc,arena,counts[arena])
        tally = collections.Counter(kind(r) for r in records if kind(r))
        if not seed.intersection(tally): continue
        label = 'f%02d' % (len(selected)+1)
        folder = tmp/label; folder.mkdir()
        doc.rename(folder/'doc.json')
        if report.exists(): report.rename(folder/'report.json')
        (folder/'records.json').write_text(json.dumps(records))
        with (tmp/'label-map.tsv').open('a') as f: f.write(label+'\t'+str(src)+'\n')
        selected.append((label,src,folder,counts,arena))
        summary += label+'\tselected\t'+json.dumps(dict(tally),sort_keys=True)+'\n'
        emit('summary.tsv',summary)
    except (RuntimeError, ValueError, StopIteration, KeyError):
        summary += 'unselected\tquery_failed\t{}\n'; emit('summary.tsv',summary)

for label,src,folder,counts,arena in selected:
    try:
        doc = folder/'doc.json'
        records = json.loads((folder/'records.json').read_text())
        byseg = collections.defaultdict(dict)
        for r in records: byseg[r['token']][r['ordinal']] = r
        # Export schema field names and types. Examples can contain source names.
        schema = query('schema','file',doc,arena)
        def strip(x):
            if isinstance(x,dict): return {k:strip(v) for k,v in x.items() if k not in ('example','arena')}
            if isinstance(x,list): return [strip(v) for v in x]
            return x
        emit(label+'-schema.json',json.dumps(strip(schema),indent=2))
        rows=[]
        for si,(token,segment) in enumerate(byseg.items()):
            targets=[r for r in segment.values() if kind(r)]
            if not targets: continue
            bulk=folder/('s%d.bulk'%si)
            rc,_=run('inspect','extract',src,'RSeStorage/B'+token,'-o',bulk,'--force')
            if rc: rows.append({'segment':si,'status':'extract_failed'}); continue
            b=bulk.read_bytes()
            if len(b)<18: continue
            if b[17]==1:
                decoder=zlib.decompressobj()
                expanded=decoder.decompress(b[18:],256*1024*1024)
                if not decoder.eof: raise RuntimeError('bulk_cap')
            elif b[17]==2:
                # The host may supply either supported Python Zstandard module.
                try:
                    import zstandard
                    expanded=zstandard.ZstdDecompressor().decompress(b[18:],max_output_size=256*1024*1024)
                except ImportError:
                    rows.append({'segment':si,'status':'zstandard_module_required'}); continue
            else: continue
            stream=folder/('s%d.expanded'%si); stream.write_bytes(expanded)
            seen=set()
            for r in targets:
                if r['ordinal'] in seen: continue
                seen.add(r['ordinal'])
                if len(seen)>512:
                    rows.append({'segment':si,'status':'record_cap'}); break
                off,n=r['payload_offset'],r['payload_len']
                raw=expanded[off:off+min(n,8192)]
                rc,hexbytes=run('inspect','hex',stream,'--offset',off,'--len',len(raw))
                if rc: continue
                # Release only references, string framing, and fixed frame fields.
                mask=['..']*len(raw)
                refs=[]; strings=[]
                for pos in range(max(0,len(raw)-3)):
                    word=int.from_bytes(raw[pos:pos+4],'little')
                    ordinal=(word & 0x7fffffff)-1
                    if ordinal in segment and (word & 0x80000000 or kind(r) in {'frame_row','datum_frame','datum_entry'}):
                        refs.append({'offset':pos,'ordinal':ordinal,'type_id':segment[ordinal]['type_id']})
                        mask[pos:pos+4]=[f'{x:02x}' for x in raw[pos:pos+4]]
                        if len(seen)<512 and segment[ordinal] not in targets:
                            targets.append(segment[ordinal])
                    length=word
                    if 0<length<=1024 and pos+4+2*length<=len(raw):
                        text=raw[pos+4:pos+4+length*2].decode('utf-16le',errors='replace')
                        if all(c.isprintable() or c in '\r\n\t' for c in text) and '\ufffd' not in text:
                            tags=[t for t in re.findall(r'<[A-Z][A-Z0-9_]*>',text) if t in {'<HDIA>','<THDCD>','<CBDIA>','<CSDIA>','<HDEP>','<THDDEP>','<CBDEP>','<CSANG>'}]
                            strings.append({'offset':pos,'code_units':length,'tags':tags,
                                            'shape':re.sub(r'[^<>\s]', 'x', re.sub(r'<[A-Z][A-Z0-9_]*>','<>',text))})
                if kind(r)=='datum_entry' and len(raw)==n and n>=12:
                    for j in range(n-12,n): mask[j]=f'{raw[j]:02x}'
                if kind(r)=='hole_value':
                    plain=bytes.fromhex('01000000000000000000000100000000')
                    at=raw.find(plain)
                    if at>=0:
                        for j in range(at,at+16): mask[j]=f'{raw[j]:02x}'
                    for st in strings:
                        if st['tags']:
                            end=st['offset']+4+2*st['code_units']
                            for j in range(end,min(end+16,len(raw))): mask[j]=f'{raw[j]:02x}'
                if kind(r)=='frame_row' and n in (82,102):
                    # Omit the version-28 identifier; all other fields are controls or references.
                    for j in list(range(min(82,len(raw))))+list(range(98,min(102,len(raw)))):
                        mask[j]=f'{raw[j]:02x}'
                rows.append({'segment':si,'ordinal':r['ordinal'],'kind':kind(r) or 'operand','type_id':r['type_id'],
                             'payload_len':n,'window_len':len(raw),'references':refs,'strings':strings,
                             'masked_hex':[' '.join(mask[j:j+16]) for j in range(0,len(mask),16)]})
        emit(label+'-records.json',json.dumps(rows,indent=2))
        report=folder/'report.json'
        if report.exists():
            rc,loss=run('query','losses',report,'--json')
            # Codes and fixed messages contain no model values or identities.
            loss_rows=payload(loss) if not rc else []
            safe=[]
            for row in loss_rows or []:
                code=row.get('code','') or ''
                if re.fullmatch(r'(inventor/)?pmi\.[a-z-]+',code):
                    safe.append({'code':code,'message':row.get('message')})
            emit(label+'-losses.json',json.dumps(safe,indent=2))
    except (RuntimeError,ValueError,KeyError,zlib.error,subprocess.TimeoutExpired):
        emit(label+'-status.txt','collection_incomplete\n')
PY
