#!/usr/bin/env bash
set -euo pipefail
umask 077
if [[ ${1:-} != --worker ]]; then
    exec timeout --signal=TERM --kill-after=10 2690 bash "$0" --worker
fi
mkdir -p .lane/zout
python3 -I - <<'PY'
import pathlib, zipfile
out = pathlib.Path('.lane/zout/read2-status.tsv')
archive = pathlib.Path('.lane/in.zip')
if not archive.is_file():
    out.write_text('status\tcount\narchive_missing\t0\n')
    raise SystemExit(2)
with zipfile.ZipFile(archive) as source:
    members = [m for m in source.infolist() if not m.is_dir()]
    parts = [m for m in members if pathlib.PurePosixPath(m.filename).suffix.lower() == '.ipt']
out.write_text('status\tcount\narchive_members\t%d\npart_members\t%d\n' % (len(members), len(parts)))
PY
bash zread/read.sh
