#!/bin/bash
# CC0-1.0. buildq --work job: FreeCAD fixtures -> reference STEP + mesh, then Pillow renders. Output in thumbs-out/.
set -eu
export TMPDIR=${TMPDIR:-/var/tmp/fl-thumbs}; mkdir -p "$TMPDIR" thumbs-out
export CFR_ROOT=$PWD
for v in 1.1.4; do
  nice generated/freecad/run.sh $v tools-thumbs/extract_mesh.py "$PWD/thumbs-out"
done
python3 -c "import PIL, numpy" 2>/dev/null || { python3 -m venv --system-site-packages "$TMPDIR/venv" && "$TMPDIR/venv/bin/pip" -q install pillow numpy; PY="$TMPDIR/venv/bin/python"; }
${PY:-python3} tools-thumbs/render_mesh.py thumbs-out
rm -f thumbs-out/*.mesh.json.bak
ls thumbs-out | wc -l
