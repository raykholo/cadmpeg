#!/bin/bash
set -eu
mkdir -p .lane/tmp
export TMPDIR="$PWD/.lane/tmp"
export PYTHONDONTWRITEBYTECODE=1
python3 builders/gen/generate.py
sha256sum builders/dist/nx/* > .lane/generated-before.sha
python3 builders/gen/generate.py
sha256sum builders/dist/nx/* > .lane/generated-after.sha
cmp .lane/generated-before.sha .lane/generated-after.sha
BASE_SHA=$(git merge-base HEAD origin/main) python3 builders/gen/version_guard.py
for shard in 0 1 2 3; do
 python3 builders/ci/unit.py --shards 4 --shard "$shard" > ".lane/shard-$shard.log" 2>&1 || { cat ".lane/shard-$shard.log"; exit 1; }
done
