#!/bin/bash
set -u
mkdir -p w502/gates
status=0
cargo fmt --all -- --check >w502/gates/fmt.log 2>&1 || status=1
cargo test -q -p cadmpeg-codec-sldprt >w502/gates/sldprt.log 2>&1 || status=1
cargo test -q -p cadmpeg-ir eval:: >w502/gates/ir.log 2>&1 || status=1
cargo clippy -q -p cadmpeg-codec-sldprt -p cadmpeg-ir --all-targets -- -D warnings >w502/gates/clippy.log 2>&1 || status=1
exit "$status"
