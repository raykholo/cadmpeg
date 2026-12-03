#!/bin/bash
set -eu
mkdir -p w502/out
curl -fsSL https://raw.githubusercontent.com/artursharykin/SAE1550driveshaft/master/slprt/Yoke.SLDPRT -o w502/Yoke.SLDPRT
curl -fsSL https://raw.githubusercontent.com/PeachyBiscuits/SOLIDWORKS-Practice/main/SolidWorksPractice0.SLDPRT -o w502/SolidWorksPractice0.SLDPRT
for name in Yoke SolidWorksPractice0; do
 timeout 1200 cargo run -q --release -p cadmpeg --bin cadmpeg -- convert w502/$name.SLDPRT -o w502/out/$name.step --report w502/out/$name.json >w502/out/$name.log 2>&1 || true
 cargo run -q --release -p cadmpeg --bin cadmpeg -- query losses w502/out/$name.json >w502/out/$name.losses.txt
 for entity in OPEN_SHELL CLOSED_SHELL MANIFOLD_SOLID_BREP ADVANCED_FACE; do
  printf '%s %s ' "$name" "$entity"
  grep -c "$entity(" w502/out/$name.step || true
 done
 done
