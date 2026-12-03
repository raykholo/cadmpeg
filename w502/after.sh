#!/bin/bash
set -eu
mkdir -p w502/after
curl -fsSL https://raw.githubusercontent.com/artursharykin/SAE1550driveshaft/master/slprt/Yoke.SLDPRT -o w502/Yoke.SLDPRT
curl -fsSL https://raw.githubusercontent.com/PeachyBiscuits/SOLIDWORKS-Practice/main/SolidWorksPractice0.SLDPRT -o w502/SolidWorksPractice0.SLDPRT
for name in Yoke SolidWorksPractice0; do
 timeout 1200 cargo run -q --release -p cadmpeg --bin cadmpeg -- convert w502/$name.SLDPRT -o w502/after/$name.step --report w502/after/$name.json >w502/after/$name.log 2>&1 || true
 cargo run -q --release -p cadmpeg --bin cadmpeg -- query losses w502/after/$name.json >w502/after/$name.losses.txt
 cargo run -q --release -p cadmpeg --bin cadmpeg -- check w502/after/$name.step >w502/after/$name.check.txt 2>&1 || true
 for entity in OPEN_SHELL CLOSED_SHELL MANIFOLD_SOLID_BREP ADVANCED_FACE; do
  printf '%s %s ' "$name" "$entity"
  grep -c "$entity(" w502/after/$name.step || true
 done
 done
