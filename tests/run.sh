#!/bin/bash
# tests/run.sh [cases per part] [seed]: three parts side by side, then the hard cases with shared names
cd "$(dirname "$0")/.."; D=$(mktemp -d "${TMP_DIR:-$PWD}/rnd.XXXX"); trap 'rm -rf "$D"' EXIT
for i in 1 2 3; do (python3 tests/reviews.py make $D/$i ${1:-400} ${2:-1}-$i && node tests/batch.mjs $D/$i && python3 tests/reviews.py check $D/$i) > $D/$i.log 2>&1 & done; wait; cat $D/*.log
for i in 1 2 3; do (python3 tests/shared.py make $D/s$i ${1:-400} ${2:-1}-$i && node tests/batch.mjs $D/s$i && python3 tests/shared.py check $D/s$i) > $D/s$i.log 2>&1 & done; wait; cat $D/s?.log
python3 tests/many.py make $D/m && node tests/batch.mjs $D/m && python3 tests/many.py check $D/m
