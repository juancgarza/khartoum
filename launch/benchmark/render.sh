#!/bin/sh
set -eu
cd "$(dirname "$0")"
root=$(cd ../.. && pwd)
mkdir -p ../.cache/benchmark
export OMP_NUM_THREADS=1 OPENBLAS_NUM_THREADS=1
(
    cd motion
    "$root/blood" pkg fetch
    "$root/blood" check
    "$root/blood" test
    "$root/blood" build --release -o director
    ./director > ../../.cache/benchmark/clock
)
node ../../benchmarks/report.cjs
node capture.cjs
for shape in wide portrait; do
    python3 cut.py "$shape" numbers ident
    if test "$shape" = wide; then sh short.sh; fi
    sh stage.sh "$shape"
    python3 cut.py "$shape" prologue knight assemble
    python3 cover.py "$shape"
    python3 audit.py "$shape"
done
sh viewer.sh
python3 kit.py
