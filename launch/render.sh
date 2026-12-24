#!/bin/sh
set -eu
cd "$(dirname "$0")"
export OMP_NUM_THREADS=2 OPENBLAS_NUM_THREADS=1
if [ -x ../blood ]; then
    compiler="$(pwd)/../blood"
else
    compiler=$(command -v blood)
fi
mkdir -p .cache output
(cd motion && "$compiler" pkg fetch && "$compiler" check && "$compiler" test && "$compiler" build --release -o director && ./director > ../.cache/moves)
g++ -std=c++17 -O3 -ffast-math -fopenmp -march=native -shared -fPIC keyboard.cpp -o .cache/keys.so
python3 render_keys.py
python3 encode.py
python3 encode.py p
python3 poster.py
