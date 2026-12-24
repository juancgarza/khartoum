#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
if [ -x ../blood ]; then
    compiler="$(pwd)/../blood"
else
    compiler=$(command -v blood)
fi
mkdir -p .cache/night output/ASMR
(cd night/motion && "$compiler" pkg fetch && "$compiler" check && "$compiler" test && "$compiler" build --release -o director && ./director > ../../.cache/night/moves)
g++ -std=c++17 -O3 -ffast-math -fopenmp -march=native -shared -fPIC keyboard.cpp -o .cache/night/keys.so
