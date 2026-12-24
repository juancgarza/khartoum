#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
export KHARTOUM_EDIT=night OPENBLAS_NUM_THREADS=1 OMP_NUM_THREADS=2 PYTHONPATH=".:${PYTHONPATH:-}"
sh night/prepare.sh
if [ -f .sound/night/lull.wav ]; then python3 night/mix.py; fi
test -f output/ASMR/Khartoum-ASMR.wav
python3 night/keyframes.py
python3 night/poster.py
python3 night/encode.py
python3 night/encode.py p
