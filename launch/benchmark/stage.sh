#!/bin/sh
# Blender 4.0.2 with Cycles and OpenImageDenoise. Resumes at a whole frame.
set -eu
cd "$(dirname "$0")"
export OMP_NUM_THREADS=2 OPENBLAS_NUM_THREADS=1
case "${1:-wide}" in
    wide)     export W=1920 SAMPLES=8 FRAMES=render   VERTICAL=0 ;;
    portrait) export W=1080 SAMPLES=7 FRAMES=portrait VERTICAL=1 ;;
    *) echo "Pass wide or portrait." >&2; exit 2 ;;
esac
export TAKE=dial SHOTS=0:60
"${BLENDER:-blender}" -b -t 2 --factory-startup --python-exit-code 1 --python stage.py
export TAKE=knight SHOTS=60:120,1200:1320
"${BLENDER:-blender}" -b -t 2 --factory-startup --python-exit-code 1 --python stage.py
