#!/bin/sh
# A fresh process per adapter. Each engine goes first, second and third once.
set -eu
cd "$(dirname "$0")"
case "$1" in
  1) real="khartoum calc hyperformula"; controls=khartoum,hyperformula,calc ;;
  2) real="calc hyperformula khartoum"; controls=hyperformula,calc,khartoum ;;
  3) real="hyperformula khartoum calc"; controls=calc,khartoum,hyperformula ;;
  *) echo 'Usage: sh round.sh 1|2|3' >&2; exit 2 ;;
esac
out="../.out/round-$1"
mkdir -p "$out"
for name in $real; do
    if [ "$name" = calc ]; then
        "${PYTHON:-python3}" office.py --time
    else
        node node.cjs "$name" --time
    fi
    mv "../.out/verified/timed-$name.json" "$out/"
done
ENGINE_ORDER=$controls node ../run.cjs > "$out/engines.json"
node ../../khartoum/web/bench.cjs > "$out/browser.json"
echo "Round $1 complete."
