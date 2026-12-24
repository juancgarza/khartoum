#!/bin/sh
# Run against a local Vault instance. Use unique keys and clean up after the demo.
set -eu
cd "$(dirname "$0")"
port=${1:-6389}
base="http://127.0.0.1:$port"
if ! command -v redis-cli >/dev/null; then
    export PATH="$PWD/../.toolchain/usr/bin:$PATH"
    export LD_LIBRARY_PATH="$PWD/../.toolchain/usr/lib/x86_64-linux-gnu:${LD_LIBRARY_PATH:-}"
fi
redis() { redis-cli -h 127.0.0.1 -p "$port" "$@"; }
tmp=$(mktemp -d)
key="demo/${tmp##*/}"
trap 'rm -f "$tmp/check.png"; rmdir "$tmp"' EXIT
redis ping
curl -fsS -T ../dusk/aurora.png "$base/$key.png"
redis --raw -D '' get "$key.png" > "$tmp/check.png"
cmp ../dusk/aurora.png "$tmp/check.png"
echo "HTTP upload matches Redis download"
redis incr "$key:views"
redis incr "$key:views"
printf 'HTTP reads the counter as '
curl -fsS "$base/$key:views"
printf '\n'
curl -fsS -X DELETE "$base/$key.png"
redis del "$key:views" >/dev/null
