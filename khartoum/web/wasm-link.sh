#!/bin/sh
# Only the worksheet dispatcher is provided by the browser.
set -eu
dir=$(dirname "$(realpath "$0")")
exec "$KHARTOUM_WASM_LD" "$@" --allow-undefined-file="$dir/wasm-imports.txt"
