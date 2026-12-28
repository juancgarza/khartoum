#!/bin/sh
# Only the worksheet dispatcher is provided by the browser.
set -eu
dir=$(dirname "$(realpath "$0")")
# Reserve the normal Linux stack allowance for the evaluator. Nested
# expressions must reach Blood's depth guard before exhausting the Wasm
# stack. Put it below the data section so an overflow cannot overwrite data.
exec "$KHARTOUM_WASM_LD" "$@" --stack-first -z stack-size=8388608 --allow-undefined-file="$dir/wasm-imports.txt"
