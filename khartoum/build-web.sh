#!/bin/sh
set -eu
cd "$(dirname "$0")"
root=$(CDPATH= cd .. && pwd)
( cd "$root/vault" && ./build-browser.sh )
. "$root/scripts/wasm-env.sh"
setup_khartoum_wasm "$root"
export KHARTOUM_WASM_LD="$BLOOD_WASM_LD"
export BLOOD_WASM_LD="$PWD/web/wasm-link.sh"
"$root/blood" build khartoum --target wasm32-unknown-unknown --emit cdylib --release -o engine.wasm
cd web
if [ ! -x node_modules/.bin/esbuild ]; then npm ci; fi
npm run build:offline
