#!/bin/sh
set -eu
cd "$(dirname "$0")"
root=$(CDPATH= cd .. && pwd)
. "$root/scripts/wasm-env.sh"
setup_khartoum_wasm "$root"
"$root/blood" pkg fetch
python3 wasm/prepare.py
cd .blood/browser
# Blood 0.0.19 associates a relative store with the outer .blood directory
# on a second build. Name the worker's own store explicitly on every run.
"$root/blood" --db "$PWD/.blood/store-main" build vault --target wasm32-unknown-unknown --emit cdylib --release -o ../../vault.wasm
