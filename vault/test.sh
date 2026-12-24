#!/bin/sh
# The Python suites each launch their own temporary, loopback-only store.
set -eu
cd "$(dirname "$0")"
export VAULT_BIN="${VAULT_BIN:-$PWD/vault}"
if [ ! -x "$VAULT_BIN" ]; then
  echo "Build vault first with ../blood build --release" >&2
  exit 1
fi
for suite in smoke.py tests/sql.py tests/s3.py tests/signing.py tests/multipart.py tests/keys.py tests/streams.py tests/groups.py tests/recovery.py tests/mixed.py tests/demo.py \
             tests/tags.py tests/notifications.py tests/select_object.py tests/checksums.py tests/postgres.py tests/savepoints.py tests/copy_sql.py tests/extended.py; do
  echo "Running $suite"
  python3 -u "$suite"
done
