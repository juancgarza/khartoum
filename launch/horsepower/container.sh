#!/usr/bin/env bash
# Inside the optional CPU renderer. Only the first run needs network access.
set -euo pipefail
pin=813049a7564e07e7aff98d71305625f06a2da430
studio="$PWD/launch/.cache/bloodshot/studio"
mkdir -p "$HOME" "$XDG_RUNTIME_DIR"
chmod 700 "$XDG_RUNTIME_DIR"
if [[ ! -d "$studio/.git" ]];then
    git clone --no-checkout --filter=blob:none https://github.com/anomalyco/bloodshot.git "$studio"
    git -C "$studio" checkout --detach "$pin"
fi
if [[ "$(git -C "$studio" rev-parse HEAD)" != "$pin" ]];then
    echo "The existing studio is at another revision. Use a fresh extraction for the pinned build." >&2
    exit 2
fi
if [[ ! -x "$studio/.toolchain/blood-0.0.23-f3fc22cb0/bin/blood" ]];then
    (cd "$studio"; ./scripts/bloodshot setup)
fi
exec bash launch/horsepower/render.sh "$@"
