#!/bin/sh
# Khartoum and Vault share one loopback origin. The storage root is explicit
# so launching from another directory never silently creates another store.
set -eu
umask 077
root=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
data=${VAULT_DIR:-"$root/vault"}
app="$root/khartoum/Khartoum.html"
bin="$root/vault/vault"
usage() {
    cat <<'TEXT'
./launch.sh [--react] [--demo] [port]
./launch.sh [--demo] --check
./launch.sh [--demo] --backup NEW_DIRECTORY
./launch.sh --verify-backup BACKUP_DIRECTORY
./launch.sh [--demo] --restore BACKUP_DIRECTORY
./launch.sh [--demo] --gc

Open the printed URL in a browser. The regular store uses port 6389.
The separate sample store uses 6390. Set VAULT_DIR to relocate both.
Stop the service before checking, backing up or removing unreferenced blobs.
Restore requires an unused destination. It never replaces an existing store.
TEXT
}
if [ "${1:-}" = --react ]; then
    shift
    app="$root/khartoum/web/dist/index.html"
    if [ ! -r "$app" ]; then
        echo "Build the React site first with cd khartoum/web && npm ci && npm run build" >&2
        exit 1
    fi
fi
if [ "${1:-}" = --demo ]; then
    shift
    demo=yes
    data="$data/khartoum-demo"
    port=${1:-6390}
else
    demo=no
    port=${1:-6389}
fi
case "${1:-}" in
    --help|-h) usage; exit 0 ;;
    --check|--gc)
        if [ "$#" -ne 1 ]; then usage >&2; exit 2; fi
        ;;
    --backup|--restore|--verify-backup)
        if [ "$#" -ne 2 ] || [ -z "$2" ]; then usage >&2; exit 2; fi
        # Resolve a relative destination before changing to the store.
        case "$2" in /*) ;; *) set -- "$1" "$PWD/$2" ;; esac
        ;;
    *)
        case "$port" in ''|*[!0-9]*) usage >&2; exit 2 ;; esac
        if [ "$#" -gt 1 ] || ! [ "$port" -ge 1 ] || ! [ "$port" -le 65535 ]; then
            usage >&2; exit 2
        fi
        ;;
esac
if [ ! -x "$bin" ]; then
    if [ ! -x "$root/blood" ]; then
        echo "Missing executable vault/vault. Extract the Linux release with file permissions intact." >&2
        exit 1
    fi
    (cd "$root/vault" && ../blood pkg fetch && ../blood build --release)
fi
case "${1:-}" in
    --restore|--verify-backup)
        source_dir=$2
        if [ ! -f "$source_dir/VAULT_BACKUP" ] || [ ! -f "$source_dir/objects/catalog.db" ]; then
            echo "Choose a completed Vault backup directory." >&2; exit 1
        fi
        if [ "$1" = --verify-backup ]; then
            cd -- "$source_dir"
            exec "$bin" --verify-backup
        fi
        sample=no
        if [ -f "$source_dir/objects/.khartoum-sample" ]; then sample=yes; fi
        if [ "$demo" != "$sample" ]; then
            echo "Use --demo only for a backup created in demo mode." >&2; exit 1
        fi
        mkdir -p -- "$data"
        data=$(CDPATH= cd -- "$data" && pwd)
        if [ -e "$data/objects" ] || [ -L "$data/objects" ]; then
            echo "Store already exists. Set VAULT_DIR to an unused directory." >&2; exit 1
        fi
        # Validate and copy only referenced data. Work on the destination
        # filesystem so the final no-replace rename is atomic on Linux.
        scratch=$(mktemp -d "$data/.restore.XXXXXXXX")
        trap 'rm -rf -- "$scratch"' EXIT
        trap 'exit 1' HUP INT TERM
        if ! (cd -- "$source_dir" && "$bin" --restore-to "$scratch/verified") 2>"$scratch/log"; then
            cat "$scratch/log" >&2; exit 1
        fi
        if grep -q '^Legacy backup' "$scratch/log"; then
            echo "Legacy backup. Database file checksums unavailable." >&2
        fi
        mv -nT -- "$scratch/verified/objects" "$data/objects"
        if [ -e "$scratch/verified/objects" ]; then
            echo "The destination changed. No existing store was replaced." >&2; exit 1
        fi
        echo "Verified and restored to $data/objects" >&2
        exit 0
        ;;
    --check|--gc|--backup)
        if [ ! -f "$data/objects/catalog.db" ]; then
            echo "No Vault store in $data" >&2; exit 1
        fi
        cd -- "$data"
        exec "$bin" "$@"
        ;;
esac
if [ ! -r "$app" ]; then
    "$root/khartoum/build-web.sh"
fi
mkdir -p -- "$data"
cd -- "$data"
echo "Store: $PWD/objects" >&2
if [ "$demo" = yes ]; then
    exec "$bin" "$port" --app "$app" --demo "$root/khartoum/examples"
fi
exec "$bin" "$port" --app "$app"
