# Source from a build script. Prefer an explicit linker, then the pinned local
# toolchain, then the matching system LLD. Keep native builds independent.
setup_khartoum_wasm() {
    # BLOOD_CPU selects a native CPU. Passing it through to wasm32 can
    # make LLVM 19 fail during WebAssembly instruction selection at link.
    unset BLOOD_CPU
    llvm="$1/.toolchain/llvm19/usr"
    if [ -n "${KHARTOUM_WASM_LD:-}" ]; then
        BLOOD_WASM_LD="$KHARTOUM_WASM_LD"
    elif [ -n "${BLOOD_WASM_LD:-}" ]; then
        :
    elif [ -x "$llvm/lib/llvm-19/bin/wasm-ld" ]; then
        export PATH="$llvm/lib/llvm-19/bin:$PATH"
        export LD_LIBRARY_PATH="$llvm/lib/x86_64-linux-gnu${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}"
        BLOOD_WASM_LD="$llvm/lib/llvm-19/bin/wasm-ld"
    else
        BLOOD_WASM_LD=$(command -v wasm-ld-19 || command -v wasm-ld || true)
    fi
    if [ -z "$BLOOD_WASM_LD" ] || ! command -v "$BLOOD_WASM_LD" >/dev/null 2>&1; then
        echo "Install wasm-ld 19 or set BLOOD_WASM_LD to its path." >&2
        return 127
    fi
    # Blood emits LLVM IR for the target. On distributions with versioned
    # tools, the system clang may be older than the selected WebAssembly LLD.
    linker=$(command -v "$BLOOD_WASM_LD")
    bindir=$(dirname "$(realpath "$linker")")
    if [ -x "$bindir/clang" ]; then
        export PATH="$bindir:$PATH"
    fi
    export BLOOD_WASM_LD
}
