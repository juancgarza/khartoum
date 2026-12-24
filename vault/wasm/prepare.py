"""Assemble the isolated, single-owner Wasm target from the pinned package.

Blood 0.0.19 otherwise links native wait-flag code into freestanding wasm.
The web worker uses only Database.open_memory_with_key and Fs.Empty.
No file lease is acquired, so no contention wait is needed on this target.
All changes apply only to the disposable build copy, never to native Vault.
"""
from pathlib import Path
import re

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
WORKSPACE = ROOT / ".blood/browser"
APP = WORKSPACE / "app"
LIB = WORKSPACE / "bsqlite"
digest = re.search(r'hash: "blake3:([a-f0-9]{64})"', (ROOT / "package.lock").read_text())[1]
pinned = ROOT / ".blood/pkgs" / digest


def write(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists() or path.read_text() != text:
        path.write_text(text)


write(WORKSPACE / "workspace.blood", 'Workspace { members: ["app", "bsqlite"] }\n')
for name in ["database.blood", "responses.blood", "storage.blood", "protocol.blood", "integrity.blood"]:
    write(APP / name, (ROOT / name).read_text())
for name in ["package.blood", "bridge.blood"]:
    write(APP / name, (HERE / (name+".in")).read_text())
if not (pinned / "package.blood").is_file():
    raise RuntimeError("Fetch the pinned bsqlite dependency with blood pkg fetch first")
keep = set()
for file in sorted(pinned.rglob("*.blood")):
    rel = file.relative_to(pinned)
    if file.name.endswith("_tests.blood") or "oracle" in rel.parts or "cabi" in rel.parts:
        continue
    text = file.read_text()
    if str(rel) == "package.blood":
        text = re.sub(r"(?m)^ *test_.*\n", "", text)
    if str(rel) == "storage/snapshot_guard/pin.blood":
        text, count = re.subn(r'(?ms)^priv fn guard_backoff_sleep\(ns: u64\) \{.*?^\}',
                              'priv fn guard_backoff_sleep(_ns: u64) {}', text)
        if count != 1:
            raise RuntimeError("Review the Wasm adapter after changing bsqlite versions")
    write(LIB / rel, text)
    keep.add(LIB / rel)
write(LIB / "workbook.blood", (HERE / "image.blood.in").read_text())
keep.add(LIB / "workbook.blood")
for file in LIB.rglob("*.blood"):
    if file not in keep:
        file.unlink()
