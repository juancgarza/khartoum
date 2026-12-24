#!/usr/bin/env python3
"""Create deterministic local archives. The file list excludes mutable stores."""
import gzip
import hashlib
import io
import json
from pathlib import Path
import struct
import tarfile
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "release"
LINUX = "Khartoum-linux-x86_64"
OFFLINE = "Khartoum-offline"
# Keep the list explicit. A workbook the user creates next to an example
# must never become part of a build by accident.
SAMPLES = [
    "Expenses.csv", "Horses.csv", "Inventory.csv", "Formula-lab.khartoum",
    "Formula-lab-values.xlsx", "Stable-budget.khartoum", "Stable-budget.pdf",
    "races.jsonl.gz", "stable-sales.json",
]
COMMON = [
    "khartoum/Khartoum.html", "khartoum/Formula-lab.xlsx",
    "khartoum/design/review/play.html", "khartoum/automate.khm",
    "khartoum/audit.khm", "khartoum/forecast.khm", "khartoum/stable.tsv",
    "khartoum/web/lucide-license.txt", "khartoum/web/fonts/Anton-OFL.txt",
    "khartoum/web/fonts/OpenMono-OFL.txt", "vault/blood-license.txt",
    *("khartoum/examples/" + name for name in SAMPLES),
    *("licenses/" + name for name in [
        "blood-unicode.txt", "blood-dependencies.md", "ironcalc-mit.txt",
        "ironcalc-dependencies.md", "fflate.txt", "ssf.txt", "frac.txt"
    ]),
]
WEB = "khartoum/web/"
SITE = WEB + "dist/index.html"
SITE_FILES = [WEB + filename for filename in (
    "index.html", "vite.config.mjs", ".nvmrc", "README.md",
    "react/main.jsx", "react/test-site.mjs", "react/cloudflare.mjs",
    "react/test-cloudflare.mjs", "wrangler.workers.jsonc"
)]
PROJECT = COMMON + SITE_FILES + [
    SITE, "khartoum/engine.wasm", "vault/vault.wasm",
    "README.md", "DEVELOPMENT.md", "launch.sh", "blood", ".gitignore",
    "scripts/verify-install.py", "scripts/test-terminal.py", "scripts/wasm-env.sh", "scripts/package-release.py",
    "scripts/check-statistics.py",
    *("benchmarks/" + name for name in (
        "README.md", ".gitignore", "package.json", "package-lock.json",
        "run.cjs", "calc.py", "report.cjs", "docs.cjs", "template.html", "report.html",
        "results/engines.json", "results/browser.json", "results/verified.json",
        "workbook.cjs", "Khartoum-Benchmarks.xlsx", "Khartoum-Benchmarks.khartoum",
        "real/README.md", "real/prepare.py", "real/office.py", "real/common.cjs", "real/node.cjs",
        "real/open.cjs", "real/summary.cjs", "real/qualify.cjs", "real/round.sh", "real/combine.cjs",
        "real/aggregate.cjs", "real/check.cjs", "real/retention.cjs", "real/check-retention.cjs",
        "results/retention.json", "real/audit-workbook.py"
    )),
    "dusk/aurora.png", "khartoum/khartoum", "vault/vault", "vault/package.lock", "khartoum/package.lock",
    "vault/smoke.py", "vault/demo.sh", "vault/test.sh", "vault/build-browser.sh",
    "vault/wasm/prepare.py", "khartoum/build-web.sh",
    *(pkg + "/" + name for pkg in ("khartoum", "vault") for name in (
        "AGENTS.md", "README.md", ".gitignore"
    )),
    *("khartoum/web/" + name for name in (
        "package.json", "package-lock.json", "mark.svg", "wordmark.svg",
        "worksheet.html", "icons.json", "function-data.json", "wasm-link.sh",
        "wasm-imports.txt", "theme.py", "pack.py", "chart_fixture.py", "excel_fixture.py"
    )),
    *("khartoum/design/" + name for name in (
        "README.md", "build.py", "capture.cjs", "layers.cjs", "test.cjs",
        "calc.js", "workers.js", "prototype.js", "prototype.css", "identity.html", "tokens.html"
    )),
    *("khartoum/design/review/" + name + ".html" for name in (
        "identity", "tokens", "sheet", "sql", "objects", "redis",
        "mobile-sheet", "mobile-sql", "mobile-objects", "mobile-redis"
    )),
]
for pattern in ("khartoum/*.blood", "vault/*.blood", "vault/wasm/*.blood.in", "vault/tests/*.py",
                "vault/tests/*.cjs", "khartoum/web/*.js", "khartoum/web/*.cjs",
                "khartoum/web/*.css", "khartoum/web/fonts/*.woff2"):
    PROJECT.extend(p.relative_to(ROOT).as_posix() for p in ROOT.glob(pattern)
                   if p.is_file() and p.name != "codecs.js")

START = b"""Khartoum  /  Horse Sheets in Blood

Extract this archive and open Khartoum.html in a modern browser.
The workbook includes its own calculation engine, macros, SQL and fonts.
Use the workbook name menu to open examples/Formula-lab.khartoum.
Use Export to save an independent copy of your work.

Try entering 2500 in Expenses!D2. The March total becomes 4,980.
F1 finds commands. Click the horse mark to try another appearance.
The smaller Design-sandbox.html shows all four tabs with disposable data.

Real buckets, Redis and PostgreSQL clients need the connected Vault build.
The Linux archive contains the service, editable source and operating guide.
Do not open untrusted executable HTML files.
"""


def digest(data):
    return hashlib.sha256(data).hexdigest()


def source_bytes(name):
    path = ROOT / name
    if path.is_symlink() or path.resolve() != path or not path.is_file():
        raise ValueError(f"Missing or linked input {path}")
    data = path.read_bytes()
    if name in ("khartoum/khartoum", "vault/vault"):
        if data[:6] != b"\x7fELF\x02\x01" or struct.unpack_from("<H", data, 18)[0] != 62:
            raise ValueError(f"{name} must be an x86-64 Linux executable")
    return data


def contents(items):
    entries = {name: source_bytes(name) for name in items}
    if len(entries) != len(items):
        raise ValueError("Duplicate archive member")
    # Keep the private workspace link in the owner's checkout only.
    doc = "khartoum/design/README.md"
    if doc in entries:
        text = entries[doc].decode().splitlines()
        text[2] = "Open the [local sandbox](review/play.html). It uses the same self-contained HTML as frame 01."
        entries[doc] = ("\n".join(text) + "\n").encode()
    for name, data in entries.items():
        if (b"app.standardartifacts.com/" + b"boards/") in data or str(ROOT).encode() in data:
            raise ValueError(f"Local reference in {name}")
    return entries


def manifest(entries):
    return "".join(f"{digest(data)}  {name}\n" for name, data in sorted(entries.items())).encode()


def linux_archive(path):
    entries = contents(PROJECT)
    # Keep the data, standalone charts and source in this distribution. The
    # high-resolution film and its production sources live in the Git checkout.
    for doc in ("README.md", "benchmarks/README.md"):
        lines = entries[doc].decode().splitlines()
        for i, line in enumerate(lines):
            if "launch/output/Benchmarks/" in line:
                lines[i] = (line.split(" The [benchmark film]")[0] if doc == "README.md"
                            else line.split(" · [48-second film]")[0])
        entries[doc] = ("\n".join(lines) + "\n").encode()
    entries["SHA256SUMS"] = manifest(entries)
    with path.open("wb") as file, gzip.GzipFile(filename="", mode="wb", fileobj=file, mtime=0) as gz:
        with tarfile.open(fileobj=gz, mode="w|", format=tarfile.GNU_FORMAT) as archive:
            for name, data in sorted(entries.items()):
                member = tarfile.TarInfo(f"{LINUX}/{name}")
                member.size = len(data)
                executable = name in {"blood", "khartoum/khartoum", "vault/vault"} or name.endswith(".sh")
                member.mode = 0o755 if executable else 0o644
                archive.addfile(member, io.BytesIO(data))
    print(f"Packed {len(entries)} files in {path.name}")


def offline_archive(path):
    entries = {"Start here.txt": START}
    for name, data in contents(COMMON).items():
        if name.endswith("/play.html"):
            dest = "Design-sandbox.html"
        elif name.startswith(("khartoum/web/", "vault/")):
            dest = "licenses/" + Path(name).name
        else:
            dest = name.removeprefix("khartoum/")
        if dest in entries:
            raise ValueError(dest)
        entries[dest] = data
    entries["SHA256SUMS"] = manifest(entries)
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in sorted(entries.items()):
            member = zipfile.ZipInfo(f"{OFFLINE}/{name}")
            member.external_attr = 0o100644 << 16
            archive.writestr(member, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
    with zipfile.ZipFile(path) as archive:
        if archive.testzip() is not None or any(archive.read(f"{OFFLINE}/{n}") != d for n,d in entries.items()):
            raise ValueError("Offline archive verification failed")
    print(f"Packed and verified {len(entries)} files in {path.name}")


def web_archive(path, entries):
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in sorted(entries.items()):
            member = zipfile.ZipInfo(name)
            member.external_attr = 0o100644 << 16
            archive.writestr(member, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
    with zipfile.ZipFile(path) as archive:
        if any(archive.read(name) != data for name, data in entries.items()):
            raise ValueError("Site verification failed")
    print(f"Packed and verified {len(entries)} files in {path.name}")


def react_source():
    # No personal files, private board links, native service or build caches.
    allowed = {"package.json", "package-lock.json", "worksheet.html", "icons.json",
               "function-data.json", "bundle.cjs", "pack.cjs", "lucide-license.txt"}
    selected = [name for name in PROJECT if name.startswith(WEB) and
                (name in SITE_FILES or name[len(WEB):] in allowed or
                 name.startswith(WEB+"fonts/") or name.endswith((".css", ".js", ".svg")))]
    entries = {name[len(WEB):]:data for name,data in contents(selected).items()}
    config = json.loads(entries["package.json"])
    config["scripts"] = {name:cmd for name,cmd in config["scripts"].items()
                         if name not in ("bench", "samples", "test", "test:reference", "test:numeric")}
    config["scripts"]["test"] = "npm run test:site"
    # The independent reference oracle is used by the full source tests only.
    oracle = "@ironcalc/wasm-xlsx"
    del config["devDependencies"][oracle]
    lock = json.loads(entries["package-lock.json"])
    del lock["packages"][""]["devDependencies"][oracle]
    del lock["packages"]["node_modules/"+oracle]
    entries["package-lock.json"] = (json.dumps(lock, indent=2)+"\n").encode()
    entries["package.json"] = (json.dumps(config, indent=2)+"\n").encode()
    entries[".gitignore"] = b"node_modules/\ndist/\ndist-cloudflare/\n.wrangler/\ncodecs.js\nKhartoum.html\n"
    for name, data in contents(["khartoum/engine.wasm","vault/vault.wasm",
                                "khartoum/automate.khm","vault/blood-license.txt"]).items():
        entries["runtime/"+Path(name).name] = data
    for name in COMMON:
        if name.startswith("licenses/"):
            entries[name] = source_bytes(name)
    return entries


def cloudflare_assets(site):
    # Only publish the static files. No source, workbooks, or account config.
    folder = WEB + "dist-cloudflare/"
    names = ["index.html", "_headers", "404.html"]
    files = contents([folder + name for name in names])
    if files[folder + "index.html"] != site:
        raise ValueError("Cloudflare build is stale. Rebuild both Vite outputs.")
    if any(len(data) > 25 * 1024**2 for data in files.values()):
        raise ValueError("Cloudflare asset exceeds 25 MiB")
    return {name: files[folder + name] for name in names}


def main():
    OUT.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=OUT) as temp:
        dest = Path(temp)
        archives = [dest / (LINUX + ".tar.gz"), dest / (OFFLINE + ".zip")]
        archives.extend([dest / "Khartoum-static.zip", dest / "Khartoum-react-vite.zip",
                         dest / "Khartoum-cloudflare-pages.zip"])
        linux_archive(archives[0])
        offline_archive(archives[1])
        site = contents([SITE])[SITE]
        if b"data-vite" not in site or b'<script type="module">' not in site or b' src="./assets/' in site:
            raise ValueError("Build the self-contained Vite site first")
        web_archive(archives[2], {"index.html": site})
        web_archive(archives[3], react_source())
        web_archive(archives[4], cloudflare_assets(site))
        (dest / "SHA256SUMS").write_bytes(manifest({p.name:p.read_bytes() for p in archives}))
        for path in archives + [dest / "SHA256SUMS"]:
            path.replace(OUT / path.name)


if __name__ == "__main__":
    main()
