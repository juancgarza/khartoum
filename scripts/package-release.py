#!/usr/bin/env python3
"""Create deterministic local archives. The file list excludes mutable stores."""
import gzip
import io
import json
from pathlib import Path
import tarfile
import tempfile
import zipfile

from package_agent import AGENT, AGENT_BUILD, AGENT_SAMPLES, NOTICES, STARTER, agent_archive
from release_files import ROOT, prepare_guides, contents, manifest, source_bytes, web_archive


OUT = ROOT / "release"
LINUX = "Khartoum-linux-x86_64"
OFFLINE = "Khartoum-offline"
# Keep the list explicit. A workbook the user creates next to an example
# must never become part of a build by accident.
SAMPLES = [
    "Expenses.csv", "Horses.csv", "Inventory.csv", "Formula-lab.khartoum",
    "Formula-lab-values.xlsx", "Stable-budget.khartoum", "Stable-budget.pdf",
    "Tack-Room.khartoum", "Tack-Room.xlsx", "Tack-Room-values.xlsx",
    "Grandstand.khartoum", "Grandstand.xlsx", "Paddock.khartoum", "Paddock.xlsx",
    "Gatehouse.khartoum", "Gatehouse.xlsx", "Silks.khartoum", "Silks.xlsx",
    "Steeplechase.khartoum", "Steeplechase.xlsx", "Box-Office.khartoum", "Box-Office.xlsx",
    "Playbill.khartoum", "Playbill.xlsx", "Weekend.khartoum", "Weekend.xlsx",
    *AGENT_SAMPLES,
    "Compatibility.khartoum", "Compatibility.xlsx",
    "monthly/May.xlsx", "monthly/June.xlsx", "House-Close.xlsx", "House-Close.khartoum",
    "races.jsonl.gz", "stable-sales.json",
]
COMMON = [
    "CHANGELOG.md", "benchmarks/compatibility.html",
    "khartoum/Khartoum.html", "khartoum/Formula-lab.xlsx",
    "khartoum/docs/excel.md", "khartoum/docs/formula-language.md", "khartoum/docs/forecasting.md",
    "khartoum/docs/analysis.md", "khartoum/docs/compatibility.md", "khartoum/docs/agent.md",
    "khartoum/design/review/play.html", "khartoum/automate.khm",
    "khartoum/audit.khm", "khartoum/forecast.khm", "khartoum/stable.tsv",
    "khartoum/ticket-sales.khm", "khartoum/ticket-sales.tsv",
    *("khartoum/examples/" + name for name in SAMPLES),
    *NOTICES,
]
WEB = "khartoum/web/"
SITE = WEB + "dist/index.html"
SITE_FILES = [WEB + filename for filename in (
    "index.html", "vite.config.mjs", ".nvmrc", "README.md",
    "react/main.jsx", "react/test-site.mjs", "react/test-guides.mjs", "react/cloudflare.mjs",
    "react/test-cloudflare.mjs", "wrangler.workers.jsonc"
)]
PROJECT = COMMON + SITE_FILES + AGENT_BUILD + [
    "scripts/package_agent.py", "scripts/release_files.py", "scripts/verify-agent.py", "scripts/make-marquee.py",
    *("khartoum/agent/" + name for name in (
        "api.cjs", "ask.cjs", "build.cjs", "check-review.cjs", "check-workbooks.cjs",
        "cli.cjs", "mcp.cjs", "batch.cjs", "package.json", "package-lock.json",
    )),
    SITE, "khartoum/engine.wasm", "vault/vault.wasm",
    "README.md", "DEVELOPMENT.md", "launch.sh", "blood", ".gitignore",
    "scripts/verify-install.py", "scripts/verify-web.py", "scripts/verify-rebuild.cjs", "scripts/test-terminal.py", "scripts/wasm-env.sh", "scripts/package-release.py",
    "scripts/check-statistics.py", "scripts/check-loans.py", "scripts/check-lookups.cjs", "scripts/unicode-case.py", "scripts/check-unicode.cjs",
    *("benchmarks/" + name for name in (
        "README.md", ".gitignore", "package.json", "package-lock.json",
        "run.cjs", "calc.py", "report.cjs", "docs.cjs", "template.html", "report.html",
        "results/engines.json", "results/browser.json", "results/verified.json",
        "workbook.cjs", "Khartoum-Benchmarks.xlsx", "Khartoum-Benchmarks.khartoum",
        "real/compatibility/index.html", "real/compatibility/style.css", "real/compatibility/app.js",
        "real/compatibility/lookup.js", "real/compatibility/scanner.cjs", "real/compatibility/scanner.test.cjs",
        "real/compatibility/workbook.js", "real/compatibility/workbook.test.cjs", "real/compatibility/file-finder.js",
        "real/compatibility/build.cjs", "real/compatibility/check.cjs", "real/compatibility/check-inventory.cjs",
        "real/README.md", "real/prepare.py", "real/office.py", "real/office-cache.py",
        "real/round.sh", "real/corpus.py", "real/change-source.py", "real/recovery_cases.py", "real/read-queries.py", "real/audit-workbook.py", "results/retention.json"
    )),
    *("benchmarks/results/" + name + ".json" for name in (
        "parity", "structure", "summaries", "pivots", "forecasts", "data-tables",
        "scenarios", "sparklines", "formats", "numbers", "pictures", "cubes", "slicers", "solvers",
        "reviews", "queries", "query-exercises", "query-files", "nonlinear", "charts", "calculated", "models", "functions",
        "dates", "text", "advanced", "office", "controls", "drawings", "grid", "corpus", "changes", "recovery"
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
        "wasm-imports.txt", "theme.py", "pack.py", "chart_fixture.py", "excel_fixture.py", "table_fixture.py",
        "column_fixture.py",
        "analysis_oracle.py", "solver_oracle.py", "solver_smooth_oracle.py"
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
for pattern in ("benchmarks/real/*.cjs", "benchmarks/real/*.mjs", "khartoum/agent/test/*.test.cjs", "khartoum/*.blood", "vault/*.blood", "vault/wasm/*.blood.in", "vault/tests/*.py",
                "vault/tests/*.cjs", "khartoum/web/*.js", "khartoum/web/*.cjs",
                "khartoum/web/*.css", "khartoum/web/fonts/*.woff2"):
    PROJECT.extend(p.relative_to(ROOT).as_posix() for p in ROOT.glob(pattern)
                   if p.is_file() and p.name != "codecs.js")

START = b"""Khartoum  /  Horse Sheets in Blood

Extract this archive and open Khartoum.html in a modern browser.
The workbook includes its own calculation engine, macros, SQL and fonts.
Open the workbook name menu and choose Example gallery.
Read CHANGELOG.md for recent changes and docs/excel.md for examples.
Explore Compatibility.html offline. See docs/compatibility.md for limits.
Try Projector. Set G5 to 250 and check the payoff date in D8.
Use Review > Agent workbench > Recipes and open examples/Projector.khrecipe.json.
See docs/agent.md to review a proposal or repeat the checks in a terminal.
In examples/Compatibility.xlsx choose a file group in Overview!B2.
Try Recovery!B2 to compare the original workbooks.
Use Export to save an independent copy of your work.

Try entering 2500 in Expenses!D2. The March total becomes 4,980.
F1 finds commands. Click the horse mark to try another appearance.
The smaller Design-sandbox.html shows all four tabs with disposable data.

Real buckets, Redis and PostgreSQL clients need the connected Vault build.
The Linux archive contains the service, editable source and operating guide.
Do not open untrusted executable HTML files.
"""


def release_notes(data, standalone=False):
    """Point at the repository for films and files outside an archive."""
    repo = b"](https://github.com/juancgarza/khartoum/blob/main/"
    data = data.replace(b"](launch/", repo + b"launch/")
    if standalone:
        data = data.replace(b"](README.md", repo + b"README.md")
        data = data.replace(b"](benchmarks/compatibility.html)", b"](Compatibility.html)")
        data = data.replace(b"](benchmarks/", repo + b"benchmarks/")
        data = data.replace(b"](khartoum/examples/)", b"](https://github.com/juancgarza/khartoum/tree/main/khartoum/examples/)")
        data = data.replace(b"](khartoum/web/", repo + b"khartoum/web/")
        data = data.replace(b"](khartoum/", b"](")
    return data


def linux_archive(path):
    entries = contents(PROJECT)
    entries["CHANGELOG.md"] = release_notes(entries["CHANGELOG.md"])
    # Keep the links to the film and its production sources usable in a source archive.
    for doc in ("README.md", "benchmarks/README.md"):
        entries[doc] = release_notes(entries[doc].replace(b"](../launch/", b"](launch/"))
    prepare_guides(entries, blood_license="../vault/blood-license.txt")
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
    entries = {"Start here.txt": START, "investigation.blood": source_bytes("khartoum/investigation.blood")}
    for name, data in contents(COMMON).items():
        if name == "CHANGELOG.md":
            dest = name
            data = release_notes(data, standalone=True)
        elif name == "benchmarks/compatibility.html":
            dest = "Compatibility.html"
            data = data.replace(b"../khartoum/examples/Compatibility.", b"examples/Compatibility.")
        elif name.endswith("/play.html"):
            dest = "Design-sandbox.html"
        elif name.startswith(("khartoum/web/", "vault/")):
            dest = "licenses/" + Path(name).name
        else:
            dest = name.removeprefix("khartoum/")
        if dest.startswith("docs/") and dest.endswith(".md"):
            data = data.split(b"<!-- source checkout -->", 1)[0].rstrip() + b"\n"
            repo = b"](https://github.com/juancgarza/khartoum/blob/main/"
            data = data.replace(b"](../../benchmarks/", repo + b"benchmarks/")
            data = data.replace(b"](../web/", repo + b"khartoum/web/")
        if dest in entries:
            raise ValueError(dest)
        entries[dest] = data
    prepare_guides(entries)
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


def react_source():
    # No personal files, private board links, native service or build caches.
    allowed = {"package.json", "package-lock.json", "worksheet.html", "icons.json",
               "function-data.json", "bundle.cjs", "pack.cjs", "reader-build.cjs", "lucide-license.txt"}
    selected = [name for name in PROJECT if name.startswith(WEB) and
                (name in SITE_FILES or name[len(WEB):] in allowed or
                 name.startswith(WEB+"fonts/") or name.endswith((".css", ".js", ".svg")))]
    entries = {name[len(WEB):]:data for name,data in contents(selected).items()}
    config = json.loads(entries["package.json"])
    config["scripts"] = {name:cmd for name,cmd in config["scripts"].items()
                         if name not in ("bench", "samples", "samples:tack", "test", "test:reference", "test:numeric")}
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
                                "khartoum/automate.khm","khartoum/ticket-sales.khm","vault/blood-license.txt",
                                *("khartoum/examples/"+name+".khartoum" for name in
                                  ("Gatehouse","Paddock","Silks","Formula-lab","Matinee-Revised")),
                                "khartoum/examples/Marquee.xlsx"]).items():
        entries["runtime/"+Path(name).name] = data
    for name in COMMON:
        if name.startswith("licenses/"):
            entries[name] = source_bytes(name)
    prepare_guides(entries, blood_license="../runtime/blood-license.txt")
    return entries


def cloudflare_assets(site):
    # Only publish the static files. No source, workbooks, or account config.
    folder = WEB + "dist-cloudflare/"
    names = ["index.html", "_headers", "404.html"]
    files = contents([folder + name for name in names])
    # The Pages build deliberately disables connected formulas. Its marker
    # must be the only difference from the general-purpose Vite document.
    offline = b'<meta name="kh-network" content="offline">'
    expected = site.replace(b"<head>", b"<head>" + offline, 1)
    if offline in site or expected == site or files[folder + "index.html"] != expected:
        raise ValueError("Cloudflare build or offline marker is stale. Rebuild both Vite outputs.")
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
        archives.append(dest / (AGENT + ".zip"))
        agent_archive(archives[5])
        with zipfile.ZipFile(archives[5]) as archive:
            for guide in (dest / "Khartoum-Ask.html", dest / "Khartoum-Changes.html",
                          dest / "Khartoum-Precision.html", dest / "Khartoum-Penny.html", dest / "Khartoum-Marquee.html", dest / "Khartoum-Encore.html",
                          dest / "Khartoum-Range.html", dest / "Khartoum-Target.html", dest / "Khartoum-History.html",
                          dest / "Khartoum-Issues.html", dest / "Khartoum-Spills.html",
                          dest / "Khartoum-Nightfall.html", dest / "Khartoum-Investigate.html"):
                guide.write_bytes(archive.read(f"{AGENT}/{guide.name}"))
                archives.append(guide)
        archives.append(dest / STARTER)
        agent_archive(archives[-1], starter=True)
        (dest / "SHA256SUMS").write_bytes(manifest({p.name:p.read_bytes() for p in archives}))
        for path in archives + [dest / "SHA256SUMS"]:
            path.replace(OUT / path.name)


if __name__ == "__main__":
    main()
