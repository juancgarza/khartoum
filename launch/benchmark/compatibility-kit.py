#!/usr/bin/env python3
"""Bundle the public worksheet and its evidence for local use without a server."""
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
from package_agent import NOTICES
from release_files import contents, manifest, prepare_guides, web_archive


NAME = "Khartoum-Compatibility"
RESULTS = ("grid", "corpus", "changes", "recovery", "parity", "functions", "structure")
START = b"""KHARTOUM  /  Compatibility

Extract this folder before opening its files.

Report.html       Explore the charts, find a function or save counts as CSV.
Workbook.html     Edit and recalculate the twelve sheets in a desktop browser.
Compatibility.xlsx       Open the workbook in Excel.
Compatibility.khartoum   Open it in an existing copy of Khartoum.

Try Workbook.html first. Enter BESSELI, RAND or SUM in the gold B2 cell on
Lookup. A3 shows the result. Overview and Recovery also have selectors in B2.
The app can keep a working copy in this browser. Use Export to save a separate
file. To start again, open the workbook name menu and choose Open original
snapshot, then Open copy.

In Report.html choose Find a function, then Check a workbook locally.
Select Compatibility.xlsx to try it. Filter by Differences or No scores.
Counts include hidden cell formulas. The file stays on this device.
The report reads function names without running formulas or macros.

The report, workbook and Result data links work without a connection.
The test methods, agent, examples and project links go online. Copy link
shares a public view of the original report. Your edits stay on this device.

The data folder contains the seven public result files behind the charts
and worksheets. The report compares specific Excel answers, saved workbook
values and local checks on copies. See each view for what its counts mean.
The original third-party workbooks are not included.

See CHANGELOG.md for release notes and SHA256SUMS for the file checksums.
Source and instructions at https://github.com/juancgarza/khartoum
"""


def standalone(page):
    replacements = [
        ('href="/scorecard/"', 'href="Workbook.html"', 2),
        ('href="/changelog/"', 'href="CHANGELOG.md"', 1),
        ('<a id="receipt">', '<a id="receipt" data-folder="data/">', 1),
        ('<a id="bundle" href="./Khartoum-Compatibility.zip" download>Offline report and sheet <span>ZIP ↓</span>',
         '<a id="bundle" href="Readme.txt">Using these files <span>Readme ↗</span>', 1),
    ]
    for old, new, count in replacements:
        if page.count(old) != count:
            raise ValueError("Check offline destination for " + old)
        page = page.replace(old, new)
    if 'href="/' in page:
        raise ValueError("Offline report still depends on a server path")
    return page.encode()


def package(out):
    dist = out / "dist-cloudflare"
    review = dist / "compatibility"
    downloads = {name: (review / name).read_bytes() for name in ("Compatibility.xlsx", "Compatibility.khartoum")}
    files = {
        **downloads,
        "Report.html": standalone((review / "index.html").read_text(encoding="utf8")),
        "Workbook.html": (dist / "scorecard/index.html").read_bytes(),
        "CHANGELOG.md": (dist / "changelog/CHANGELOG.md").read_bytes(),
        "Readme.txt": START,
    }
    for file, data in contents(NOTICES).items():
        files["licenses/" + Path(file).name] = data
    for file, data in contents(["benchmarks/results/" + name + ".json" for name in RESULTS]).items():
        files["data/" + Path(file).name] = data
    prepare_guides(files)
    files["SHA256SUMS"] = manifest(files)
    bundle = out / (NAME + ".zip")
    web_archive(bundle, {NAME + "/" + key: data for key, data in files.items()})
    downloads[bundle.name] = bundle.read_bytes()
    (out / "SHA256SUMS.txt").write_bytes(manifest(downloads))


if __name__ == "__main__":
    package(Path(sys.argv[1]))
