#!/usr/bin/env python3
"""Rebuild the local React source ZIP and compare it with the packaged sites."""
import argparse
from base64 import b64encode
import re
from hashlib import sha256
from pathlib import Path, PurePosixPath
from subprocess import run
from tempfile import TemporaryDirectory
from zipfile import ZipFile


def read_zip(path):
    contents = {}
    with ZipFile(path) as archive:
        for item in archive.infolist():
            name = item.filename
            member = PurePosixPath(name)
            assert name == member.as_posix() and not member.is_absolute() and ".." not in member.parts
            assert "\\" not in name and name not in contents
            contents[name] = archive.read(item)
    return contents


def check(release, offline):
    sums = {name: digest for digest, name in
            (line.split("  ", 1) for line in (release / "SHA256SUMS").read_text().splitlines())}

    def artifact(label):
        path = release / f"Khartoum-{label}.zip"
        assert sha256(path.read_bytes()).hexdigest() == sums[path.name], path.name
        return read_zip(path)

    site, pages = artifact("static"), artifact("cloudflare-pages")
    assert set(site) == {"index.html"}
    assert set(pages) == {"index.html", "_headers", "404.html"}
    page = pages["index.html"]
    marker = b'<meta name="kh-network" content="offline">'
    assert page.count(marker) == 1 and b"<head>" + marker in page
    assert page.replace(marker, b"", 1) == site["index.html"]
    # Check the actual three inline scripts against the shipped Pages policy.
    scripts = re.findall(rb"<script\b[^>]*>(.*?)</script>", page, re.S | re.I)
    digests = [b64encode(sha256(re.sub(rb"\r\n?", b"\n", body)).digest()) for body in scripts if body]
    headers = pages["_headers"]
    assert len(digests) == 3 and re.findall(rb"'sha256-([^']+)'", headers) == digests
    assert b"connect-src 'none'" in headers
    html = artifact("offline")["Khartoum-offline/Khartoum.html"]
    with TemporaryDirectory(prefix="Khartoum React ") as folder:
        project = Path(folder)
        files = artifact("react-vite")
        assert not any(name.startswith(("node_modules/", "dist/", ".wrangler/")) for name in files)
        assert b"@ironcalc/wasm-xlsx" not in files["package-lock.json"]
        for name, source in files.items():
            target = project / name
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(source)

        def npm(*args):
            run(["npm", *args], cwd=project, check=True)

        npm("ci", "--no-audit", "--no-fund", *(["--offline"] if offline else []))
        npm("run", "build:offline")
        assert (project / "Khartoum.html").read_bytes() == html, "Standalone HTML differs"
        npm("run", "build")
        assert (project / "dist/index.html").read_bytes() == site["index.html"], "Static site differs"
        npm("run", "build:cloudflare")
        for name, contents in pages.items():
            assert (project / "dist-cloudflare" / name).read_bytes() == contents, name
        npm("test")
    print("React source rebuilt the standalone HTML, Vite app and Cloudflare assets byte for byte.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("release", nargs="?", type=Path, default=Path(__file__).resolve().parents[1] / "release")
    parser.add_argument("--offline", action="store_true", help="Use previously cached npm artifacts only.")
    options = parser.parse_args()
    check(options.release, options.offline)
