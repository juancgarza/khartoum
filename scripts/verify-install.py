#!/usr/bin/env python3
"""Exercise the clean Linux install without using the developer's own store."""
import argparse
from contextlib import contextmanager
import hashlib
import os
from pathlib import Path
import shutil
import socket
import sqlite3
import subprocess
import sys
import tarfile
from tempfile import TemporaryDirectory
import time

SOURCE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(SOURCE / "vault/tests"))
from service import Client, frame


def verify_archive(source, dest):
    with tarfile.open(source) as archive:
        assert all(f.isfile() or f.isdir() for f in archive)
        archive.extractall(dest, filter="data")
    [folder] = dest.iterdir()
    index = {}
    for line in (folder / "SHA256SUMS").read_text().splitlines():
        sha, name = line.split("  ", 1)
        assert hashlib.sha256((folder / name).read_bytes()).hexdigest() == sha, name
        index[name] = sha
    assert set(index) | {"SHA256SUMS"} == {
        p.relative_to(folder).as_posix() for p in folder.rglob("*") if p.is_file()
    }
    assert not any((folder / p).exists() for p in
                   [".toolchain", "vault/objects", "vault/khartoum-demo",
                    "khartoum/web/node_modules", "khartoum/agent/node_modules"])
    assert {"CHANGELOG.md", "benchmarks/compatibility.html", "scripts/verify-rebuild.cjs",
            "benchmarks/real/compatibility/build.cjs", "benchmarks/real/compatibility/app.js",
            "benchmarks/real/compatibility/lookup.js", "benchmarks/real/compatibility/scanner.cjs",
            "benchmarks/real/compatibility/scanner.test.cjs", "benchmarks/real/grid-functions.test.mjs",
            "benchmarks/real/compatibility/workbook.js", "benchmarks/real/compatibility/workbook.test.cjs",
            "benchmarks/real/compatibility/file-finder.js",
            "khartoum/agent/dist/khartoum.cjs", "khartoum/docs/agent.md", "khartoum/web/column_fixture.py",
            "khartoum/agent/dist/Third-party notices.txt", "khartoum/examples/Projector.khrecipe.json",
            "khartoum/examples/Matinee.khplan.json"} <= set(index)
    return folder


def exercise(root, base):
    env = {k: v for k, v in os.environ.items() if not k.startswith(("BLOOD_", "VAULT_", "KHARTOUM_"))}
    env.update(VAULT_DIR="working store", PATH="/usr/bin:/bin")
    binary = root / "launch.sh"
    demo = ["--demo"]

    def admin(*args, ok=True):
        result = subprocess.run([binary, *args], env=env, cwd=base, timeout=15,
                                text=True, capture_output=True)
        assert (result.returncode == 0) == ok, (args, result.stderr, result.stdout)
        return result.stderr + result.stdout

    @contextmanager
    def launch(profile):
        with socket.socket() as probe:
            probe.bind(("127.0.0.1", 0))
            client = Client(probe.getsockname())
        p = subprocess.Popen([binary, *profile, str(client.port)], env=env, cwd=base,
                             stderr=subprocess.PIPE, text=True)
        try:
            for _ in range(250):
                if p.poll() is not None:
                    raise RuntimeError(p.stderr.read())
                try:
                    assert client.api("health")["demo"] == bool(profile)
                    break
                except ConnectionRefusedError:
                    time.sleep(.02)
            else:
                raise RuntimeError("Timed out starting the installed server")
            yield client
        finally:
            if p.poll() is None:
                p.terminate()
            p.wait(timeout=5)
            assert "/_vault/app"+("?demo=stable" if profile else "") in p.stderr.read()

    def redis(client, *cmd):
        with client.connect() as connection:
            connection.sendall(frame(*cmd))
            return connection.recv(8192)

    assert "6389" in admin("--help")
    for invalid in [["0"], ["65536"], ["--demo", "x"], ["--backup"], ["--gc", "all"], ["--restore", "missing"]]:
        admin(*invalid, ok=False)
    assert not (base / "working store").exists()
    cli = root / "khartoum/khartoum"
    raw = subprocess.check_output([cli, "stable.tsv", "--macro", "audit.khm", "--get", "B9"],
                                  cwd=cli.parent, env=env, timeout=5)
    assert raw.strip() == b"15060", raw
    with launch([]) as regular, launch(demo) as app:
        assert app.request("GET", "/_vault/app")[0] == (root / "khartoum/Khartoum.html").read_bytes()
        assert app.api("catalog", {"sql":"SELECT COUNT(*) FROM objects"})["rows"] == [[7]]
        assert regular.api("catalog", {"sql":"SELECT COUNT(*) FROM objects"})["rows"] == [[0]]
        assert redis(app, "XGROUP", "CREATE", "s3:horse-sheets", "archive", "$") == b"+OK\r\n"
        app.request("PUT", "/s3/horse-sheets/review.txt", b"approved")
        event = redis(app, "XREADGROUP", "GROUP", "archive", "studio", "STREAMS", "s3:horse-sheets", ">")
        assert b"review.txt" in event, event
        app.api("execute", {"sql":"CREATE TABLE audit (n INTEGER)"})
        app.api("execute", {"sql":"INSERT INTO audit VALUES (?)","params":[42]})
        assert redis(regular, "SET", "profile", "plain") == b"+OK\r\n"
        assert "busy" in admin(*demo, "--backup", "busy", ok=False)
    assert "Integrity OK" in admin("--check")
    assert "Integrity OK" in admin(*demo, "--gc")
    admin("--backup", "plain backup")
    admin(*demo, "--backup", "demo backup")
    assert "Integrity OK" in admin("--verify-backup", "demo backup")
    assert "Integrity OK" in admin("--verify-backup", "plain backup")
    assert (base / "demo backup/VAULT_BACKUP").read_text().startswith("Vault 3\n")
    admin(*demo, "--backup", "demo backup", ok=False)
    assert "already exists" in admin(*demo, "--restore", "demo backup", ok=False)
    env["VAULT_DIR"] = "restored store"
    admin("--restore", "demo backup", ok=False)
    admin(*demo, "--restore", "plain backup", ok=False)
    admin(*demo, "--restore", "demo backup")
    admin("--restore", "plain backup")
    with launch([]) as regular, launch(demo) as app:
        assert regular.request("GET", "/profile")[0] == b"plain"
        assert app.request("GET", "/s3/horse-sheets/review.txt")[0] == b"approved"
        assert app.api("query", {"sql":"SELECT n FROM audit"})["rows"] == [[42]]
        assert app.api("catalog", {"sql":"SELECT owner FROM stream_work"})["rows"] == [["studio"]]
    env["VAULT_DIR"] = "new store"
    shutil.copytree(base / "demo backup", base / "damaged")
    next((base / "damaged/objects/blobs").iterdir()).write_bytes(b"damaged")
    admin(*demo, "--restore", "damaged", ok=False)
    assert not list((base / "new store/khartoum-demo").iterdir())
    # A missing SQL file and a changed but perfectly healthy SQLite file
    # must both fail before the destination store becomes visible.
    changed = base / "changed"
    shutil.copytree(base / "demo backup", changed)
    sql = changed / "objects/data.db"
    with sqlite3.connect(sql) as db:
        db.execute("UPDATE audit SET n=99")
        assert db.execute("PRAGMA integrity_check").fetchone()==("ok",)
    db.close()
    for missing in [False,True]:
        if missing:
            sql.unlink()
        assert "manifest" in admin("--verify-backup", "changed", ok=False)
        assert "manifest" in admin(*demo, "--restore", "changed", ok=False)
        assert not list((base / "new store/khartoum-demo").iterdir())
    assert "Integrity OK" in admin("--verify-backup", "demo backup")

    print("Verified CLI, installed app, independent stores, offline backups, validated restore, SQL, objects and pending jobs.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path, nargs="?", help="Optional local Khartoum Linux release archive")
    args = parser.parse_args()
    with TemporaryDirectory(prefix="Khartoum test ") as tmp:
        base = Path(tmp)
        root = verify_archive(args.archive, base) if args.archive else SOURCE
        exercise(root, base)
