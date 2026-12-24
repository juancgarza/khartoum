"""Inspect consistent downloads, independent restore and offline collection."""
import hashlib
from pathlib import Path
import sqlite3
from subprocess import run
from tempfile import TemporaryDirectory

from service import BINARY, running
from s3 import sdk, BUCKET


def admin(root, *args, ok=True):
    proc = run([BINARY, *args], cwd=root, capture_output=True, text=True, timeout=12)
    assert proc.returncode == (0 if ok else 1), (args, proc.returncode, proc.stderr)
    return proc.stdout + proc.stderr


def name(data):
    return hashlib.sha256(data).hexdigest()


with TemporaryDirectory() as temp:
    root = Path(temp, "primary")
    root.mkdir()
    copy = Path(temp, "backup")
    blobs = root / "objects/blobs"
    current, old, staged, garbage = b"live", b"historical", b"unfinished", b"removed"
    obj = {"Bucket": BUCKET, "Key": "kept"}
    with running(root) as service:
        assert "busy" in admin(root, "--gc", ok=False)
        service.api("execute", {"statements": [
            {"sql": "CREATE TABLE orders(id INTEGER PRIMARY KEY, name TEXT)"},
            {"sql": "INSERT INTO orders(name) VALUES ('stable')"}
        ]})
        service.request("PUT", "/shared", b"Redis/HTTP")
        raw, headers = service.request("GET", "/_vault/database.sqlite")
        assert "attachment" in headers["Content-Disposition"]
        snapshot = Path(temp, "snapshot.sqlite")
        snapshot.write_bytes(raw)
        with sqlite3.connect(snapshot) as db:
            assert db.execute("SELECT name FROM orders").fetchall() == [("stable",)]
            assert db.execute("PRAGMA integrity_check").fetchall() == [("ok",)]
        s3 = sdk(service)
        s3.create_bucket(Bucket=BUCKET)
        s3.put_object(Bucket=BUCKET, Key="old", Body=garbage)
        s3.delete_object(Bucket=BUCKET, Key="old")
        s3.put_bucket_versioning(Bucket=BUCKET, VersioningConfiguration={"Status": "Enabled"})
        version = s3.put_object(**obj, Body=old)["VersionId"]
        s3.put_object(**obj, Body=current)
        s3.put_object(Bucket=BUCKET, Key="same-bytes", Body=current)
        pending = s3.create_multipart_upload(**obj)["UploadId"]
        s3.upload_part(**obj, UploadId=pending, PartNumber=1, Body=staged)
    assert len(list(blobs.iterdir())) == 4
    assert "Found 1" in admin(root, "--check")
    print("Download via SQLite, exclusive maintenance lock and deduplication OK")
    assert "Backup saved" in admin(root, "--backup", copy)
    admin(root, "--backup", copy, ok=False)
    assert len(list((copy / "objects/blobs").iterdir())) == 3
    manifest = (copy / "VAULT_BACKUP").read_text()
    assert manifest.startswith("Vault 3\n")
    for file in ["catalog.db","data.db"]:
        assert name((copy / "objects" / file).read_bytes()) in manifest
    assert "Integrity OK" in admin(copy, "--verify-backup")
    # Old backups have object counts but no DB digests. Match their full
    # marker and warn before trusting older output.
    marker = copy / "VAULT_BACKUP"
    marker.write_text("Vault 2\n3 blobs, 0 bytes\n")
    assert "do not match" in admin(copy,"--verify-backup",ok=False)
    marker.write_text(f"Vault 2\n3 blobs, {sum(map(len,(old,current,staged)))} bytes\n")
    assert "Legacy backup" in admin(copy, "--verify-backup")
    marker.write_text(manifest)
    with running(copy) as service:
        assert service.api("query", {"sql": "SELECT * FROM orders"})["rows"] == [[1, "stable"]]
        assert service.request("GET", "/shared")[0] == b"Redis/HTTP"
        s3 = sdk(service)
        assert s3.get_object(**obj)["Body"].read() == current
        assert s3.get_object(**obj, VersionId=version)["Body"].read() == old
        assert s3.list_parts(**obj, UploadId=pending)["Parts"][0]["Size"] == len(staged)
    (blobs / name(current)).write_bytes(b"oops")
    assert "checksum" in admin(root, "--gc", ok=False)
    assert (blobs / name(garbage)).exists()
    with running(root) as service:
        assert b"checksum" in service.request("GET", f"/s3/{BUCKET}/kept", status=500)[0]
    (blobs / name(current)).write_bytes(current)
    assert "Removed 1" in admin(root, "--gc")
    assert {p.name for p in blobs.iterdir()} == {name(b) for b in [old, current, staged]}
    assert "Found 0" in admin(root, "--check")
    print("Independent restore, version and part retention, corruption handling and cleanup OK")
