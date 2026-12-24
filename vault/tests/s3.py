"""Exercise Vault through a real S3 SDK using throwaway loopback credentials."""
import base64
from contextlib import contextmanager
import hashlib
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
from urllib.parse import quote

import boto3
from botocore.client import Config
from botocore.exceptions import ClientError
from service import running

ACCESS, SECRET = "local-key", "test-secret-for-disposable-store"
BUCKET = "horse-sheets"
KEY = "drafts/Αθήνα/🐎 + rice & beans%#?.csv"
DATA = bytes(range(256)) * 4096


def sdk(client, prefix="/s3", key=ACCESS, secret=SECRET):
    return boto3.client(
        "s3", endpoint_url=client.url + prefix, region_name="us-east-1",
        aws_access_key_id=key, aws_secret_access_key=secret,
        config=Config(
            signature_version="s3v4", s3={"addressing_style": "path"},
            retries={"max_attempts": 0}, read_timeout=10, connect_timeout=2
        )
    )


@contextmanager
def expect(code):
    try:
        yield
    except ClientError as exc:
        assert exc.response["Error"]["Code"] == code, exc.response
    else:
        raise AssertionError(f"expected {code}")


def test(client):
    s3 = sdk(client)
    assert not s3.list_buckets().get("Buckets")
    bucket = dict(Bucket=BUCKET)
    where = dict(**bucket, Key=KEY)
    with expect("NoSuchBucket"):
        s3.list_objects_v2(**bucket)
    s3.create_bucket(**bucket)
    s3.head_bucket(**bucket)
    assert [item["Name"] for item in s3.list_buckets()["Buckets"]] == [BUCKET]
    assert not s3.get_bucket_versioning(**bucket).get("Status")
    s3.put_bucket_versioning(**bucket, VersioningConfiguration={"Status": "Enabled"})
    assert s3.get_bucket_versioning(**bucket)["Status"] == "Enabled"
    print("Created bucket and enabled versioning")
    with expect("BadDigest"):
        s3.put_object(**where, Body=DATA, ContentMD5="bad")
    assert not s3.list_objects_v2(**bucket).get("Contents")
    put = s3.put_object(**where, Body=DATA, Metadata={"team": "racing"},
                        ContentType="text/csv", ContentDisposition="attachment")
    first = put["VersionId"]
    assert put["ETag"] == '"' + hashlib.md5(DATA).hexdigest() + '"'
    head = s3.head_object(**where)
    assert head["Metadata"]["team"] == "racing" and head["ContentLength"] == len(DATA)
    assert head["ContentType"] == "text/csv" and head["ContentDisposition"] == "attachment"
    assert head["VersionId"] == first
    assert s3.get_object(**where, IfMatch=put["ETag"])["Body"].read() == DATA
    with expect("304"):
        s3.get_object(**where, IfNoneMatch=put["ETag"])
    with expect("PreconditionFailed"):
        s3.get_object(**where, IfMatch='"incorrect"')
    with expect("InvalidRange"):
        s3.get_object(**where, Range="bytes=99999999-")
    part = s3.get_object(**where, Range="bytes=2-12")
    assert part["ContentRange"] == f"bytes 2-12/{len(DATA)}" and part["Body"].read() == DATA[2:13]
    assert s3.get_object(**where, Range="bytes=-24")["Body"].read() == DATA[-24:]
    target = "/s3/" + BUCKET + "/" + quote(KEY)
    client.request("PUT", target, b"another", 412, {"If-None-Match": "*"})
    client.request("PUT", target, b"another", 412, {"If-Match": '"wrong"'})
    client.request("PUT", "/s3/" + BUCKET + "/../safe", b"ok")
    assert client.request("GET", "/s3/" + BUCKET + "/../safe")[0] == b"ok"
    assert sdk(client, prefix="").get_object(**where)["Body"].read() == DATA
    print("Binary PUT, metadata, ETag, conditional requests, Range, UTF-8 and root SDK endpoint OK")
    second = s3.put_object(**where, Body=b"second")["VersionId"]
    assert second != first
    assert s3.get_object(**where, VersionId=first)["Body"].read() == DATA
    tomb = s3.delete_object(**where)
    assert tomb["DeleteMarker"]
    with expect("NoSuchKey"):
        s3.get_object(**where)
    with expect("MethodNotAllowed"):
        s3.get_object(**where, VersionId=tomb["VersionId"])
    assert not s3.list_objects_v2(**bucket, Prefix=KEY).get("Contents")
    history = s3.list_object_versions(**bucket, Prefix=KEY)
    assert history["DeleteMarkers"][0]["IsLatest"]
    assert [v["VersionId"] for v in history["Versions"]] == [second, first]
    pages = list(s3.get_paginator("list_object_versions").paginate(
        **bucket, Prefix=KEY, PaginationConfig={"PageSize": 1}))
    assert len(pages) == 3, pages
    s3.delete_object(**where, VersionId=tomb["VersionId"])
    assert s3.get_object(**where)["Body"].read() == b"second"
    restored = s3.copy_object(**where, CopySource=dict(**where, VersionId=first))
    assert restored["CopySourceVersionId"] == first and restored["VersionId"] != first
    assert s3.get_object(**where)["Body"].read() == DATA
    assert s3.head_object(**where)["Metadata"] == {"team": "racing"}
    with expect("BucketNotEmpty"):
        s3.delete_bucket(**bucket)
    print("Delete markers, restore by version, version pagination and nonempty bucket protection OK")
    keys = ["a", "b", "csv/Jan", "csv/Feb", "csv/Feb 2", "d", "zero", "😂"]
    for k in keys:
        s3.put_object(**bucket, Key=k, Body=b"" if k == "zero" else b"second")
    listing = s3.get_paginator("list_objects_v2")
    content = [r["Key"] for page in listing.paginate(**bucket, PaginationConfig={"PageSize": 2})
               for r in page.get("Contents", [])]
    assert content == sorted(keys + [KEY, "../safe"]), content
    pages = list(listing.paginate(**bucket, Delimiter="/", PaginationConfig={"PageSize": 1}))
    assert [p["Prefix"] for page in pages for p in page.get("CommonPrefixes", [])] == ["../", "csv/", "drafts/"]
    assert len(pages) == 8, pages
    assert s3.list_objects_v2(**bucket, Prefix="csv/", StartAfter="csv/Feb")["KeyCount"] == 2
    assert not s3.list_objects_v2(**bucket, MaxKeys=0)["IsTruncated"]
    assert s3.get_object(**bucket, Key="zero")["Body"].read() == b""
    deleted = s3.delete_objects(**bucket, Delete={"Objects": [{"Key": k} for k in keys]})
    assert all(x["DeleteMarker"] for x in deleted["Deleted"])
    assert len(deleted["Deleted"]) == len(keys)
    assert s3.list_objects_v2(**bucket)["KeyCount"] == 2
    print("Prefix/delimiter pagination, zero length bodies and bulk delete OK")
    s3.put_bucket_versioning(**bucket, VersioningConfiguration={"Status": "Suspended"})
    for data in [b"a", b"b"]:
        assert s3.put_object(**where, Body=data)["VersionId"] == "null"
    history = s3.list_object_versions(**bucket, Prefix=KEY)
    assert len(history["Versions"]) == 4
    assert s3.get_object(**where, VersionId=first)["Body"].read() == DATA
    rows = client.api("catalog", {"sql": "SELECT object_key,bytes FROM objects ORDER BY object_key"})
    assert rows["rows"] == [["../safe", 2], [KEY, 1]], rows


if __name__ == "__main__":
    with TemporaryDirectory() as root:
        with running(root) as service:
            test(service)
        assert not Path(root, "safe").exists()
        with running(root) as service:
            s3 = sdk(service)
            assert s3.get_object(Bucket=BUCKET, Key=KEY)["Body"].read() == b"b"
            history = s3.list_object_versions(Bucket=BUCKET)
            versions = history["Versions"] + history["DeleteMarkers"]
            s3.delete_objects(Bucket=BUCKET, Delete={"Objects": [
                {"Key": item["Key"], "VersionId": item["VersionId"]} for item in versions
            ], "Quiet": True})
            s3.delete_bucket(Bucket=BUCKET)
            assert not s3.list_buckets().get("Buckets")
        with sqlite3.connect(Path(root, "objects/catalog.db")) as db:
            assert db.execute("PRAGMA integrity_check").fetchone() == ("ok",)
            assert db.execute("PRAGMA foreign_key_check").fetchall() == []
            assert db.execute("SELECT COUNT(*) FROM versions").fetchone() == (0,)
            assert db.execute("SELECT COUNT(*) FROM events").fetchone()[0] >= 20
    print("Version suspension, restart, persistent history, cleanup and SQLite integrity OK")
