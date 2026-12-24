"""Verify staged parts across a crash, copy, completion and SDK transfers."""
import hashlib
import io
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory

from boto3.s3.transfer import TransferConfig

from s3 import ACCESS, SECRET, BUCKET, KEY, sdk, expect, running

first = bytes(range(256)) * (5 * 4096)
tail = b"and the rest"
auth = {"VAULT_ACCESS_KEY": ACCESS, "VAULT_SECRET_KEY": SECRET}
obj = {"Bucket": BUCKET, "Key": KEY}

with TemporaryDirectory() as root:
    with running(root, **auth) as service:
        s3 = sdk(service)
        s3.create_bucket(Bucket=BUCKET)
        s3.put_bucket_versioning(Bucket=BUCKET, VersioningConfiguration={"Status": "Enabled"})
        s3.put_object(Bucket=BUCKET, Key="original", Body=tail + b"!!!")
        pending = s3.create_multipart_upload(**obj, ContentType="text/plain", Metadata={"note": "hi"})
        target = dict(**obj, UploadId=pending["UploadId"])
        assert s3.list_multipart_uploads(Bucket=BUCKET)["Uploads"][0]["UploadId"] == target["UploadId"]
        a = s3.upload_part(**target, PartNumber=1, Body=b"small")["ETag"]
        b = s3.upload_part_copy(**target, PartNumber=2,
            CopySource={"Bucket": BUCKET, "Key": "original"},
            CopySourceRange=f"bytes=0-{len(tail)-1}")["CopyPartResult"]["ETag"]
        small = {"PartNumber": 1, "ETag": a}
        last = {"PartNumber": 2, "ETag": b}
        for code, entries in (
            ("EntityTooSmall", [small, last]),
            ("InvalidPartOrder", [last, small]),
            ("InvalidPart", [{"PartNumber": 2, "ETag": '"bad"'}])
        ):
            with expect(code):
                s3.complete_multipart_upload(**target, MultipartUpload={"Parts": entries})
        with expect("NoSuchKey"):
            s3.get_object(**obj)
        a = s3.upload_part(**target, PartNumber=1, Body=first)["ETag"]
        print("Part replacement, ranged server copy, failed manifest isolation OK")
    with running(root, **auth) as service:
        s3 = sdk(service)
        assert s3.list_multipart_uploads(Bucket=BUCKET)["Uploads"][0]["Key"] == KEY
        listed = s3.list_parts(**target, MaxParts=1)
        assert listed["IsTruncated"] and listed["NextPartNumberMarker"] == 1
        assert listed["Parts"][0]["ETag"] == a
        result = s3.complete_multipart_upload(**target, MultipartUpload={
            "Parts": [{"PartNumber": 1, "ETag": a}, last]})
        expected = hashlib.md5(hashlib.md5(first).digest() + hashlib.md5(tail).digest())
        assert result["ETag"] == f'"{expected.hexdigest()}-2"'
        data = s3.get_object(**obj)
        assert data["Body"].read() == first + tail and data["Metadata"] == {"note": "hi"}
        assert data["VersionId"] == result["VersionId"] and data["ContentType"] == "text/plain"
        with expect("NoSuchUpload"):
            s3.list_parts(**target)
        pending = s3.create_multipart_upload(**obj)
        target = dict(**obj, UploadId=pending["UploadId"])
        s3.upload_part(**target, PartNumber=1, Body=tail)
        s3.abort_multipart_upload(**target)
        assert not s3.list_multipart_uploads(Bucket=BUCKET).get("Uploads")
        assert service.api("catalog", {"sql": "SELECT COUNT(*) FROM parts"})["rows"] == [[0]]
        print("Resumed multipart after restart, composite ETag, completion and abort OK")
        config = TransferConfig(multipart_threshold=5 << 20, multipart_chunksize=5 << 20)
        payload = first * 2 + tail
        s3.upload_fileobj(io.BytesIO(payload), BUCKET, "managed", Config=config)
        buf = io.BytesIO()
        s3.download_fileobj(BUCKET, "managed", buf, Config=config)
        assert buf.getvalue() == payload
        print("Managed concurrent boto3 upload and download matched all", len(payload), "bytes")
    with sqlite3.connect(Path(root, "objects/catalog.db")) as db:
        assert db.execute("PRAGMA integrity_check").fetchone() == ("ok",)
        assert db.execute("PRAGMA foreign_key_check").fetchall() == []
