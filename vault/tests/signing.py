"""Verify local S3 signing through botocore, including presigned HTTP URLs."""
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit

from s3 import ACCESS, SECRET, BUCKET, KEY, sdk, expect, running


def resource(url):
    parts = urlsplit(url)
    return parts.path + "?" + parts.query


with TemporaryDirectory() as root:
    with running(root, VAULT_ACCESS_KEY=ACCESS, VAULT_SECRET_KEY=SECRET) as client:
        health = client.api("health")
        assert health["signedS3"] is True and ACCESS not in str(health) and SECRET not in str(health)
        code = client.request("GET", "/s3", status=403)[0]
        assert b"AccessDenied" in code
        with expect("SignatureDoesNotMatch"):
            sdk(client, secret="unrelated-test-key").list_buckets()
        with expect("AccessDenied"):
            sdk(client, key="other-user").list_buckets()
        s3 = sdk(client)
        s3.create_bucket(Bucket=BUCKET)
        obj = {"Bucket": BUCKET, "Key": KEY}
        s3.put_object(**obj, Body=b"first", Metadata={"note": "one   two"})
        assert sdk(client, "").get_object(**obj)["Body"].read() == b"first"
        assert s3.list_objects_v2(Bucket=BUCKET, Prefix="drafts/", MaxKeys=3)["KeyCount"] == 1
        for method, op in [("GET", "get_object"), ("PUT", "put_object")]:
            name = resource(s3.generate_presigned_url(op, Params=obj, ExpiresIn=30))
            client.request(method, name.replace("Expires=30", "Expires=45"), status=403)
            client.request(method, name.replace("drafts/", "archives/"), status=403)
            if method == "PUT":
                client.request(method, name, b"second")
            else:
                assert client.request(method, name)[0] == b"first"
        assert s3.get_object(**obj)["Body"].read() == b"second"
        assert b"AccessDenied" in client.request("GET", "/s3/"+BUCKET, status=403)[0]
print("Signed SDK calls, presigned reads/writes, invalid key, tampering and unsigned denial OK")
