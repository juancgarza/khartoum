"""S3 tags, version transitions, and unsupported operation isolation."""
from tempfile import TemporaryDirectory
from urllib.parse import urlencode

from s3 import ACCESS, SECRET, BUCKET, sdk, running, expect


def tags(values):
    return {"TagSet": [{"Key":name,"Value":value} for name,value in values.items()]}


def read(response):
    return {item["Key"]:item["Value"] for item in response["TagSet"]}


def view(c):
    return c.api('catalog',{'sql':'SELECT object_key,name,value FROM tags ORDER BY object_key,name'})["rows"]


with TemporaryDirectory() as root:
    obj = {"Bucket":BUCKET, "Key":"horse.csv"}
    previous = {"barn":"Málaga", "job":"A + B", "empty":""}
    signed = {"VAULT_ACCESS_KEY":ACCESS,"VAULT_SECRET_KEY":SECRET}
    with running(root, **signed) as c:
        s3 = sdk(c)
        s3.create_bucket(Bucket=BUCKET)
        with expect("NoSuchTagSet"):
            s3.get_bucket_tagging(Bucket=BUCKET)
        s3.put_bucket_tagging(Bucket=BUCKET, Tagging=tags({"department":"finance"}))
        assert read(s3.get_bucket_tagging(Bucket=BUCKET))=={"department":"finance"}
        s3.put_bucket_versioning(Bucket=BUCKET, VersioningConfiguration={"Status":"Enabled"})
        first = s3.put_object(**obj,Body=b"id\n1\n",Tagging=urlencode(previous))["VersionId"]
        assert read(s3.get_object_tagging(**obj))==previous
        assert s3.get_object(**obj)["TagCount"]==len(previous)
        second = s3.put_object(**obj,Body=b"id\n1\n2\n")["VersionId"]
        assert not read(s3.get_object_tagging(**obj)) and view(c)==[]
        later = {"year":"2026", "project":"horses", "empty":""}
        s3.put_object_tagging(**obj, Tagging=tags(later))
        assert read(s3.get_object_tagging(**obj,VersionId=second))==later
        assert read(s3.get_object_tagging(**obj,VersionId=first))==previous
        assert view(c)==[["horse.csv",k,v] for k,v in sorted(later.items())]
        with expect("InvalidTag"):
            s3.put_object_tagging(**obj, Tagging=tags({str(i):"x" for i in range(11)}))
        with expect("InvalidTag"):
            s3.put_object(**obj, Body=b"bad", Tagging="key=a&key=b")
        with expect("InvalidTag"):
            s3.put_object_tagging(**obj,Tagging=tags({"x":"y"*257}))
        assert s3.head_object(**obj)["VersionId"]==second
        assert read(s3.get_object_tagging(**obj))==later
        new = obj | {"Key":"archive.csv"}
        s3.copy_object(**new, CopySource=obj|{"VersionId": first})
        assert read(s3.get_object_tagging(**new))==previous
        s3.copy_object(**new, CopySource=obj, TaggingDirective="REPLACE", Tagging="kind=backup")
        assert read(s3.get_object_tagging(**new))=={"kind":"backup"}
        s3.delete_object_tagging(**obj,VersionId=first)
        assert not read(s3.get_object_tagging(**obj,VersionId=first))
        assert read(s3.get_object_tagging(**obj))==later
        print("Tags through PUT, XML, version history, empty values, invalid updates and copy directives OK")
        multi = obj | {"Key":"large.bin"}
        upload = s3.create_multipart_upload(**multi, Tagging="state=ready")["UploadId"]
        part = s3.upload_part(**multi,UploadId=upload,PartNumber=1,Body=b"completed")
    with running(root, **signed) as c:
        s3 = sdk(c)
        s3.complete_multipart_upload(**multi,UploadId=upload,MultipartUpload={"Parts":[{"PartNumber":1,"ETag":part["ETag"]}]})
        assert read(s3.get_object_tagging(**multi))=={"state":"ready"}
        assert c.api("catalog",{"sql":"SELECT count(*) FROM upload_tags"})["rows"]==[[0]]
        assert read(s3.get_bucket_tagging(Bucket=BUCKET))=={"department":"finance"}
        s3.delete_bucket_tagging(Bucket=BUCKET)
        with expect("NoSuchTagSet"):
            s3.get_bucket_tagging(Bucket=BUCKET)
        s3.delete_object(**obj, VersionId=second)
        assert not read(s3.get_object_tagging(**obj))
        assert view(c)==[["archive.csv","kind","backup"],["large.bin","state","ready"]]
        print("Persistent bucket tags, resumed multipart, latest-version SQL view and tag cascades OK")

with TemporaryDirectory() as root, running(root) as c:
    url = "/s3/"+BUCKET
    c.request("PUT",url+"?uploads",status=501)
    c.request("HEAD",url,status=404)
    c.request("PUT",url)
    for invalid in ("?versions","?location","?versionId=1","?list-type=2","?unknown","?uploads"):
        c.request("DELETE",url+invalid,status=501)
    c.request("HEAD",url)
    c.request("PUT",url+"/test",b"one")
    for invalid in ("?versions","?tagging&versions","?prefix=test","?uploads","?versioning"):
        c.request("DELETE",url+"/test"+invalid,status=501)
    assert c.request("GET",url+"/test")[0]==b"one"
    print("Invalid S3 subresources cannot fall through to destructive operations")
