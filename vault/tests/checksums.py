"""Independent checks of S3 attributes, part boundaries, checksums and retry."""
from base64 import b64encode
from hashlib import sha1, sha256, sha512
from tempfile import TemporaryDirectory
from zlib import crc32

from s3 import ACCESS, SECRET, BUCKET, sdk, expect, running

AUTH={"VAULT_ACCESS_KEY":ACCESS, "VAULT_SECRET_KEY":SECRET}
OBJ={"Bucket":BUCKET, "Key":"backup.sqlite"}
ATTRS=["ETag","ObjectParts","StorageClass","ObjectSize","Checksum"]


def encode(data):
    return b64encode(data).decode()


def crc(data):
    return encode(crc32(data).to_bytes(4, "big"))


def digest(data):
    return encode(sha256(data).digest())


def single(s3):
    data=b"123456789"
    versions={}
    inputs=s3.meta.service_model.shape_for("PutObjectRequest").members
    for algorithm,checksum in (("SHA1",encode(sha1(data).digest())),("SHA256",digest(data)),
                ("CRC32",crc(data)),("CRC32C",encode(bytes.fromhex("e3069283"))),
                ("CRC64NVME",encode(bytes.fromhex("ae8b14860a799888"))),("SHA512",encode(sha512(data).digest()))):
        key="Checksum"+algorithm
        if key not in inputs:
            continue
        put=s3.put_object(**OBJ, Body=data, **{key:checksum})
        assert put[key]==checksum,put
        versions[key]=(put["VersionId"],checksum)
        with expect("BadDigest"):
            s3.put_object(**OBJ, Body=data+b"!", **{key:checksum})
    for key,(version,checksum) in versions.items():
        old=OBJ | {"VersionId":version}
        head=s3.head_object(**old,ChecksumMode="ENABLED")
        assert head[key]==checksum,head
        info=s3.get_object_attributes(**old,ObjectAttributes=ATTRS)
        assert info["ObjectSize"]==len(data) and info["ETag"]==head["ETag"].strip('"'),info
        assert info["Checksum"][key]==checksum
        assert info["VersionId"]==version and info["StorageClass"]=="STANDARD"
    copy=s3.copy_object(**OBJ,CopySource=OBJ,ChecksumAlgorithm="SHA256")
    assert copy["CopyObjectResult"]["ChecksumSHA256"]==digest(data)
    assert s3.get_object(**OBJ, PartNumber=1)["Body"].read()==data
    with expect("InvalidPartNumber"):
        s3.get_object(**OBJ,PartNumber=2)
    with expect("NotImplemented"):
        s3.put_object(**OBJ,Body=data,ServerSideEncryption="AES256")
    with expect("NotImplemented"):
        s3.put_object(**OBJ,Body=data,ACL="public-read")
    print("Versioned attributes, incorrect digest rejection, checksum conversion and unsupported storage settings OK")


def begin(s3,parts):
    response=s3.create_multipart_upload(**OBJ,ChecksumAlgorithm="SHA256")
    assert response["ChecksumAlgorithm"]=="SHA256"
    target=OBJ | {"UploadId":response["UploadId"]}
    manifest=[]
    for i,part in enumerate(parts,1):
        result=s3.upload_part(**target,PartNumber=i,Body=part,ChecksumAlgorithm="SHA256")
        assert result["ChecksumSHA256"]==digest(part)
        manifest.append({"PartNumber":i,"ETag":result["ETag"],"ChecksumSHA256":digest(part)})
    return target,manifest


def complete(s3,target,manifest,parts):
    stage=s3.list_parts(**target)
    assert stage["ChecksumAlgorithm"]=="SHA256" and [p["ChecksumSHA256"] for p in stage["Parts"]]==list(map(digest,parts))
    with expect("BadDigest"):
        s3.complete_multipart_upload(**target,MultipartUpload={"Parts":[manifest[0], manifest[1] | {"ChecksumSHA256":digest(b"wrong")}]})
    with expect("BadDigest"):
        s3.complete_multipart_upload(**target,MultipartUpload={"Parts":manifest},ChecksumSHA256=digest(b"wrong"))
    assert len(s3.list_parts(**target)["Parts"])==2
    full=digest(b''.join(sha256(part).digest() for part in parts))+"-2"
    wrote=s3.complete_multipart_upload(**target,MultipartUpload={"Parts":manifest},ChecksumSHA256=full)
    assert wrote["ChecksumSHA256"]==full,wrote
    info=s3.get_object_attributes(**OBJ,ObjectAttributes=ATTRS,MaxParts=1)
    assert info["ObjectSize"]==len(parts[0])+len(parts[1])
    assert info["Checksum"]["ChecksumSHA256"]==full
    page=info["ObjectParts"]
    assert page["TotalPartsCount"]==2 and page["NextPartNumberMarker"]==1 and page["IsTruncated"]
    assert len(page["Parts"])==1 and page["Parts"][0]["ChecksumSHA256"]==digest(parts[0])
    remaining=s3.get_object_attributes(**OBJ,ObjectAttributes=["ObjectParts"],PartNumberMarker=1)["ObjectParts"]
    assert not remaining["IsTruncated"] and remaining["Parts"][0]["PartNumber"]==2
    for i,part in enumerate(parts,1):
        result=s3.get_object(**OBJ,PartNumber=i,ChecksumMode="ENABLED")
        assert result["PartsCount"]==2
        assert result["Body"].read()==part and result["ChecksumSHA256"]==digest(part)
    with expect("416"):
        s3.head_object(**OBJ,PartNumber=3)
    print("Restarted multipart checksums, retry, composite checksum, paginated attributes and individual part GET OK")


def whole(s3):
    if "ChecksumType" not in s3.meta.service_model.shape_for("CreateMultipartUploadRequest").members:
        return
    start=s3.create_multipart_upload(**OBJ,ChecksumType="FULL_OBJECT",ChecksumAlgorithm="CRC32")
    data=b"whole object"
    target=OBJ | {"UploadId":start["UploadId"]}
    result=s3.upload_part(**target,PartNumber=1,Body=data,ChecksumAlgorithm="CRC32")
    manifest={"Parts":[{"PartNumber":1,"ETag":result["ETag"]}]}
    with expect("InvalidArgument"):
        s3.complete_multipart_upload(**target,MultipartUpload=manifest,ChecksumCRC32=crc(data),MpuObjectSize=13)
    done=s3.complete_multipart_upload(**target,MultipartUpload=manifest,ChecksumCRC32=crc(data),MpuObjectSize=len(data))
    assert done["ChecksumCRC32"]==crc(data)
    assert done["ChecksumType"]=="FULL_OBJECT"
    assert s3.get_object(**OBJ,ChecksumMode="ENABLED")["Body"].read()==data
    print("Whole-object multipart checksum and assembled-byte-count validation OK")


with TemporaryDirectory() as root:
    parts=[bytes(range(256))*(5*4096),b"trailer"]
    with running(root,**AUTH) as client:
        s3=sdk(client)
        s3.create_bucket(Bucket=BUCKET)
        s3.put_bucket_versioning(Bucket=BUCKET,VersioningConfiguration={"Status":"Enabled"})
        single(s3)
        target,manifest=begin(s3,parts)
    with running(root,**AUTH) as client:
        s3=sdk(client)
        complete(s3,target,manifest,parts)
        whole(s3)
        assert client.api("catalog",{"sql":"SELECT COUNT(*) FROM staged_checksums"})["rows"]==[[0]]
