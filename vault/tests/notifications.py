"""SDK bucket changes delivered transactionally to durable RESP2 streams."""
import json
from tempfile import TemporaryDirectory
from urllib.parse import unquote_plus

import redis

from s3 import ACCESS, SECRET, BUCKET, sdk, expect, running

ARN="arn:aws:sqs:local:000000000000:"
AUTH={"VAULT_ACCESS_KEY":ACCESS,"VAULT_SECRET_KEY":SECRET}
OBJ={"Bucket":BUCKET,"Key":"Orders + July/race #42 & pony🐴.csv"}
RULES={"QueueConfigurations":[
    {"Id":"csv","QueueArn":ARN+"orders","Events":["s3:ObjectCreated:*","s3:ObjectRemoved:*"],
     "Filter":{"Key":{"FilterRules":[{"Name":"prefix","Value":"Orders+%2B+July%2F"},{"Name":"suffix","Value":".csv"}]}}},
    {"Id":"tags","QueueArn":ARN+"labels","Events":["s3:ObjectTagging:*","s3:ObjectCreated:Copy"]},
]}


def connect(c):
    return redis.Redis(host=c.address[0],port=c.port,socket_timeout=5,decode_responses=True)


def check_rules(s3):
    current=s3.get_bucket_notification_configuration(Bucket=BUCKET)["QueueConfigurations"]
    assert len(current)==2
    assert current[1]==RULES["QueueConfigurations"][1]
    assert current[0]["QueueArn"]==ARN+"orders"
    assert current[0]["Events"]==RULES["QueueConfigurations"][0]["Events"]
    filters=current[0]["Filter"]["Key"]["FilterRules"]
    assert [unquote_plus(x["Value"]) for x in filters]==["Orders + July/",".csv"]


with TemporaryDirectory() as root:
    with running(root,**AUTH) as c, connect(c) as r:
        s3=sdk(c)
        s3.create_bucket(Bucket=BUCKET)
        s3.put_bucket_versioning(Bucket=BUCKET,VersioningConfiguration={"Status":"Enabled"})
        s3.put_bucket_notification_configuration(Bucket=BUCKET,NotificationConfiguration=RULES)
        check_rules(s3)
        unsafe={"QueueConfigurations":[{"QueueArn":"arn:aws:sqs:us-east-1:123456789012:requests","Events":["s3:ObjectCreated:*"]}]}
        with expect("InvalidArgument"):
            s3.put_bucket_notification_configuration(Bucket=BUCKET,NotificationConfiguration=unsafe)
        check_rules(s3)
        s3.put_object(Bucket=BUCKET,Key="other.csv",Body=b"ignore")
        s3.put_object(Bucket=BUCKET,Key="Orders + July/test.txt",Body=b"ignore")
        assert not r.exists("s3:orders")
        data=b"Name,Cost\nEclipse,20\n"
        first=s3.put_object(**OBJ,Body=data)["VersionId"]
        result=r.xrange("s3:orders")
        assert len(result)==1
        _,fields=result[0]
        assert fields["event"]=="ObjectCreated:Put"
        assert fields["key"]==OBJ["Key"] and fields["version"]==first
        event=json.loads(fields["body"])["Records"][0]
        assert event["eventName"]==fields["event"]
        assert event["s3"]["bucket"]["name"]==BUCKET
        info=event["s3"]["object"]
        assert unquote_plus(info["key"])==OBJ["Key"] and info["size"]==len(data)
        assert int(info["sequencer"],16)==int(fields["event_id"])
        assert info["versionId"]==first
        assert s3.head_object(**OBJ)["ETag"]=='"'+info["eTag"]+'"'
        assert not r.exists("s3:labels")
        s3.put_object_tagging(**OBJ,Tagging={"TagSet":[{"Key":"branch","Value":"north"}]})
        s3.delete_object_tagging(**OBJ)
        other=OBJ | {"Key":"Orders + July/other.csv"}
        s3.copy_object(**other,CopySource=OBJ)
        s3.delete_object(**other)
        assert [v["event"] for _,v in r.xrange("s3:labels")]==["ObjectTagging:Put","ObjectTagging:Delete","ObjectCreated:Copy"]
        assert [v["event"] for _,v in r.xrange("s3:orders")]==["ObjectCreated:Put","ObjectCreated:Copy","ObjectRemoved:DeleteMarkerCreated"]
        print("Bucket filters, escaped key, copy, tag and marker events with structured payloads OK")
    with running(root,**AUTH) as c,connect(c) as r:
        s3=sdk(c)
        check_rules(s3)
        s3.delete_object(**OBJ,VersionId=first)
        multi=s3.create_multipart_upload(**OBJ)["UploadId"]
        part=s3.upload_part(**OBJ,UploadId=multi,PartNumber=1,Body=b"data")
        s3.complete_multipart_upload(**OBJ,UploadId=multi,MultipartUpload={"Parts":[{"PartNumber":1,"ETag":part["ETag"]}]})
        assert [row["event"] for _,row in r.xrange("s3:orders")][-2:]==["ObjectRemoved:Delete","ObjectCreated:CompleteMultipartUpload"]
        assert r.xlen("s3:orders")==5
        r.set("s3:labels","conflicting destination")
        # A copy normally sends to two streams. No partial copy or event
        # may escape when the second destination has changed type.
        target=OBJ | {"Key":"Orders + July/failed.csv"}
        with expect("InvalidDestination"):
            s3.copy_object(**target,CopySource=OBJ)
        with expect("NoSuchKey"):
            s3.get_object(**target)
        assert r.get("s3:labels")=="conflicting destination" and r.xlen("s3:orders")==5
        row=c.api("catalog",{"sql":"SELECT count(*) FROM events WHERE object_key=?","params":[target["Key"]]})
        assert row["rows"]==[[0]]
        r.delete("s3:labels")
        s3.copy_object(**target,CopySource=OBJ)
        assert r.xlen("s3:orders")==6 and r.xlen("s3:labels")==1
        s3.put_bucket_notification_configuration(Bucket=BUCKET,NotificationConfiguration={})
        assert not s3.get_bucket_notification_configuration(Bucket=BUCKET).get("QueueConfigurations")
        s3.put_object(**target,Body=b"no notification")
        assert r.xlen("s3:orders")==6
        print("Restart, multipart completion, atomic destination conflict, retry and rule removal OK")
