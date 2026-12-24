"""S3 Select requests and event-stream responses through real botocore."""
from tempfile import TemporaryDirectory
import gzip
import json

from s3 import ACCESS, SECRET, BUCKET, sdk, expect, running

AUTH = {"VAULT_ACCESS_KEY": ACCESS, "VAULT_SECRET_KEY": SECRET}
CSV = {"CSV": {"FileHeaderInfo":"USE"}}
OBJ = {"Bucket": BUCKET, "Key":"inbox/Сігма №1.csv"}


def select(s3, expression, mode=CSV, output=None, **extra):
    result=s3.select_object_content(**OBJ, ExpressionType="SQL", Expression=expression,
        InputSerialization=mode, OutputSerialization=output or {"JSON":{}}, **extra)
    payload=result["Payload"]
    try:
        events=list(payload)
    finally:
        payload.close()
    assert "End" in events[-1], events[-1]
    stats=events[-2]["Stats"]["Details"]
    records=[event["Records"]["Payload"] for event in events if "Records" in event]
    data=b"".join(records)
    assert stats["BytesReturned"]==len(data)
    if extra.get("RequestProgress",{}).get("Enabled"):
        assert events[0]["Progress"]["Details"]["BytesReturned"]==0
    if output and "CSV" in output:
        return data,stats,len(records)
    return [json.loads(line) for line in data.splitlines()],stats,len(records)


def exercise(c):
    s3=sdk(c)
    s3.create_bucket(Bucket=BUCKET)
    data='Horse,Cost,Ref\r\nKhartoum,54,001\r\nEclipse,30,002\r\n"Star, ""junior""",12,003\r\n'.encode()
    s3.put_object(**OBJ,Body=data)
    values,stats,_=select(s3,'SELECT s.Horse,s.Ref,CAST(s.Cost AS INT)*2 AS total FROM S3Object s WHERE CAST(s.Cost AS INT)>20 ORDER BY total DESC',RequestProgress={"Enabled":True})
    assert values==[{"Horse":"Khartoum","Ref":"001","total":108},{"Horse":"Eclipse","Ref":"002","total":60}],values
    assert stats["BytesScanned"]==stats["BytesProcessed"]==len(data),stats
    output,_,_=select(s3,'SELECT s._1, s._3 FROM S3Object AS s',{"CSV":{"FileHeaderInfo":"IGNORE"}},{"CSV":{"QuoteFields":"ALWAYS","FieldDelimiter":"|"}})
    assert output==b'"Khartoum"|"001"\n"Eclipse"|"002"\n"Star, ""junior"""|"003"\n',output
    row=data.index(b"Eclipse")
    projected,stats,_=select(s3,'SELECT * FROM S3Object',ScanRange={"Start":row-2,"End":row+1})
    assert len(projected)==1 and projected[0]["Horse"]=="Eclipse"
    assert stats["BytesProcessed"]==4
    last,_,_=select(s3,'SELECT Horse FROM S3Object', ScanRange={"End":len(data)-data.index(b'"Star')})
    assert last==[{"Horse":'Star, "junior"'}]
    print("Real event-stream decoding, headers, projection, custom CSV output, progress, stats and scan ranges OK")
    content=b'Item;Amount\n# Skip comment\n"Lines\n2";15\n"X & Y";30\n'
    zipped=gzip.compress(content)
    s3.put_object(**OBJ,Body=zipped)
    values,stats,_=select(s3,"SELECT Item FROM S3Object WHERE Item <> 'X & Y'",
        {"CompressionType":"GZIP","CSV":{"FileHeaderInfo":"USE","FieldDelimiter":";","AllowQuotedRecordDelimiter":True}})
    assert values==[{"Item":"Lines\n2"}],values
    assert stats["BytesScanned"]==len(zipped) and stats["BytesProcessed"]==len(content)
    with expect("InvalidArgument"):
        select(s3,"SELECT * FROM S3Object", {"CompressionType":"GZIP","CSV":{}},ScanRange={"Start":0})
    with expect("InvalidCompressionFormat"):
        s3.put_object(**OBJ,Body=zipped[:-3])
        select(s3,"SELECT * FROM S3Object", {"CompressionType":"GZIP","CSV":{}})
    print("GZIP, comments, quoted record delimiters and invalid payloads OK")
    lines=[
        {"region":"West","cost":4.25,"note":"first"},
        {"cost":3,"region":"East","meta":{"tags":["abc",2]}},
        {"region":"West","cost":.75},
    ]
    jsonl="\n".join(json.dumps(item) for item in lines).encode()
    s3.put_object(**OBJ, Body=jsonl)
    mode={"JSON":{"Type":"LINES"}}
    values,_,_=select(s3,"SELECT region, SUM(cost) AS total FROM S3Object[*] AS s GROUP BY region ORDER BY total DESC",mode)
    assert values==[{"region":"West","total":5},{"region":"East","total":3}],values
    s3.put_object(**OBJ, Body=json.dumps(lines).encode())
    document={"JSON":{"Type":"DOCUMENT"}}
    values,_,_=select(s3,"SELECT note,meta, 'S3Object[*]' AS literal FROM S3Object[*] s WHERE region='East'",document)
    assert values==[{"note":None,"meta":'{"tags":["abc",2]}',"literal":"S3Object[*]"}],values
    with expect("InvalidExpression"):
        select(s3,"SELECT 1; DELETE FROM S3Object",document)
    with expect("InvalidExpression"):
        select(s3,"UPDATE S3Object SET region='X'",document)
    with expect("DatabaseError"):
        select(s3,"SELECT * FROM kv",document)
    with expect("DatabaseError"):
        select(s3,"SELECT * FROM orders",document)
    assert s3.get_object(**OBJ)["Body"].read()==json.dumps(lines).encode()
    assert c.api("query",{"sql":"SELECT * FROM orders"})["rows"]==[[1]]
    print("JSON Lines, JSON documents, union of fields, aggregates and isolation from both persistent databases OK")
    # Long multibyte output crosses frame boundaries. Decode the combined
    # bytes only after the SDK has checked every event payload and CRC.
    data=("Horse,Value\n"+"María 🐴,42\n"*8200).encode()
    s3.put_object(**OBJ,Body=data)
    raw,stats,count=select(s3,"SELECT * FROM S3Object",output={"CSV":{}})
    assert count>1 and raw==data.split(b"\n",1)[1],(count,len(raw))
    assert stats["BytesReturned"]==len(raw)
    values,stats,count=select(s3,"SELECT * FROM S3Object WHERE Value='nothing'")
    assert values==[] and stats["BytesReturned"]==0
    print("Multiple Records frames, CRC verification, Unicode and empty results OK")


with TemporaryDirectory() as root, running(root,**AUTH) as service:
    service.api("execute",{"statements":[{"sql":"CREATE TABLE orders(id INTEGER)"},{"sql":"INSERT INTO orders VALUES(1)"}]})
    exercise(service)
