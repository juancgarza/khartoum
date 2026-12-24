"""Concurrent SQL, S3 and Redis requests, framing and deep listing checks."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import ExitStack
from http.client import HTTPConnection
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory

from service import frame, running
from s3 import sdk, BUCKET, DATA


with TemporaryDirectory() as temp, running(temp) as client:
    for path in ("/partial", "/s3/uncreated/partial"):
        status = 200 if path == "/partial" else 404
        client.request("PUT", path, iter((b"part", b"ial")), status)
    assert client.request("GET", "/partial")[0] == b"partial"
    s3 = sdk(client)
    s3.create_bucket(Bucket=BUCKET)
    endpoint = f"/s3/{BUCKET}/"
    client.request("PUT", endpoint+"chunked", iter([DATA[:17], DATA[17:129], DATA[129:]]))
    assert s3.get_object(Bucket=BUCKET, Key="chunked")["Body"].read() == DATA
    for header, status in [
        ("Content-Length: 67108865", 413),
        ("Content-Length: 1\r\nContent-Length: 0", 400),
        ("Content-Length: 1\r\nTransfer-Encoding: chunked", 400),
        ("Transfer-Encoding: compress", 400),
        ("Expect: mystery", 417),
    ]:
        with client.connect() as sock:
            req = f"PUT /invalid HTTP/1.1\r\nHost: 127.0.0.1:{client.port}\r\n{header}\r\n\r\n"
            sock.sendall(req.encode())
            assert int(sock.recv(1024).split(b" ")[1]) == status
    client.request("GET", "/invalid", status=404)
    print("Streamed HTTP bodies, size and request-framing checks OK")
    client.api("execute", {"sql": "CREATE TABLE readings(run INTEGER PRIMARY KEY, value REAL)"})
    with ExitStack() as stack:
        for _ in range(3):
            idle = stack.enter_context(client.connect())
            idle.sendall(frame("PING"))
            assert idle.recv(100) == b"+PONG\r\n"

        def work(i):
            if i % 3 == 0:
                with client.connect() as peer:
                    peer.sendall(frame("INCR", "measure"))
                    return int(peer.makefile("rb").readline()[1:])
            if i % 3 == 1:
                client.api("execute", {"sql": "INSERT INTO readings VALUES(?,?)", "params": [i, i*.5]})
            else:
                data = str(i).encode()
                path = endpoint+"nested/"+str(i)
                client.request("PUT", path, data)
                assert client.request("GET", path)[0] == data

        with ThreadPoolExecutor(9) as pool:
            results = list(pool.map(work, range(90)))
        assert sorted(results[::3]) == list(range(1, 31))
        assert client.api("query", {"sql": "SELECT COUNT(*) FROM readings"})["rows"] == [[30]]
        assert s3.list_objects_v2(Bucket=BUCKET, Prefix="nested/")["KeyCount"] == 30
    print("SQL, S3 and Redis operations interleaved under concurrent load OK")
    for i in range(270):
        client.request("PUT", endpoint+f"data/{i:03}", b"a")
    objects = s3.list_objects_v2(Bucket=BUCKET, Prefix="data/", MaxKeys=260)
    assert len(objects["Contents"]) == 260 and objects["IsTruncated"]
    assert objects["Contents"][-1]["Key"] == "data/259"
    last = s3.list_objects_v2(Bucket=BUCKET, Prefix="data/",
                              ContinuationToken=objects["NextContinuationToken"])
    assert len(last["Contents"]) == 10 and not last["IsTruncated"]
    listing = s3.list_objects_v2(Bucket=BUCKET, Delimiter="/", MaxKeys=3)
    assert not listing["IsTruncated"] and listing["KeyCount"] == 3
    assert [x["Prefix"] for x in listing["CommonPrefixes"]] == ["data/", "nested/"]
    print("Multi-batch listing with 270 keys and delimiter grouping OK")
