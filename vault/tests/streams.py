"""Persistent Redis streams with binary data, sequence IDs and blocking reads."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
import sqlite3
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep

import redis

from service import frame, running


@contextmanager
def rejected(part=None):
    try:
        yield
    except redis.ResponseError as error:
        if part:
            assert part in str(error), (part, error)
    else:
        raise AssertionError("expected Redis rejection")


def connect(service):
    return redis.Redis(host=service.address[0], port=service.port, socket_timeout=6)


def basics(service, r):
    assert r.xlen("races") == 0
    assert r.xrange("races") == []
    assert r.xadd("races", {"name":"test"}, nomkstream=True) is None
    assert not r.exists("races")
    for invalid in ("0", "0-0", "-1", "14--", "0-18446744073709551616", "18446744073709551616"):
        with rejected():
            r.xadd("races", {"name":"horse"}, id=invalid)
    assert not r.exists("races")
    early = {b"name":b"Juniper", b"result":b"\x00\xff"}
    assert r.xadd("races", early, id="0-*") == b"0-1"
    assert r.xadd("races", {"name":"Atlas","cost":"4"}, id="10-2") == b"10-2"
    for name in ("Eclipse","Khartoum"):
        r.xadd("races", {"name":name,"cost":"2"}, id="10-*")
    assert r.xlen("races") == 4
    assert r.type("races") == b"stream"
    assert r.xrange("races",count=1) == [(b"0-1", early)]
    assert [id for id, _ in r.xrange("races",min="(10-2",max="10")] == [b"10-3",b"10-4"]
    assert [id for id, _ in r.xrevrange("races",max="(10-4",count=2)] == [b"10-3",b"10-2"]
    assert r.xread({"absent":"0","races":"10-3"}) == [
        [b"races",[(b"10-4",{b"name":b"Khartoum",b"cost":b"2"})]]]
    assert r.xread({"races":"+"}) == r.xread({"races":"10-3"})
    assert r.xread({"races":"$"}) == []
    assert r.xread({"races":"10-4"}) == []
    r.set("str","value")
    with rejected("WRONGTYPE"):
        r.xread({"races":"0","str":"0"})
    with rejected("WRONGTYPE"):
        r.xadd("str",{"bad":"no"})
    with rejected("WRONGTYPE"):
        r.get("races")
    query = "SELECT entry_id,value FROM streams WHERE key='races' AND field='name' ORDER BY sort_id"
    assert service.api("catalog",{"sql":query})["rows"] == [
        ["0-1","Juniper"], ["10-2","Atlas"], ["10-3","Eclipse"], ["10-4","Khartoum"]]
    print("Generated IDs, exclusive bounds, reverse reading, blobs and SQL catalog OK")
    # Valid IDs before an invalid one in XDEL must not be removed.
    with rejected():
        r.xdel("races","10-2","nonsense")
    assert r.xlen("races") == 4
    assert r.xdel("races","99-1","10-2","10-2") == 1
    assert r.xtrim("races",minid="10-3",approximate=False) == 1
    assert r.xadd("races",{"k":"v"},id="12",maxlen=2,approximate=False) == b"12-0"
    assert [x[0] for x in r.xrange("races")]==[b"10-4",b"12-0"]
    assert r.xtrim("races",maxlen=0,limit=1) == 1
    assert r.xtrim("races",maxlen=0,approximate=False) == 1
    assert r.xlen("races") == 0 and r.exists("races")
    with rejected():
        r.xadd("races", {"name":"dup"}, id="12")
    assert r.xadd("races",{"k":"v"},id="12-*")==b"12-1"
    assert r.rename("races","history")
    assert r.xrange("history")==[(b"12-1",{b"k":b"v"})]
    assert not r.xrange("races")
    large="9223372036854775808-18446744073709551615"
    assert r.xadd("history",{"k":"edge"},id=large)==large.encode()
    assert r.xadd("history",{"k":"next"})==b"9223372036854775809-0"
    assert r.xlen("history")==3
    print("Trimming, atomic deletion, rename and unsigned 64-bit components OK")


def blocking(service,r):
    before=monotonic()
    assert r.xread({"updates":"0"},block=75)==[]
    assert .045 <= monotonic()-before < 2
    with ThreadPoolExecutor(max_workers=3) as pool:
        readers=[pool.submit(r.xread, {"updates":"$","races":"$"}, count=1, block=3000) for _ in range(3)]
        sleep(.15)
        assert all(not reader.done() for reader in readers)
        assert service.api("catalog",{"sql":"SELECT COUNT(*) FROM stream_entries"})["rows"] == [[3]]
        assert r.incr("while-waiting")==1
        xid = r.xadd("updates", {"event":"price","value":"27"})
        for reader in readers:
            assert reader.result(timeout=4) == [[b"updates", [(xid, {b"event":b"price",b"value":b"27"})]]]
    with service.connect() as sock:
        sock.sendall(frame("XREAD","BLOCK","0","STREAMS","updates","$")+frame("PING"))
        sleep(.1)
        r.xadd("updates",{"event":"arrived"})
        data=b""
        while not data.endswith(b"+PONG\r\n"):
            more=sock.recv(512)
            assert more
            data+=more
        assert b"arrived" in data
    with r.pipeline() as pipe:
        pipe.xread({"updates":"$"},block=0).xadd("updates",{"event":"race"})
        assert pipe.execute()[0]==[]
        pipe.watch("updates")
        r.xadd("updates",{"event":"cancel"})
        try:
            pipe.multi()
            pipe.xlen("updates")
            pipe.execute()
        except redis.WatchError:
            pass
        else:
            raise AssertionError("concurrent append must abort WATCH")
    print("Blocking timeouts, fan-out, pipelined reads, concurrent writes, MULTI and WATCH OK")


with TemporaryDirectory() as root:
    with running(root) as service,connect(service) as redis_db:
        basics(service,redis_db)
        blocking(service,redis_db)
    with running(root) as service,connect(service) as redis_db:
        assert redis_db.xlen("updates")==4
        assert redis_db.xadd("history",{"k":"next"})==b"9223372036854775809-1"
        assert redis_db.pexpire("history",45)
        sleep(.12)
        assert redis_db.xlen("history")==0
        assert redis_db.set("updates","string")
        assert service.api("catalog",{"sql":"SELECT COUNT(*) FROM stream_fields"})["rows"]==[[0]]
    with sqlite3.connect(Path(root,"objects/catalog.db")) as db:
        assert db.execute("PRAGMA integrity_check").fetchone()==("ok",)
        assert not db.execute("PRAGMA foreign_key_check").fetchall()
    print("Restart preserves monotonic IDs, expiration and overwrite cascade to all fields OK")
