"""Exercise durable stream groups over RESP and compare to a local Redis 7."""
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
import json
import os
from pathlib import Path
import redis
import sqlite3
from subprocess import Popen, DEVNULL
from tempfile import TemporaryDirectory
from time import sleep, monotonic

from service import running


@contextmanager
def rejected(message=None):
    try:
        yield
    except redis.ResponseError as exc:
        if message:
            assert message in str(exc), (message, exc)
    else:
        raise AssertionError("expected an error")


@contextmanager
def reference(binary):
    with TemporaryDirectory() as tmp:
        path = str(Path(tmp)/"redis.sock")
        proc = Popen([binary, "--save", "", "--port", "0", "--unixsocket", path, "--dir", tmp], stdout=DEVNULL)
        try:
            for _ in range(200):
                if os.path.exists(path):
                    break
                sleep(.01)
            with redis.Redis(unix_socket_path=path, socket_timeout=5) as r:
                yield r
        finally:
            proc.terminate()
            proc.wait(timeout=5)


def compatibility(r):
    # This scenario runs on either implementation without a Vault endpoint.
    k, g = "horse updates", "budget"
    with rejected():
        r.xgroup_create(k,g)
    assert r.xgroup_create(k,g,mkstream=True)
    assert r.xlen(k)==0
    with rejected("BUSYGROUP"):
        r.xgroup_create(k,g)
    assert r.xpending(k,g)==dict(pending=0,min=None,max=None,consumers=[])
    assert r.xreadgroup(g,"unassigned",{k:">"})==[]
    assert r.xgroup_createconsumer(k,g,"worker A")
    assert not r.xgroup_createconsumer(k,g,"worker A")
    for i in range(1,6):
        assert r.xadd(k,{"number":i,"note":b"\0\xff"},id=i)==("%s-0"%i).encode()
    assert r.xgroup_create(k,"reporter",id="$")
    work = r.xreadgroup(g,"worker A",{k:">"},count=2)
    assert work[0][1]==[(b"1-0",{b"number":b"1",b"note":b"\x00\xff"}),(b"2-0",{b"number":b"2",b"note":b"\x00\xff"})],work
    assert r.xreadgroup(g,"worker B",{k:"0"})==[[k.encode(),[]]]
    assert r.xreadgroup(g,"worker B",{k:">"},count=1)[0][1][0][0]==b"3-0"
    assert r.xreadgroup("reporter","worker B",{k:">"})==[]
    groups=r.xinfo_groups(k)
    assert [(x["name"],x["lag"],x["pending"]) for x in groups]==[(b"budget",2,3),(b"reporter",0,0)],groups
    assert groups[0]["entries-read"]==3 and groups[0]["last-delivered-id"]==b"3-0"
    summary=r.xpending(k,g)
    assert summary=={"pending":3,"min":b"1-0","max":b"3-0","consumers":[{"name":b"worker A","pending":2},{"name":b"worker B","pending":1}]},summary
    assert r.xreadgroup(g,"worker A",{k:"1-0"})[0][1]==[work[0][1][1]]
    history=r.xpending_range(k,g,"(1-0","+",3,"worker A")
    assert len(history)==1 and history[0]["times_delivered"]==2,history
    assert not r.xpending_range(k,g,"-","+",10,idle=3600000)
    assert r.xclaim(k,g,"worker B",3600000,["1-0"])==[]
    assert r.xclaim(k,g,"worker B",0,["1-0"],justid=True)==[b"1-0"]
    assert r.xclaim(k,g,"worker A",0,["3-0"],idle=10000,retrycount=7)[0][0]==b"3-0"
    old=r.xpending_range(k,g,"-","+",10,idle=9000)
    assert len(old)==1 and old[0]["consumer"]==b"worker A" and old[0]["times_delivered"]==7,old
    one=r.xautoclaim(k,g,"worker C",0,"0-0",count=1)
    assert one==[b"2-0",[work[0][1][0]],[]],one
    assert r.xpending_range(k,g,"-","+",1)[0]["times_delivered"]==2
    assert r.xack(k,g,"1-0","2-0","1-0")==2
    assert r.xack(k,g,"9-0")==0
    assert r.xack(k,"absent","9-0")==0
    assert r.xautoclaim(k,g,"worker C",0,justid=True)==[b"3-0"]
    assert r.xgroup_delconsumer(k,g,"worker C")==1
    assert r.xpending(k,g)["pending"]==0
    assert len(r.xreadgroup(g,"worker B",{k:">"},noack=True)[0][1])==2
    assert r.xpending(k,g)["pending"]==0
    assert r.xgroup_setid(k,g,"0",entries_read=0)
    assert len(r.xreadgroup(g,"worker B",{k:">"})[0][1])==5
    assert r.xdel(k,"1-0")==1
    assert r.xtrim(k,maxlen=3,approximate=False)==1
    cleaned=r.xautoclaim(k,g,"recovery",0,count=2)
    assert cleaned==[b"3-0",[],[b"1-0",b"2-0"]],cleaned
    assert r.xclaim(k,g,"forced",0,["4-0"],force=True,justid=True)==[b"4-0"]
    assert r.xpending(k,g)["pending"]==3
    info=r.xinfo_stream(k)
    assert info["length"]==3 and info["entries-added"]==5 and info["max-deleted-entry-id"]==b"1-0",info
    assert info["first-entry"][0]==b"3-0" and info["last-entry"][0]==b"5-0",info
    assert r.rename(k,"running")
    assert r.xpending("running",g)["pending"]==3
    assert r.xgroup_destroy("running","reporter")==1
    assert r.xgroup_destroy("running","reporter")==0
    print("Groups, pending ranges, acknowledgments, replay, redelivery, NOACK, trimming, deleted IDs and renaming OK")


def connect(service):
    return redis.Redis(host=service.address[0],port=service.port,socket_timeout=6)


def extra(c,r):
    g="budget"
    assert r.xpending("running",g)["pending"]==3
    consumers = r.xinfo_consumers("running",g)
    assert sum(row["pending"] for row in consumers)==3,consumers
    assert c.api("catalog", {"sql":"SELECT entry_id,owner FROM stream_work ORDER BY sort_id"})["rows"] == [["3-0","worker B"],["4-0","forced"],["5-0","worker B"]]
    def guarded_ack(owner, status=200):
        body=json.dumps({"args":["XACK","running",g,"5-0"],"expectedConsumer":owner}).encode()
        return c.request("POST","/_vault/redis",body,status,{"Content-Type":"application/json"})[0]
    for invalid in ("",False,None,"x\x00y","x"*1025):
        guarded_ack(invalid,400)
    c.api("redis",{"args":["DEL","running"],"expectedConsumer":"worker B"},400)
    assert guarded_ack("other worker")==b":0\r\n"
    assert r.xpending("running",g)["pending"]==3
    r.xdel("running","3-0")
    missing=c.api("catalog",{"sql":"SELECT entry_id FROM stream_work WHERE missing=1"})["rows"]
    assert missing==[["3-0"]],missing
    assert r.xreadgroup(g,"worker B",{"running":"0"})[0][1][0] == (b"3-0", {})
    assert r.xautoclaim("running",g,"reclaim",600000)==[b"0-0",[],[b"3-0"]]
    assert r.xpending("running",g)["pending"]==2
    with rejected():
        r.xack("running",g,"4-0","bad")
    assert r.xpending("running",g)["pending"]==2
    with rejected("NOGROUP"):
        r.xreadgroup("missing","a",{"running":">"})
    with rejected():
        r.xautoclaim("running",g,"claim",0,count=0)
    with rejected():
        r.execute_command("XPENDING","running",g,"IDLE",0,"-")
    with rejected():
        r.execute_command("XREADGROUP")
    with rejected():
        r.execute_command("XGROUP","SETID","running",g)
    with rejected():
        r.execute_command("XREADGROUP","GROUP",g,"a","STREAMS","running","$")
    with r.pipeline() as p:
        p.xgroup_create("running",g)
        p.xreadgroup("missing","a",{"running":">"})
        p.xack("running",g,"4-0")
        result=p.execute(raise_on_error=False)
    assert "BUSYGROUP" in str(result[0]) and "NOGROUP" in str(result[1]) and result[2]==1,result
    assert guarded_ack("worker B")==b":1\r\n"
    assert guarded_ack("worker B")==b":0\r\n"
    assert r.xclaim("running",g,"new",0,["5-0"],force=True,justid=True)==[b"5-0"]
    r.delete("running")
    for table in ["stream_pending","stream_consumers","stream_groups","stream_stats"]:
        assert c.api("catalog",{"sql":"SELECT COUNT(*) FROM "+table})["rows"]==[[0]],table
    print("Restart kept assignments, SQL exposed missing entries, failed commands were atomic, delete cascaded")


def concurrent(c,r):
    for key in ["races","expenses"]:
        r.xgroup_create(key,"accounting",mkstream=True)
    with ThreadPoolExecutor(max_workers=3) as pool:
        def read(name):
            with connect(c) as other:
                return other.xreadgroup("accounting",name,{"races":">","expenses":">"},count=1,block=3000)
        jobs=[pool.submit(read,name) for name in ["one","two"]]
        sleep(.12)
        r.xadd("races",{"horse":"Atlas"},id=1)
        r.xadd("races",{"horse":"Khartoum"},id=2)
        values=[job.result(4) for job in jobs]
        assert sorted(v[0][1][0][0] for v in values)==[b"1-0",b"2-0"],values
        assert len(r.xpending("races","accounting")["consumers"])==2
        wait=pool.submit(read,"three")
        sleep(.1)
        r.xgroup_destroy("expenses","accounting")
        with rejected("NOGROUP"):
            wait.result(3)
    r.xadd("races",{"test":3},id=3)
    with rejected("NOGROUP"):
        r.xreadgroup("accounting","reader",{"races":">","expenses":">"})
    assert r.xreadgroup("accounting","reader",{"races":">"})[0][1][0][0]==b"3-0"
    first=monotonic()
    assert r.xreadgroup("accounting","reader",{"races":">"},block=100)==[]
    assert .08<=monotonic()-first<2
    with r.pipeline() as p:
        p.watch("races")
        assert r.xack("races","accounting","1-0")==1
        p.multi()
        p.get("x")
        try:p.execute()
        except redis.WatchError:pass
        else:raise AssertionError("WATCH should see the ack")
    assert r.pexpire("races",45)
    sleep(.12)
    assert r.xlen("races")==0
    assert c.api("catalog",{"sql":"SELECT COUNT(*) FROM stream_work"})["rows"]==[[0]]
    print("Independent blocking readers, competing consumers, key deletion, atomic multi-stream delivery and WATCH OK")


if __name__=="__main__":
    if os.environ.get("REDIS_REFERENCE"):
        with reference(os.environ["REDIS_REFERENCE"]) as r:
            compatibility(r)
    with TemporaryDirectory() as root:
        with running(root) as c,connect(c) as r:
            compatibility(r)
        with running(root) as c,connect(c) as r:
            extra(c,r)
            concurrent(c,r)
        with sqlite3.connect(Path(root,"objects/catalog.db")) as sql:
            assert sql.execute("PRAGMA integrity_check").fetchone()==("ok",)
            assert not sql.execute("PRAGMA foreign_key_check").fetchall()
