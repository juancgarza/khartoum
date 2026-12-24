"""Cross-protocol behavior via redis-py, HTTP and the SQLite catalog."""
from concurrent.futures import ThreadPoolExecutor
import json
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory
import time

import redis
from service import running


def test(client):
    r = redis.Redis(host=client.address[0], port=client.port, socket_timeout=6)
    assert r.ping() and r.echo(b"\0\xff") == b"\0\xff"
    assert r.get("legacy/key") == b"old"
    assert r.delete("legacy/key") == 1
    assert r.mset({"horse": "Khartoum", "cost": 60, "binary": b"\xff\0"})
    assert r.mget(["horse", "cost", "binary", "missing"]) == [b"Khartoum", b"60", b"\xff\0", None]
    assert not r.msetnx({"horse": "new", "unused": 1}) and not r.exists("unused")
    assert r.set("horse", "pony", get=True) == b"Khartoum"
    assert r.set("horse", "no", nx=True) is None
    assert r.append("horse", "tail") == 8
    assert r.getrange("horse", -4, -1) == b"tail"
    assert r.setrange("horse", 8, b"s") == 9 and r.strlen("horse") == 9
    assert r.incrby("cost", 4) == 64 and r.decrby("cost", 2) == 62
    assert r.incrbyfloat("cost", .25) == 62.25
    assert r.expire("cost", 30) and 0 < r.ttl("cost") <= 30
    assert r.persist("cost") and r.ttl("cost") == -1
    assert r.set("temp", "a", px=100)
    assert r.set("temp", "b", xx=True, keepttl=True)
    assert 0 < r.pttl("temp") <= 100
    time.sleep(.12)
    assert r.get("temp") is None and r.pttl("temp") == -2
    assert set(r.scan_iter(match="h[oa]*", count=1)) == {b"horse"}
    assert r.keys("b?nar*") == [b"binary"]
    assert r.dbsize() == 3 and r.exists("horse", "cost", "horse", "missing") == 3
    client.request("PUT", "/short", b"1", headers={"X-Vault-TTL-Ms": "5000"})
    assert 0 < r.pttl("short") <= 5000
    assert r.getdel("short") == b"1"
    res = client.request("POST", "/_vault/redis", json.dumps({"args": ["get", "binary"]}),
                         headers={"Content-Type": "application/json"})[0]
    assert res == b"$2\r\n\xff\0\r\n"
    print("Migration, expiration, binary data, scans, counters and multi-key commands OK")
    assert r.hset("hash", mapping={"name": "horse", b"\xff": b"\0"}) == 2
    assert r.hincrby("hash", "price", 12) == 12
    assert r.hincrby("hash", "price", -2) == 10
    assert r.hmget("hash", ["name", "price", "missing"]) == [b"horse", b"10", None]
    assert r.hlen("hash") == 3 and r.hexists("hash", "price")
    assert r.hdel("hash", "price", "absent") == 1
    assert r.hgetall("hash") == {b"name": b"horse", b"\xff": b"\0"}
    assert r.sadd("one", "a", "b", "a") == 2
    assert r.sadd("two", "c", "b") == 2
    assert r.sinter("one", "two") == {b"b"}
    assert r.sdiff("one", "two") == {b"a"}
    assert r.sunion("one", "two") == {b"a", b"b", b"c"}
    assert r.sismember("one", "a") and r.srem("one", "a") == 1
    assert r.lpush("list", 1, 2, 3) == 3 and r.rpush("list", 4, 5) == 5
    assert r.lrange("list", 0, -1) == [b"3", b"2", b"1", b"4", b"5"]
    assert r.lindex("list", -1) == b"5"
    assert r.lpop("list") == b"3" and r.rpop("list", 2) == [b"5", b"4"]
    assert r.ltrim("list", 0, 0) and r.llen("list") == 1
    assert r.rename("list", "queue") and r.lpop("queue") == b"2" and not r.exists("queue")
    assert r.zadd("race", {"pony": 31, "horse": 29.4, "mule": 34}) == 3
    assert r.zrange("race", 0, -1, withscores=True)[0] == (b"horse", 29.4)
    assert r.zrank("race", "pony") == 1 and r.zrevrank("race", "horse") == 2
    assert r.zincrby("race", -3, "pony") == 28
    assert r.zscore("race", "pony") == 28 and r.zrevrange("race", -1, -1) == [b"pony"]
    assert r.zrem("race", "mule") == 1 and r.zcard("race") == 2
    print("Hashes, sets, lists, sorted sets and atomic rename OK")
    pipe = r.pipeline()
    try:
        pipe.watch("horse")
        assert pipe.get("horse") == b"ponytails"
        client.request("DELETE", "/horse", status=204)
        client.request("PUT", "/horse", b"ponytails")
        pipe.multi()
        pipe.set("horse", "conflict")
        try:
            pipe.execute()
            raise AssertionError("WATCH failed to detect ABA")
        except redis.WatchError:
            pass
        assert r.get("horse") == b"ponytails"
        assert pipe.set("total", 1).incr("total").get("total").execute() == [True, 2, b"2"]
        replies = pipe.incr("total").incr("hash").incr("total").execute(raise_on_error=False)
        assert replies[0] == 3 and isinstance(replies[1], redis.ResponseError) and replies[2] == 4, replies
    finally:
        pipe.reset()
    assert r.type("hash") == b"hash"
    workers, increments = 6, 25

    def add(_):
        with r.pipeline(transaction=False) as batch:
            for _ in range(increments):
                batch.incr("concurrent")
            return batch.execute()

    with ThreadPoolExecutor(workers) as pool:
        replies = sum(pool.map(add, range(workers)), [])
    assert sorted(replies) == list(range(1, workers * increments + 1))
    assert client.api("catalog", {"sql": "SELECT kind, COUNT(*) FROM kv WHERE key='race' GROUP BY kind"})["rows"] == [["zset", 1]]
    r.close()
    r.connection_pool.disconnect()
    print("Cross-protocol WATCH, MULTI, per-command errors and concurrent counters OK")


with TemporaryDirectory() as root:
    objects = Path(root, "objects")
    objects.mkdir()
    (objects / "k-legacy@key").write_bytes(b"old")
    with running(root) as service:
        test(service)
    with running(root) as service:
        r = redis.Redis(host="127.0.0.1", port=service.port)
        assert not r.exists("legacy/key") and r.get("concurrent") == b"150"
        assert r.hget("hash", b"\xff") == b"\0"
        assert r.zcard("race") == 2
        r.set("race", "now a string")
        assert r.get("race") == b"now a string"
        r.close()
    with sqlite3.connect(objects / "catalog.db") as db:
        assert db.execute("PRAGMA integrity_check").fetchone() == ("ok",)
        assert db.execute("PRAGMA foreign_key_check").fetchall() == []
        assert db.execute("SELECT COUNT(*) FROM members WHERE key='race'").fetchone() == (0,)
print("One-time import, restart, persisted collections and cascade cleanup OK")
