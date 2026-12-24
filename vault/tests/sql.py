"""Run server, transaction, cross-protocol concurrency and recovery checks."""
from contextlib import ExitStack
from pathlib import Path
import sqlite3
from tempfile import TemporaryDirectory

from service import APP, frame, running


def test(client):
    http = client.request
    api = client.api
    assert http("GET", "/_vault/app")[0] == APP.read_bytes()
    http("GET", "/_vault/health", status=403, headers={"Host": "invalid.test"})
    http("POST", "/_vault/execute", "{}", 403, {"Origin": "https://example.com"})
    http("POST", "/_vault/query", "{}", 400)
    with ExitStack() as stack:
        for _ in range(6):
            peer = stack.enter_context(client.connect())
            peer.sendall(frame("PING"))
            assert peer.recv(32) == b"+PONG\r\n"
        assert api("query", {"sql": "SELECT 20*3 AS seconds"})["rows"] == [[60]]
    print("Six idle Redis clients coexist with HTTP and SQL")
    api("execute", {"statements": [
        {"sql": "CREATE TABLE orders(id INTEGER PRIMARY KEY, item TEXT UNIQUE, data BLOB)"},
        {"sql": "INSERT INTO orders VALUES(?, ?, ?)", "params": [1, "horse", {"base64": "AP8="}]},
    ]})
    assert api("query", {"sql": "SELECT data FROM orders"})["rows"] == [[{"base64": "AP8="}]]
    assert api("query", {"sql": "DELETE FROM orders"}, 403)["code"] == "ReadOnly"
    api("catalog", {"sql": "DROP TABLE orders"}, 403)
    api("query", {"sql": "SELECT 1; DELETE FROM orders"}, 400)
    api("execute", {"statements": [
        {"sql": "UPDATE orders SET item='pony'"},
        {"sql": "INSERT INTO orders(id, item) VALUES(2, 'pony')"},
    ]}, 409)
    api("execute", {"sql": "INSERT INTO orders(id,item) VALUES(?,?)", "params": [2, "x');DROP TABLE orders;--"]})
    result = api("query", {"sql": "SELECT * FROM orders ORDER BY id", "limit": 1})
    assert result["truncated"] and result["rows"][0][1] == "horse", result
    data = {"table": 'Profit "24"', "columns": ["Barn", "Qty", "Unit price"],
            "types": ["TEXT", "INTEGER", "REAL"], "rows": [["East", 7, 4.5], ["West", 3, 5]]}
    assert api("tables", data | {"mode": "create"})["inserted"] == 2
    api("tables", data | {"mode": "append", "rows": [["East", 3, 1]]})
    api("tables", data | {"mode": "replace", "rows": [["Oops", 78]]}, 400)
    totals = 'SELECT Barn, SUM(Qty * "Unit price") AS gross FROM "Profit ""24""" GROUP BY Barn ORDER BY gross DESC'
    assert api("query", {"sql": totals})["rows"] == [["East", 34.5], ["West", 15]]
    assert {r[0] for r in api("schema")["rows"]} >= {"orders", data["table"]}
    print("SQL parameters, access control, rollback, grouped totals, table uploads OK")


with TemporaryDirectory() as root:
    with running(root) as service:
        test(service)
    with running(root) as service:
        assert service.api("query", {"sql": "SELECT COUNT(*) FROM orders"})["rows"] == [[2]]
    with sqlite3.connect(Path(root, "objects/data.db")) as db:
        assert db.execute("PRAGMA integrity_check").fetchone() == ("ok",)
        assert db.execute("SELECT data FROM orders WHERE id=1").fetchone() == (b"\x00\xff",)
print("Restart and independent SQLite verification OK")
