"""Exercise PostgreSQL protocol v3 on the same port and files as HTTP."""
from contextlib import closing, contextmanager
import shutil
import subprocess
from tempfile import TemporaryDirectory

import psycopg2
from service import running, frame


def connect(c, name="vault"):
    return psycopg2.connect(host=c.address[0], port=c.port, user="local",
                            dbname=name, connect_timeout=3, sslmode="prefer")


@contextmanager
def rejected(code=None):
    try:
        yield
    except psycopg2.Error as error:
        if code is not None:
            assert error.pgcode == code, (code, error.pgcode, error)
        else:
            assert error.pgcode
    else:
        raise AssertionError("statement should have failed")


def main(c):
    def query(sql):
        return c.api("query", {"sql": sql})["rows"]

    if shutil.which("psql"):
        result = subprocess.run(
            ["psql", "-X", "-w", "-At", "-v", "ON_ERROR_STOP=1",
             "-d", f"postgresql://local@127.0.0.1:{c.port}/vault",
             "-c", "SELECT 'psql;ready', 6 * 7, 'quoted ''single'''"],
            check=True, stdout=subprocess.PIPE, timeout=5)
        assert result.stdout == b"psql;ready|42|quoted 'single'\n", result
        print("psql connected with a normal PostgreSQL URL")
    with closing(connect(c)) as a, closing(connect(c)) as b:
        aa, bb = a.cursor(), b.cursor()
        bb.execute("SELECT version()")
        assert "Vault" in bb.fetchone()[0]
        aa.execute("CREATE TABLE prices (id INTEGER PRIMARY KEY, item TEXT UNIQUE, price REAL, data BLOB)")
        aa.execute("INSERT INTO prices VALUES(1, %s, %s, x'0001ff') RETURNING id", ("rice; DROP TABLE prices", 42.75))
        assert aa.fetchone() == (1,)
        a.commit()
        aa.execute("SELECT id, item, price, data, NULL FROM prices")
        data = aa.fetchone()
        assert data[:3] == (1, "rice; DROP TABLE prices", 42.75) and bytes(data[3]) == b"\0\x01\xff" and data[4] is None, data
        aa.execute("UPDATE prices SET price=500 WHERE id=1")
        aa.execute("SELECT price FROM prices")
        assert aa.fetchone() == (500.0,)
        bb.execute("SELECT price FROM prices")
        assert bb.fetchone() == (42.75,)
        assert query("SELECT price FROM prices") == [[42.75]]
        c.api("execute", {"sql": "DELETE FROM prices"}, 503)
        with rejected("55P03"):
            bb.execute("DELETE FROM prices")
        with rejected("25P02"):
            bb.execute("SELECT 1")
        b.rollback()
        a.commit()
        assert query("SELECT price FROM prices") == [[500]]
        bb.execute("SELECT price FROM prices")
        assert bb.fetchone() == (500.0,)
        bb.execute("UPDATE prices SET price=999")
        b.rollback()
        assert query("SELECT price FROM prices") == [[500]]
        print("Text, numbers, NULL, BLOB, RETURNING, conflict handling, cross-protocol isolation and rollback OK")
        a.set_session(readonly=True)
        with rejected("25006"):
            aa.execute("UPDATE prices SET price=0")
        a.rollback()
        a.set_session(readonly=False)
        aa.execute("UPDATE prices SET price=555")
        with rejected():
            aa.execute("INSERT INTO prices(id) VALUES(1)")
        a.rollback()
        aa.execute("UPDATE prices SET price=42")
    # Closing a socket with an open write transaction must release the lease.
    with closing(connect(c)) as db:
        db.autocommit = True
        cur = db.cursor()
        cur.execute("SELECT price FROM prices")
        assert cur.fetchone() == (500.0,)
        with rejected():
            cur.execute("UPDATE prices SET price=12; INSERT INTO prices (id) VALUES (1)")
        cur.execute("SELECT price FROM prices")
        assert cur.fetchone() == (500.0,)
        cur.execute("/* ; */ UPDATE prices SET price=69; -- '' \n SELECT price FROM prices")
        assert cur.fetchone() == (69.0,)
        cur.execute("SHOW TABLES")
        assert ("prices", "table") in cur.fetchall()
        print("Disconnect rollback and simple multi-statement atomicity OK")
    c.request("PUT", "/s3/wire-test")
    c.request("PUT", "/s3/wire-test/greeting.txt", b"Hi")
    with c.connect() as peer:
        peer.sendall(frame("SET", "horse", "Khartoum"))
        assert peer.recv(32) == b"+OK\r\n"
    with closing(connect(c, "catalog")) as db:
        cur = db.cursor()
        cur.execute("SELECT bucket, object_key, bytes FROM objects")
        assert cur.fetchall() == [("wire-test", "greeting.txt", 2)]
        cur.execute("SELECT key, value FROM kv")
        key, value = cur.fetchone()
        assert key == "horse" and bytes(value) == b"Khartoum"
        with rejected("25006"):
            cur.execute("DELETE FROM kv")
        db.rollback()
    assert c.request("GET", "/horse")[0] == b"Khartoum"
    print("Read-only catalog exposes both S3 objects and Redis keys")


if __name__ == "__main__":
    with TemporaryDirectory() as root:
        with running(root) as c:
            main(c)
        with running(root) as c:
            assert c.api("query", {"sql":"SELECT price FROM prices"})["rows"] == [[69]]
    print("PG and HTTP durable restart OK")
