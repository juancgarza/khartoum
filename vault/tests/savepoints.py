"""Exercise the subtransaction stack through actual PostgreSQL clients."""
from contextlib import closing
import io
import time
from tempfile import TemporaryDirectory

from postgres import connect, rejected
from service import running


def savepoints(c):
    def stored():
        return c.api("query", {"sql": "SELECT id FROM seen ORDER BY id"})["rows"]

    with closing(connect(c)) as db:
        db.autocommit = True
        cur = db.cursor()
        cur.execute("CREATE TABLE seen(id INTEGER PRIMARY KEY)")
        with rejected("25P01"):
            cur.execute("SAVEPOINT a")
        with rejected("25P01"):
            cur.execute("ROLLBACK TO a")
        cur.execute("BEGIN; SAVEPOINT alpha; SAVEPOINT beta; RELEASE SAVEPOINT alpha")
        with rejected("3B001"):
            cur.execute("ROLLBACK TO beta")
        cur.execute("ROLLBACK")

        # A mark taken before acquiring a writer must not block another client.
        cur.execute("BEGIN WORK; SAVEPOINT First")
        c.api("execute", {"sql": "INSERT INTO seen VALUES (1)"})
        cur.execute("INSERT INTO seen VALUES(2)")
        assert stored() == [[1]]
        cur.execute("ROLLBACK WORK TO SAVEPOINT FIRST")
        assert cur.statusmessage == "ROLLBACK"
        c.api("execute", {"sql": "INSERT INTO seen VALUES (3)"})
        cur.execute("INSERT INTO seen VALUES(4); SAVEPOINT a; INSERT INTO seen VALUES(5)")
        cur.execute("ROLLBACK TO first; RELEASE first; COMMIT")
        assert stored() == [[1], [3]]
        print("Deferred savepoints leave the writer free before the first edit and after rollback")

        cur.execute("BEGIN; INSERT INTO seen VALUES(5); SAVEPOINT mark")
        cur.execute("INSERT INTO seen VALUES(6); SAVEPOINT mark; INSERT INTO seen VALUES(7)")
        cur.execute("ROLLBACK TO mark; INSERT INTO seen VALUES(8); ROLLBACK TO MARK")
        cur.execute("SELECT id FROM seen ORDER BY id")
        assert cur.fetchall() == [(1,), (3,), (5,), (6,)]
        cur.execute("RELEASE mark")
        assert cur.statusmessage == "RELEASE"
        cur.execute('SAVEPOINT "A"";name"; INSERT INTO seen VALUES(9)')
        with rejected("3B001"):
            cur.execute('ROLLBACK TO "a"";name"')
        with rejected("25P02"):
            cur.execute("SELECT 1")
        cur.execute('ROLLBACK TRANSACTION TO SAVEPOINT "A"";name"')
        cur.execute("ROLLBACK TO mark")
        with rejected("3B001"):
            cur.execute('RELEASE "A"";name"')
        cur.execute("ROLLBACK TO mark; RELEASE mark; COMMIT WORK")
        assert stored() == [[1], [3], [5]]
        print("Duplicate, quoted, repeated and shadowed identifiers preserve the intended boundary")

        cur.execute("BEGIN; INSERT INTO seen VALUES(7); SAVEPOINT good; INSERT INTO seen VALUES(8)")
        with rejected():
            cur.execute("INSERT INTO seen VALUES(8)")
        assert stored() == [[1], [3], [5]]
        c.api("execute", {"sql": "INSERT INTO seen VALUES (9)"}, 503)
        with rejected("25P02"):
            cur.execute("RELEASE good")
        cur.execute("ROLLBACK TO good")
        cur.execute("SELECT id FROM seen ORDER BY id")
        assert cur.fetchall() == [(1,), (3,), (5,), (7,)]
        with rejected():
            cur.copy_expert("COPY seen FROM STDIN CSV", io.StringIO("11\n12\n11\n"))
        cur.execute("ROLLBACK TO good; INSERT INTO seen VALUES(9); RELEASE good; COMMIT")
        assert stored() == [[1], [3], [5], [7], [9]]
        print("Duplicate key and partial COPY rolled back without exposing or dropping older uncommitted rows")

        cur.execute("BEGIN; SAVEPOINT outer_step; INSERT INTO seen VALUES(15); SAVEPOINT inner_step")
        cur.execute("INSERT INTO seen VALUES(16); RELEASE outer_step; COMMIT")
        assert stored()[-2:] == [[15], [16]]
        cur.execute("BEGIN; INSERT INTO seen VALUES(17); SAVEPOINT before_ddl")
        cur.execute("CREATE TABLE discarded(a int); INSERT INTO discarded VALUES(1)")
        cur.execute("ROLLBACK TO before_ddl; RELEASE before_ddl; COMMIT")
        assert stored()[-1] == [17]
        assert not c.api("query", {"sql": "SELECT name FROM sqlite_master WHERE name='discarded'"})["rows"]
        cur.execute("BEGIN; INSERT INTO seen VALUES(19); SAVEPOINT sp")
        with rejected():
            cur.execute("INSERT INTO seen VALUES(19)")
        cur.execute("COMMIT")
        assert cur.statusmessage == "ROLLBACK"
        assert stored()[-1] == [17]
        cur.execute("BEGIN; SAVEPOINT limits")
        for i in range(63):
            cur.execute("SAVEPOINT level%d" % i)
        with rejected("54000"):
            cur.execute("SAVEPOINT one_too_many")
        cur.execute("ROLLBACK TO limits; COMMIT")
        cur.execute("BEGIN; INSERT INTO seen VALUES(21); SAVEPOINT abandoned; INSERT INTO seen VALUES(22)")
    # A socket can disappear with a retained outer writer. Give its worker
    # time to process EOF and prove the whole transaction is gone.
    for attempt in range(50):
        try:
            c.api("execute", {"sql": "INSERT INTO seen VALUES (23)"})
            break
        except AssertionError:
            time.sleep(0.01)
    assert stored()[-2:] == [[17], [23]]
    print("DDL rollback, release to logical parent, nesting bound, failed commit and full disconnect rollback OK")

    with closing(connect(c,"catalog")) as db:
        cur=db.cursor()
        cur.execute("SAVEPOINT p")
        with rejected("25006"):
            cur.execute("DELETE FROM kv")
        cur.execute("ROLLBACK TO p")
        cur.execute("SELECT COUNT(*) FROM kv")
        assert cur.fetchone() == (0,)
        db.commit()

    try:
        import psycopg
    except ImportError:
        return
    with psycopg.connect(host=c.address[0], port=c.port, user="demo", dbname="vault", sslmode="disable") as db:
        with db.transaction():
            db.execute("INSERT INTO seen VALUES (%s)", (25,))
            try:
                with db.transaction():
                    db.execute("INSERT INTO seen VALUES (%s)", (26,))
                    db.execute("INSERT INTO seen VALUES (%s)", (25,))
            except psycopg.Error:
                pass
            else:
                raise AssertionError("expected unique constraint failure")
            db.execute("INSERT INTO seen VALUES (%s)", (27,))
    assert stored()[-3:] == [[23], [25], [27]]
    print("Psycopg 3 nested transaction contexts recovered through the extended protocol")


if __name__ == "__main__":
    with TemporaryDirectory() as folder, running(folder) as server:
        savepoints(server)
