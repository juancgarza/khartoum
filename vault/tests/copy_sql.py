"""Use libpq through Psycopg and psql for PostgreSQL COPY interoperability."""
from contextlib import closing
import io
import shutil
import subprocess
from tempfile import TemporaryDirectory

from postgres import connect, rejected, running


def copy_tests(client):
    with closing(connect(client)) as db:
        db.autocommit = True
        cur = db.cursor()
        cur.execute('CREATE TABLE "barn data"(id INTEGER PRIMARY KEY, "name" TEXT, price REAL, note TEXT, payload BLOB)')
        text = ('id,name,price,note,payload\r\n'
                '1,"Dark, Star",42.5,"one\r\ntwo ""fields""",\\x00ff\r\n'
                '2,Khartoum,35,"",\\x\r\n'
                '3,Málaga,25,,\r\n'
                '4,Río 🐴,-80.75,"  ",\\x1234')
        copy = 'COPY "barn data" FROM STDIN WITH (FORMAT CSV, HEADER TRUE)'
        cur.copy_expert(copy, io.BytesIO(text.encode()), size=1)
        assert cur.rowcount == 4
        cur.execute('SELECT * FROM "barn data" ORDER BY id')
        data = cur.fetchall()
        assert data[0][:4] == (1,"Dark, Star",42.5,'one\r\ntwo "fields"') and bytes(data[0][4]) == b'\0\xff'
        assert data[1][:4] == (2,'Khartoum',35,'') and bytes(data[1][4]) == b''
        assert data[2] == (3,'Málaga',25,None,None)
        assert data[3][:4] == (4,'Río 🐴',-80.75,'  ') and bytes(data[3][4]) == b'\x12\x34'
        out = io.BytesIO()
        cur.copy_expert('COPY (SELECT id,name,note FROM "barn data" ORDER BY id) TO STDOUT WITH CSV HEADER',out)
        assert out.getvalue().decode() == 'id,name,note\n1,"Dark, Star","one\r\ntwo ""fields"""\n2,Khartoum,""\n3,Málaga,\n4,Río 🐴,  \n',out.getvalue()
        print("One-byte packets, CSV headers, Unicode, quoted multiline data, empty vs NULL, blobs and COPY query output OK")
        for content in ('5,new,50,ok,\\x00\n6,"truncated', '5,only,two\n', '5,a,4,one,\n5,b,1,duplicate,\n', '5,name,NaN,x,'):
            with rejected():
                cur.copy_expert('COPY "barn data" FROM STDIN CSV',io.StringIO(content))
            cur.execute('SELECT count(*) FROM "barn data"')
            assert cur.fetchone() == (4,)
        cur.copy_expert('COPY "barn data" (note,name,id) FROM STDIN WITH (FORMAT csv, DELIMITER \';\', NULL \'na\')',io.StringIO('na;Norse;5\n"na";South;6\n'))
        cur.execute('SELECT id,note FROM "barn data" WHERE id>4 ORDER BY id')
        assert cur.fetchall() == [(5,None),(6,'na')]
        with rejected():
            cur.copy_expert('COPY "barn data" (no_such_column) FROM STDIN',io.StringIO('bad\n'))
        db.autocommit = False
        cur.copy_expert('COPY "barn data" (id,name) FROM STDIN',io.StringIO('7\tWinner\n'))
        db.rollback()
        db.autocommit = True
        cur.execute('SELECT count(*) FROM "barn data"')
        assert cur.fetchone() == (6,)
        print("Column projection, explicit rollback and atomic rejection of malformed CSV or conflicting records OK")
        cur.execute('CREATE TABLE labels(id INTEGER PRIMARY KEY,tag TEXT)')
        records = b'1\tline\\n1\\t\\x41\\101\n2\t\\N\n3\t\\\\N\n4\t\n'
        cur.copy_from(io.BytesIO(records),'labels',size=3)
        output = io.BytesIO()
        cur.copy_to(output,'labels')
        assert output.getvalue() == b'1\tline\\n1\\tAA\n2\t\\N\n3\t\\\\N\n4\t\n',output.getvalue()
        print("Psycopg COPY text escape round trip OK")
    if shutil.which("psql"):
        url = f"postgresql://local@127.0.0.1:{client.port}/vault"
        cmd = ["psql","-X","-w","-q","-v","ON_ERROR_STOP=1","-d",url]
        text = b'id,tag\n5,hello\n6,"quoted, value"\n'
        subprocess.run(cmd+["-c",r"\copy labels from stdin csv header"],input=text,check=True,timeout=6)
        result = subprocess.run(cmd+["-c",r"\copy (select * from labels where id>=5 order by id) to stdout csv header"],stdout=subprocess.PIPE,check=True,timeout=6)
        assert result.stdout == text,result
        print(r"psql \copy import and export OK")


with TemporaryDirectory() as root, running(root) as client:
    copy_tests(client)
