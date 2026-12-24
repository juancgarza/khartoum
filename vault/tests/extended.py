"""Verify the v3 framing not exercised by psql or Psycopg 2."""
from struct import pack, unpack
from tempfile import TemporaryDirectory

from service import running


def i16(n):
    return pack("!H", n)


def i32(n):
    return pack("!i", n)


def msg(tag, content=b""):
    return tag + i32(len(content) + 4) + content


def data(value):
    return i32(-1) if value is None else i32(len(value)) + value


def z(value):
    return value.encode() + b"\0"


def read_until(f, tags):
    answer = []
    while True:
        tag, length = unpack("!ci", f.read(5))
        assert 4 <= length < 17000000
        content = f.read(length - 4)
        assert len(content) == length - 4
        if tag == b"E" and tag not in tags:
            raise AssertionError(content)
        answer.append((tag, content))
        if tag in tags:
            return answer


def startup(peer, database="vault"):
    stream = peer.makefile("rb")
    peer.sendall(msg(b"",i32(80877103)))
    assert stream.read(1) == b"N"
    body = i32(196608) + z("user")+z("local") + z("database")+z(database) + b"\0"
    for byte in msg(b"", body):
        peer.sendall(bytes([byte]))
    packets = read_until(stream, b"Z")
    assert packets[0] == (b"R", i32(0))
    assert packets[-1] == (b"Z", b"I")
    return stream


def prepare(name, sql, types=()):
    return msg(b"P", z(name) + z(sql) + i16(len(types)) + b"".join(map(i32, types)))


def bind(name, args, portal="", binary=1, result=1):
    body = z(portal)+z(name)+i16(1)+i16(binary)+i16(len(args))
    return msg(b"B", body + b"".join(map(data, args)) + i16(1)+i16(result))


def execute(name="", limit=0):
    return msg(b"E", z(name)+i32(limit))


def query(sql):
    return msg(b"Q",z(sql))


def scenario(c):
    sync = msg(b"S")
    flush = msg(b"H")
    with c.connect() as peer, startup(peer) as f:
        peer.sendall(query('CREATE TABLE x(id INTEGER PRIMARY KEY, amount REAL, value BLOB, label TEXT)'))
        assert read_until(f, b"Z")[-1][1] == b"I"
        sql = "INSERT INTO x VALUES ($1,$2,$3,$4)"
        peer.sendall(prepare("add", sql, [23,701,17,25])+msg(b"D",b"S"+z("add"))+sync)
        result = read_until(f,b"Z")
        assert b"".join(p[0] for p in result)==b"1tnZ",result
        assert result[1][1] == i16(4)+b"".join(i32(n) for n in [23,701,17,25])
        values = []
        for i in [-5,1,10,100,1000]:
            amt = pack("!d",i*0.25)
            blob = b"\0bin\xff"+str(i).encode()
            label = None if i==1 else b"col;"+str(i).encode()
            peer.sendall(bind("add",[i32(i),amt,blob,label])+execute())
            values.append(i16(4)+data(pack("!q",i))+data(amt)+data(blob)+data(label))
        peer.sendall(sync)
        done = read_until(f,b"Z")
        assert sum(tag==b"C" and body==z("INSERT 0 1") for tag, body in done)==5
        sql = "SELECT * FROM x WHERE id >= $1 ORDER BY id"
        peer.sendall(prepare("scan",sql,[23])+bind("scan",[i32(-5)],"page")+
                     msg(b"D",b"P"+z("page"))+execute("page",2)+flush)
        first = read_until(f,b"s")
        assert b"".join(tag for tag,_ in first)==b"12TDDs",first
        for result, group in ((first,values[:2]),):
            assert [body for tag,body in result if tag==b"D"]==group
        peer.sendall(execute("page",2)+flush)
        second = read_until(f,b"s")
        assert second==[(b"D",v) for v in values[2:4]]+[(b"s",b"")],second
        peer.sendall(execute("page",2)+msg(b"C",b"S"+z("scan"))+sync)
        last = read_until(f,b"Z")
        assert last==[(b"D",values[4]),(b"C",z("SELECT 5")),(b"3",b""),(b"Z",b"I")],last
        print("Typed binary bind and result frames, statement description, cursor resume and close OK")
        peer.sendall(query("BEGIN"))
        assert read_until(f,b"Z")[-1][1]==b"T"
        peer.sendall(prepare("rows","SELECT id FROM x ORDER BY id")+bind("rows",[],"outer",result=0)+execute("outer",1)+sync)
        assert read_until(f,b"Z")[-2:]==[(b"s",b""),(b"Z",b"T")]
        peer.sendall(query("SAVEPOINT cut"))
        assert read_until(f,b"Z")[0]==(b"C",z("SAVEPOINT"))
        peer.sendall(bind("rows",[],"inner",result=0)+execute("inner",1)+sync)
        assert read_until(f,b"Z")[-2:]==[(b"s",b""),(b"Z",b"T")]
        peer.sendall(query("ROLLBACK TO cut"))
        assert read_until(f,b"Z")[0]==(b"C",z("ROLLBACK"))
        peer.sendall(execute("inner")+sync)
        assert b"34000" in read_until(f,b"E")[-1][1]
        assert read_until(f,b"Z")==[(b"Z",b"E")]
        peer.sendall(query("ROLLBACK TO cut"))
        assert read_until(f,b"Z")[-1][1]==b"T"
        peer.sendall(execute("outer")+sync)
        outstanding=read_until(f,b"Z")
        assert [v for tag,v in outstanding if tag==b"D"]==[i16(1)+data(str(v).encode()) for v in [1,10,100,1000]]
        peer.sendall(query("COMMIT"))
        assert read_until(f,b"Z")[-1][1]==b"I"
        print("Savepoint rollback closed a nested portal, preserving the earlier cursor and its position")
        # A failure in the same Sync group rolls back earlier commands and
        # suppresses processing of follow-on messages until the Sync boundary.
        def insert(i):
            return bind("add",[i32(i),pack("!d",42),b"",None])+execute()
        peer.sendall(insert(2000)+insert(1)+insert(3000)+sync)
        read_until(f,b"E")
        assert read_until(f,b"Z")==[(b"Z",b"I")]
        assert c.api("query",{"sql":"SELECT COUNT(*) FROM x"})["rows"]==[[5]]
        peer.sendall(msg(b"B",b"\0bad")+flush+sync)
        assert read_until(f,b"E")[-1][0]==b"E"
        assert read_until(f,b"Z")==[(b"Z",b"I")]
        peer.sendall(query("COPY x FROM STDIN CSV"))
        assert read_until(f,b"G")[0][0]==b"G"
        peer.sendall(msg(b"d",b"2000,2,,lost\n")+msg(b"f",z("canceled")))
        assert b"57014" in read_until(f,b"E")[-1][1]
        assert read_until(f,b"Z")==[(b"Z",b"I")]
        peer.sendall(query("SELECT 1"))
        assert read_until(f,b"Z")[-1][1]==b"I"
        print("Failed extended groups and canceled COPY are atomic. Session recovers after Sync")
        peer.sendall(query("COPY x FROM STDIN CSV"))
        read_until(f,b"G")
        peer.sendall(msg(b"d",b"1010,1,,lost\n"))
    assert c.api("query",{"sql":"SELECT COUNT(*) FROM x"})["rows"]==[[5]]


with TemporaryDirectory() as root,running(root) as client:
    scenario(client)
