"""Exercise the release binary with an isolated store and loopback port."""
from contextlib import contextmanager
from http.client import HTTPConnection
from pathlib import Path
import os
import socket
import subprocess
import tempfile
import time
import shutil

here = Path(__file__).resolve().parent
image = (here.parent / "dusk" / "aurora.png").read_bytes()
with socket.socket() as probe:
    probe.bind(("127.0.0.1", 0))
    addr = probe.getsockname()

@contextmanager
def server(root):
    proc = subprocess.Popen([os.environ.get("VAULT_BIN", here / "vault"), str(addr[1])], cwd=root)
    try:
        for _ in range(100):
            if proc.poll() is not None:
                raise RuntimeError("server exited")
            try:
                with socket.create_connection(addr, timeout=1):
                    break
            except ConnectionRefusedError:
                time.sleep(.02)
        yield
    finally:
        proc.kill()
        proc.wait()

def http(method, path, status, body=None):
    conn = HTTPConnection(*addr, timeout=4)
    try:
        conn.request(method, path, body)
        resp = conn.getresponse()
        assert resp.status == status, (method, path, resp.status)
        return resp.read()
    finally:
        conn.close()

def frame(*args):
    return b'*%d\r\n' % len(args) + b''.join(
        b'$%d\r\n' % len(x) + x + b'\r\n' for x in args)

def exchange(data, expected):
    with socket.create_connection(addr, timeout=4) as sock:
        sock.sendall(data[:5])
        sock.sendall(data[5:])
        sock.shutdown(socket.SHUT_WR)
        actual = sock.makefile("rb").read()
        assert actual == expected, (actual[:80], expected[:80])

with tempfile.TemporaryDirectory() as root:
    with server(root):
        http("PUT", "/art/aurora.png", 200, image)
        exchange(frame(b"GET", b"art/aurora.png"), b"$%d\r\n" % len(image) + image + b"\r\n")
        data = bytes(range(256)) * 4096
        exchange(frame(b"set", b"blob", data), b"+OK\r\n")
        assert http("GET", "/blob", 200) == data
        exchange(frame(b"INCR", b"views") * 100, b"".join(b":%d\r\n" % i for i in range(1,101)))
        exchange(frame(b"DBSIZE"), b":3\r\n")
        if shutil.which("redis-cli"):
            def cli(*args):
                return subprocess.check_output(["redis-cli", "-p", str(addr[1]), *args], timeout=4)
            assert cli("ping") == b"PONG\n"
            assert cli("get", "views") == b"100\n"
            print("redis-cli PING and GET passed")
        http("PUT", "/empty", 200, b"")
        exchange(frame(b"GET", b"empty"), b"$0\r\n\r\n")
        http("PUT", "/../safe", 200, b"ok")
        assert not (Path(root) / "safe").exists()
        http("PUT", "/bad%key", 400, b"x")
        exchange(frame(b"INCR", b"blob"), b"-ERR invalid integer or overflow\r\n")
        assert http("GET", "/blob", 200) == data
    with server(root):
        assert http("GET", "/art/aurora.png", 200) == image
        assert http("GET", "/views", 200) == b"100"
        assert b"art/aurora.png" in http("GET", "/", 200).splitlines()
        exchange(frame(b"DEL", b"blob") + frame(b"EXISTS", b"blob"), b":1\r\n:0\r\n")
        http("GET", "/blob", 404)
        http("DELETE", "/views", 204)
        exchange(frame(b"GET", b"views"), b"$-1\r\n")
print("Binary HTTP/RESP, counters, deletion and process restart passed")
