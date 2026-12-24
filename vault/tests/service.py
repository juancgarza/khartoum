"""Spin up a disposable Vault on loopback without touching a developer store."""
from contextlib import contextmanager
from http.client import HTTPConnection
import json
import os
from pathlib import Path
import socket
from subprocess import Popen
import time

ROOT = Path(__file__).resolve().parents[1]
BINARY = Path(os.environ.get("VAULT_BIN", ROOT / "vault")).resolve()
APP = ROOT.parent / "khartoum" / "Khartoum.html"


def frame(*args):
    parts = [x if isinstance(x, bytes) else str(x).encode() for x in args]
    return b"*%d\r\n" % len(parts) + b"".join(
        b"$%d\r\n" % len(x) + x + b"\r\n" for x in parts
    )


class Client:
    def __init__(self, address):
        self.address = address
        self.port = address[1]
        self.url = f"http://127.0.0.1:{self.port}"

    def request(self, method, path, body=None, status=200, headers=None):
        conn = HTTPConnection(*self.address, timeout=10)
        try:
            conn.request(method, path, body, headers or {})
            response = conn.getresponse()
            data = response.read()
            assert response.status == status, (
                path, response.status, data[:500], "expected", status
            )
            return data, response.headers
        finally:
            conn.close()

    def api(self, name, payload=None, status=200):
        body = json.dumps(payload).encode() if payload is not None else None
        raw, _ = self.request(
            "POST" if payload is not None else "GET", "/_vault/" + name,
            body, status, {"Content-Type": "application/json"}
        )
        return json.loads(raw)

    def connect(self):
        return socket.create_connection(self.address, timeout=5)


@contextmanager
def running(root, *, demo=False, **settings):
    with socket.socket() as probe:
        probe.bind(("127.0.0.1", 0))
        client = Client(probe.getsockname())
    env = {k: v for k, v in os.environ.items() if not k.startswith("VAULT_")}
    args = [BINARY, str(client.port), "--app", APP]
    if demo:
        args += ["--demo", APP.parent / "examples"]
    proc = Popen(args, cwd=root, env=env | settings)
    try:
        for _ in range(250):
            if proc.poll() is not None:
                raise RuntimeError(f"server exited with {proc.returncode}")
            try:
                assert client.api("health")["service"] == "Vault"
                break
            except ConnectionRefusedError:
                time.sleep(.02)
        else:
            raise RuntimeError("Vault did not start")
        yield client
    finally:
        proc.kill()
        proc.wait()
