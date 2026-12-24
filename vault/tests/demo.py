"""First-run sample fixtures and independent, durable launch profiles."""
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import os
import json
from service import BINARY, APP, running

with TemporaryDirectory() as tmp:
    root=Path(tmp)
    with running(tmp) as client:
        client.api("execute",{"sql":"CREATE TABLE mine (a)"})
        client.request("PUT","/my-key",b"keep")
    args=[BINARY,"6390","--app",APP,"--demo",APP.parent/"examples"]
    clean={k:v for k,v in os.environ.items() if not k.startswith("VAULT_")}
    original=subprocess.run(args,timeout=5,env=clean,cwd=tmp,capture_output=True)
    assert original.returncode!=0 and b"unused directory" in original.stderr, original
    assert not (root/"objects/.khartoum-sample").exists()
    with running(tmp) as client:
        assert client.request("GET","/my-key")[0]==b"keep"
        assert client.api("health")["demo"] is False
        assert client.api("query",{"sql":"SELECT name FROM sqlite_master WHERE type='table'"})["rows"]==[["mine"]]

with TemporaryDirectory() as tmp:
    root=Path(tmp)
    with running(tmp,demo=True) as client:
        assert client.api("health")["demo"] is True
        assert client.api("catalog",{"sql":"SELECT COUNT(*) FROM objects"})["rows"]==[[7]]
        assert client.request("GET","/stock:hay")[0]==b"32"
        client.request("PUT","/stock:hay",b"37")
        csv,headers=client.request("GET","/s3/horse-sheets/Expenses.csv",headers={"x-amz-checksum-mode":"ENABLED"})
        assert b"Total expenses,4325,4920,4280" in csv
        assert headers.get("x-amz-version-id") and headers.get("x-amz-checksum-sha256")
        original=client.request("GET","/s3/horse-sheets/Stable%20budget.khartoum")[0]
        assert len(json.loads(original)["queries"])==6
        client.request("PUT","/s3/horse-sheets/Expenses.csv",b"updated")
        assert client.api("query",{"sql":"SELECT COUNT(*) FROM stable_sales"})["rows"]==[[12]]
        client.api("execute",{"sql":"DELETE FROM stable_sales WHERE region='East'"})
    with running(tmp,demo=True) as client:
        assert client.request("GET","/stock:hay")[0]==b"37"
        assert client.request("GET","/s3/horse-sheets/Expenses.csv")[0]==b"updated"
        assert client.api("query",{"sql":"SELECT COUNT(*) FROM stable_sales"})["rows"]==[[9]]
        assert client.api("catalog",{"sql":"SELECT COUNT(*) FROM versions WHERE object_key='Expenses.csv'"})["rows"]==[[2]]
        assert client.api("catalog",{"sql":"SELECT COUNT(*) FROM stream_entries"})["rows"]==[[7]]
    backup=root/"copy"
    subprocess.run([BINARY,"--backup",backup],cwd=root,check=True,env=clean,timeout=12)
    with running(backup,demo=True) as client:
        assert client.request("GET","/stock:hay")[0]==b"37"
        assert client.request("GET","/s3/horse-sheets/Expenses.csv")[0]==b"updated"
    print("Sample refuses an unrelated database, survives restart and restores all three stores")
