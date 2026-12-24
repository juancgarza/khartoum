"""Optional high-level AWS CLI smoke checks against a disposable local Vault."""
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit

from service import running

ACCESS = "local-cli"
SECRET = "test-key-only-in-disposable-store"

with TemporaryDirectory() as temp, running(temp, VAULT_ACCESS_KEY=ACCESS, VAULT_SECRET_KEY=SECRET) as client:
    env = {k: v for k,v in os.environ.items() if not k.startswith("AWS_")}
    env.update(AWS_ACCESS_KEY_ID=ACCESS, AWS_SECRET_ACCESS_KEY=SECRET, AWS_DEFAULT_REGION="us-east-1",
               AWS_EC2_METADATA_DISABLED="true", AWS_MAX_ATTEMPTS="1",
               AWS_SHARED_CREDENTIALS_FILE=os.devnull, AWS_CONFIG_FILE=os.devnull)
    root = Path(temp)
    config=root/"aws-config"
    config.write_text("[default]\ns3 =\n    signature_version = s3v4\n    addressing_style = path\n")
    env["AWS_CONFIG_FILE"]=str(config)
    def aws(*args, stdin=None):
        cmd = [sys.executable,"-m","awscli","--endpoint-url",client.url+"/s3","s3",*args]
        return subprocess.run(cmd,env=env,cwd=temp,input=stdin,check=True,timeout=45,stdout=subprocess.PIPE).stdout
    bucket="s3://cli-barn"
    assert b"cli-barn" in aws("mb",bucket)
    data=root/"from"
    (data/"races").mkdir(parents=True)
    (data/"races"/"a + b.csv").write_bytes("Horse,Cost\nEclipse,42\n".encode())
    (data/"Tack & gear.bin").write_bytes(bytes(range(256))*35000)
    (data/"list.txt").write_text("1\n2\n")
    aws("sync",str(data),bucket,"--only-show-errors")
    listing=aws("ls",bucket+"/","--recursive")
    assert b"Tack & gear.bin" in listing and b"races/a + b.csv" in listing,listing
    assert aws("cp",bucket+"/list.txt","-")==b"1\n2\n"
    target=root/"restored"
    aws("sync",bucket,str(target),"--only-show-errors")
    for path in data.rglob("*"):
        if path.is_file():
            assert (target/path.relative_to(data)).read_bytes()==path.read_bytes()
    aws("cp",bucket+"/list.txt",bucket+"/races/list.copy","--only-show-errors")
    assert aws("cp",bucket+"/races/list.copy","-")==b"1\n2\n"
    stdin_key=bucket+"/races/stream + data.csv"
    raw=b"rider,points\nAva,47\nTheo,31\n"
    aws("cp","-",stdin_key,"--only-show-errors",stdin=raw)
    assert aws("cp",stdin_key,"-")==raw
    url=urlsplit(aws("presign",stdin_key,"--expires-in","60").decode().strip())
    assert url.netloc==urlsplit(client.url).netloc and "X-Amz-Expires=60" in url.query
    assert client.request("GET",url.path+"?"+url.query)[0]==raw
    aws("rm",bucket,"--recursive","--only-show-errors")
    aws("rb",bucket)
    print("AWS CLI mb, sync both ways, multipart, ls, server-side cp, stdin/out, presign, rm and rb OK")
