"""Optional integration test with the real JavaScript PostgreSQL driver."""
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

from service import running

with TemporaryDirectory() as root, running(root) as c:
    script = Path(__file__).with_name("driver.cjs")
    subprocess.run(["node", str(script), str(c.port)], check=True, timeout=30)
