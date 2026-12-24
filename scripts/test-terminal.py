#!/usr/bin/env python3
"""Exercise the actual Unix terminal UI on a disposable copy of the budget."""
import fcntl
import os
from pathlib import Path
import pty
import select
import shutil
import struct
import subprocess
import tempfile
import termios
import time

SHEET = Path(__file__).resolve().parents[1] / "khartoum"


def control_terminal():
    os.setsid()
    fcntl.ioctl(0, termios.TIOCSCTTY, 0)


def exercise(folder, filename):
    master, slave = pty.openpty()
    fcntl.ioctl(slave, termios.TIOCSWINSZ, struct.pack("HHHH", 22, 118, 0, 0))
    before = termios.tcgetattr(slave)
    child = subprocess.Popen([SHEET / "khartoum", "--edit", filename], cwd=folder,
                             stdin=slave, stdout=slave, stderr=slave, preexec_fn=control_terminal)
    try:
        def screen(keys=b"", expected=b""):
            if keys:
                os.write(master, keys)
            deadline = time.monotonic() + 5
            data = bytearray()
            while b"Esc cancels" not in data:
                left = deadline - time.monotonic()
                if left <= 0 or not select.select([master], [], [], left)[0]:
                    raise TimeoutError(data[:250])
                data.extend(os.read(master, 32768))
            assert expected in data, (keys, expected, data[:400])
            return data

        screen(expected=b"15060")
        screen(b">B2\r", b"B2  30")
        screen(b"40\r", b"16800")
        screen(b"/U", b"15060")
        screen(b"/Mforecast.khm\r", b"Macro applied")
        screen(b">E5\r", b"E5  =SUM(E2:E4)")
        screen(b"\x1b[C", b"F5")
        screen(b"/Q", b"Discard changes?")
        screen(b"N", b"16800")
        screen(b"/S", b"Saved")
        os.write(master, b"/Q")
        assert child.wait(5) == 0
        assert before == termios.tcgetattr(slave)
        assert b"=SUM(E2:E4)" in (folder / filename).read_bytes()
        value = subprocess.check_output([SHEET/"khartoum", filename, "--get", "E5"],
                                        cwd=folder, timeout=5)
        assert value.strip() == b"16800", value
    finally:
        if child.poll() is None:
            child.kill()
            child.wait()
        os.close(slave)
        os.close(master)


with tempfile.TemporaryDirectory() as name:
    folder = Path(name)
    shutil.copyfile(SHEET/"forecast.khm", folder/"forecast.khm")
    for path in ("budget.tsv", "budget.csv"):
        text = (SHEET/"stable.tsv").read_text()
        (folder/path).write_text(text.replace("\t", ",") if path.endswith(".csv") else text)
        exercise(folder, path)
    print("Terminal navigation, editing, undo, macro, save, reopen and TTY restoration passed for CSV and TSV")
