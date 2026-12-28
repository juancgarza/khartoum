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
        screen(b">H2\r", b"H2")
        screen(b"=SEQUENCE(2,2,100)\r", b"103")
        screen(b">I3\r", b"I3  Spill from H2")
        screen(b"/B", b"Change the source of the spill with /E.")
        screen(b"7", b"Change the source of the spill with /E.")
        screen(b"/E", b"EDIT> =SEQUENCE(2,2,100)")
        screen(b"\x1b", b"H2  =SEQUENCE(2,2,100)")
        saved = screen(b"/S", b"Saved")
        assert b"103" in saved and b"103" not in (folder / filename).read_bytes()
        assert subprocess.check_output([SHEET/"khartoum", filename, "--get", "I3"],
                                       cwd=folder, timeout=5).strip() == b"103"
        assert b"103" not in screen(b"/U", b"Undone")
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


# The same macro runs from the browser on the Weekend example.
def check_sales():
    args = [SHEET/"khartoum", SHEET/"ticket-sales.tsv", "--macro", SHEET/"ticket-sales.khm"]
    for edits, expected in [([], 2540), (["B6=130"], 2560)]:
        for query in [["--get", "E8"], ["--eval", "SUM(Sales[Total])"]]:
            value = subprocess.check_output([*args, *query, *edits], timeout=10)
            assert value.strip() == str(expected).encode(), (edits, query, value)
    print("Sales table, calculated columns, structured references and totals passed")


def check_nesting():
    for prefix in ("(", "ABS(", "IF(TRUE,", "SUM(", "LET(x,1,"):
        for depth, wanted in ((64, b"2"), (150, b"#DEPTH!")):
            expression = prefix * depth + "2" + ")" * depth
            result = subprocess.check_output([SHEET/"khartoum", "--eval", expression], timeout=10)
            assert result.strip() == wanted, (prefix, depth, result)
    print("Nested terminal formula results and depth limits passed")


def check_spills():
    def run(*args, source=b""):
        return subprocess.check_output([SHEET/"khartoum", *args], input=source, timeout=10)

    row = b"=D3*10\t=SUM(C1#)\t=SEQUENCE(3,2)\n"
    assert run("-", source=row) == b"60\t21\t1\t2\n\t\t3\t4\n\t\t5\t6\n"
    assert run("-", "--get", "D3", source=row) == b"6\n"
    assert run("-", "--source", source=row) == row
    assert run("-", "--get", "C1", "C2=occupied", source=row) == b"#SPILL!\n"
    assert run("--eval", "=SEQUENCE(3,2)", "--csv") == b"1,2\n3,4\n5,6\n"
    assert run("--eval", 'HSTACK({"a,b",#DIV/0!},"x""y")', "--csv") == b'"a,b",#DIV/0!,"x""y"\n'
    assert run("--eval", 'VSTACK(#NAME?,1)') == b"#NAME?\n"
    assert run("--eval", "SORT(UNIQUE(A1:A3))", "A1=5", "A2=2", "A3=5") == b"2\n5\n"
    print("Dynamic arrays, forward references, spill blockers, CSV and source-only exports passed")


check_sales()
check_nesting()
check_spills()
with tempfile.TemporaryDirectory() as name:
    folder = Path(name)
    shutil.copyfile(SHEET/"forecast.khm", folder/"forecast.khm")
    for path in ("budget.tsv", "budget.csv"):
        text = (SHEET/"stable.tsv").read_text()
        (folder/path).write_text(text.replace("\t", ",") if path.endswith(".csv") else text)
        exercise(folder, path)
    print("Terminal navigation, editing, undo, macro, save, reopen and TTY restoration passed for CSV and TSV")
