"""Compatibility entry point for the existing design and build commands."""
from pathlib import Path
from subprocess import run

run(["node", "pack.cjs"], cwd=Path(__file__).resolve().parent, check=True)
