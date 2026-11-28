#!/usr/bin/env python3
"""Compile playbooks/playbooks.yaml to playbooks/playbooks.json (FortiSOAR import envelope).

Uses the fsrpb CLI on the reference catalog copy in .cache/ (warm it from the
lab box with: fsrpb warmup --db .cache/fsr_reference.db --label <alias>, with
PYFSR_INSTANCE=<alias>). Validates first; refuses to write the JSON on any error.

Usage: python3 playbooks/build.py [--db PATH]
"""
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
YAML = ROOT / "playbooks" / "playbooks.yaml"
JSON = ROOT / "playbooks" / "playbooks.json"
DEFAULT_DB = ROOT / ".cache" / "fsr_reference.db"


def fsrpb():
    exe = shutil.which("fsrpb")
    if not exe:
        sys.exit("fsrpb not on PATH (install fsr-playbook-framework into a venv and put it on PATH)")
    return exe


def main(argv):
    db = Path(argv[argv.index("--db") + 1]) if "--db" in argv else DEFAULT_DB
    if not db.exists():
        sys.exit("catalog copy missing: {0}\nwarm it: PYFSR_INSTANCE=<alias> fsrpb warmup --db {0} --label <alias>".format(db))
    base = [fsrpb(), "--db", str(db)]
    check = subprocess.run(base + ["validate", str(YAML)], capture_output=True, text=True)
    if check.returncode != 0 or "error" in check.stdout.lower():
        sys.stderr.write(check.stdout + check.stderr)
        sys.exit("validate failed; playbooks.json not written")
    subprocess.run(base + ["compile", str(YAML), "-o", str(JSON)], check=True)
    print("wrote", JSON)


if __name__ == "__main__":
    main(sys.argv[1:])
