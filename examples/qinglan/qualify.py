"""Run the QL task in a fresh work directory and emit raw JSON evidence."""

import hashlib
import json
import platform
import sqlite3
import subprocess
import sys
import tempfile
import time
from contextlib import closing
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
# A single ordered campaign. The oracle uses literal inputs and expected outputs.
CASES = [
    [
        ("sample 1 --trace", "570001"),
        ("sample 5000 --trace", "571388"),
        ("sample 0 --trace", "RANGE"),
        ("sample 5001 --trace", "RANGE"),
        ("sample 1250 --trace", "5704E2"),
        ("sample 1250 --trace --rom low.hex", "RANGE"),
        ("sample 1 --trace --rom bad.hex", "ROM"),
    ],
    [
        ("add B0007 5704e2", "FRAME"),
        ("add B0007 5704", "FRAME"),
        ("add B0007 5604E2", "FRAME"),
        ("add B0007 570000", "FRAME"),
        ("add B0007 571389", "FRAME"),
    ],
    [("add b0007 5704E2", "BOX"), ("add B0007 5704E2", "OK")],
    [("add B0007 570001", "DUP")],
    [("find B0007", "B0007 1250"), ("find B0008", "MISS")],
]
VARIANTS = {"low.hex": "10 20 03 E8 30", "bad.hex": "10 20 13 88 FF"}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def now():
    return datetime.now().astimezone().isoformat(timespec="milliseconds")


def records(folder):
    if not (folder / "boxes.db").exists():
        return []
    with closing(
        sqlite3.connect((folder / "boxes.db").as_uri() + "?mode=ro", uri=True)
    ) as db:
        return [
            list(row) for row in db.execute("SELECT box,grams FROM boxes ORDER BY box")
        ]


def run(folder):
    for name, data in VARIANTS.items():
        (folder / name).write_text(data, encoding="ascii")
    baseline = {
        name: sha(ROOT / name)
        for name in ("ql.py", "scale.hex", "qualify.py", "contract.md")
    }
    baseline.update({k: sha(folder / k) for k in VARIANTS})
    log = {
        "version": "V1.0",
        "baseline": baseline,
        "rom": (ROOT / "scale.hex").read_text().strip(),
        "variants": VARIANTS,
        "platform": platform.platform(),
        "python": platform.python_version(),
        "sqlite": sqlite3.sqlite_version,
        "start": now(),
        "steps": [],
    }
    expected_db = []
    for n, group in enumerate(CASES, 1):
        for seq, (command, expect) in enumerate(group, 1):
            before = records(folder)
            stamp = now()
            start = time.perf_counter()
            proc = subprocess.run(
                [sys.executable, "-B", str(ROOT / "ql.py"), *command.split()],
                cwd=folder,
                text=True,
                capture_output=True,
                timeout=10,
                check=False,
            )
            ms = round((time.perf_counter() - start) * 1000, 2)
            after = records(folder)
            if expect == "OK":
                expected_db = [["B0007", 1250]]
            rc = (
                0 if expect in ("570001", "571388", "5704E2", "OK", "B0007 1250") else 1
            )
            passed = (
                proc.stdout == expect + "\n"
                and proc.returncode == rc
                and after == expected_db
                and (expect == "OK" or before == after)
            )
            log["steps"].append(
                {
                    "case": f"TC{n:02}",
                    "step": seq,
                    "command": command,
                    "expect": expect,
                    "rc": proc.returncode,
                    "stdout": proc.stdout,
                    "stderr": proc.stderr,
                    "before": before,
                    "after": after,
                    "stamp": stamp,
                    "ms": ms,
                    "passed": passed,
                }
            )
    log["end"] = now()
    log["db_bytes"] = (folder / "boxes.db").stat().st_size
    log["unchanged"] = all(
        sha((folder if name in VARIANTS else ROOT) / name) == value
        for name, value in baseline.items()
    )
    return log


if __name__ == "__main__":
    with tempfile.TemporaryDirectory(dir=Path.cwd()) as work:
        evidence = run(Path(work))
        print(json.dumps(evidence, indent=2))
        sys.exit(
            int(
                not evidence["unchanged"]
                or not all(s["passed"] for s in evidence["steps"])
            )
        )
