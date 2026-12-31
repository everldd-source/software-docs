"""QL01 virtual scale and offline box register, V1.0."""

import argparse
import re
import sqlite3
import sys
from contextlib import closing
from pathlib import Path

IMAGE = Path(__file__).with_name("scale.hex")


def sample(raw, image, trace):
    try:
        rom = bytes.fromhex(image.read_text(encoding="ascii"))
    except (OSError, ValueError):
        return "ROM"
    if len(rom) != 5 or rom[:2] != b"\x10\x20" or rom[4] != 0x30:
        return "ROM"
    limit = int.from_bytes(rom[2:4], "big")
    if not 1 <= limit <= 5000:
        return "ROM"
    if not re.fullmatch("[0-9]{1,4}", raw):
        return "RANGE"
    grams = int(raw)
    trace(f"00 READ {raw} -> {grams}")
    valid = 1 <= grams <= limit
    trace(f"01 LIMIT {grams} {limit} -> {int(valid)}")
    if not valid:
        return "RANGE"
    frame = f"57{grams:04X}"
    trace(f"04 EMIT {grams} -> {frame}")
    return frame


def decode(frame):
    if re.fullmatch("57[0-9A-F]{4}", frame):
        grams = int.from_bytes(bytes.fromhex(frame[2:]), "big")
        if 1 <= grams <= 5000:
            return grams
    return None


def register(box, frame):
    if not re.fullmatch("B[0-9]{4}", box):
        return "BOX"
    grams = decode(frame) if frame is not None else None
    if frame is not None and grams is None:
        return "FRAME"
    with closing(sqlite3.connect("boxes.db")) as db, db:
        db.execute(
            "CREATE TABLE IF NOT EXISTS boxes("
            "box TEXT PRIMARY KEY NOT NULL, "
            "grams INTEGER NOT NULL CHECK(grams BETWEEN 1 AND 5000))"
        )
        if frame is None:
            row = db.execute("SELECT grams FROM boxes WHERE box=?", (box,)).fetchone()
            return f"{box} {row[0]}" if row else "MISS"
        try:
            db.execute("INSERT INTO boxes VALUES (?,?)", (box, grams))
        except sqlite3.IntegrityError:
            return "DUP"
        return "OK"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    scale = sub.add_parser("sample")
    scale.add_argument("grams")
    scale.add_argument("--rom", type=Path, default=IMAGE)
    scale.add_argument("--trace", action="store_true")
    add = sub.add_parser("add")
    add.add_argument("box")
    add.add_argument("frame")
    sub.add_parser("find").add_argument("box")
    args = parser.parse_args()
    if args.cmd == "sample":

        def trace(line):
            if args.trace:
                print(line, file=sys.stderr)

        result = sample(args.grams, args.rom, trace)
    else:
        try:
            result = register(args.box, getattr(args, "frame", None))
        except sqlite3.Error:
            result = "DB"
    print(result)
    return int(result in {"ROM", "RANGE", "BOX", "FRAME", "DUP", "MISS", "DB"})


if __name__ == "__main__":
    sys.exit(main())
