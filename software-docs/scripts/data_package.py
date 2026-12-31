"""Single-stream Package attachments. No activation, filesystem extraction or links."""

import csv
import re
from hashlib import sha256
from io import BytesIO, StringIO
from struct import pack, pack_into, unpack_from
from unicodedata import normalize

from baseline import require
from PIL import Image, ImageDraw


def validate(name, payload):
    require(
        re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]{0,23}\.(txt|csv)", name)
        and not re.fullmatch(r"(?i:con|prn|aux|nul|com\d|lpt\d)\..+", name),
        "附件名不支持",
    )
    require(0 < len(payload) <= 3072, "附件数据长度异常")
    text = payload.decode("utf-8")
    require(
        text.strip()
        and all(c.isprintable() or c in "\n\r" for c in text)
        and "\r" not in text.replace("\r\n", ""),
        "非普通文本",
    )
    if name.endswith(".csv"):
        try:
            rows = list(csv.reader(StringIO(text, newline=""), strict=True))
        except csv.Error as exc:
            raise ValueError("CSV 格式异常") from exc
        require(1 <= len(rows) <= 128 and 1 <= len(rows[0]) <= 32, "CSV 行列越界")
        for row in rows:
            require(len(row) == len(rows[0]), "CSV 列数不一致")
            for v in row:
                field = normalize("NFKC", v).strip()
                require(
                    not field.startswith(("=", "+", "-", "@"))
                    and not any(c in v for c in "\n\r;|"),
                    "CSV 非静态数据",
                )
    return text


def build(name, payload):
    validate(name, payload)
    filename = name.encode("ascii") + b"\0"
    record = (
        pack("<H", 2)
        + filename * 2
        + pack("<II", 0x30000, len(filename))
        + filename
        + pack("<I", len(payload))
        + payload
    )
    stream = pack("<I", len(record)) + record
    # FAT, directory, mini FAT, and the root mini stream in adjacent sectors.
    blocks = (len(stream) + 63) // 64
    sectors = (blocks + 7) // 8
    buf = bytearray(2048 + sectors * 512)
    buf[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    pack_into("<5H", buf, 24, 62, 3, 65534, 9, 6)
    free = 0xFFFFFFFF
    end = free - 1
    pack_into("<9I", buf, 44, 1, 1, 0, 4096, 2, 1, end, 0, 0)
    buf[80:1024] = b"\xff" * 944
    pack_into(
        f"<{sectors + 3}I", buf, 512, free - 2, end, end, *range(4, sectors + 3), end
    )
    buf[1536:2048] = b"\xff" * 512
    pack_into(f"<{blocks}I", buf, 1536, *range(1, blocks), end)
    for i, label in enumerate(("Root Entry", "\x01Ole10Native", "", "")):
        pos = 1024 + 128 * i
        pack_into("<III", buf, pos + 68, free, free, free if i else 1)
        if label:
            raw = label.encode("utf-16-le")
            buf[pos : pos + len(raw)] = raw
            pack_into("<HBB", buf, pos + 64, len(raw) + 2, 2 if i else 5, i)
            pack_into(
                "<II", buf, pos + 116, 0 if i else 3, len(stream) if i else blocks * 64
            )
    buf[1104:1120] = bytes.fromhex("0c00030000000000c000000000000046")
    buf[2048 : 2048 + len(stream)] = stream
    return bytes(buf)


def reconstruct(blob):
    # Only read bounded fields at known offsets. Rebuilding validates all other bytes.
    require(2560 <= len(blob) <= 5632 and len(blob) % 512 == 0, "Package 容器长度异常")
    end = blob.find(b"\0", 2054, 2083)
    require(end > 2054, "Package 名称缺失")
    name = blob[2054:end].decode("ascii")
    offset = 2054 + 3 * (len(name) + 1) + 8
    length = unpack_from("<I", blob, offset)[0]
    payload = blob[offset + 4 : offset + 4 + length]
    clean = build(name, payload)
    require(blob == clean, "Package 目录、数据、路径或填充异常")
    return clean, name, payload


def preview(name, payload):
    validate(name, payload)
    image = Image.new(
        "RGB", (240, 57), "#155462" if name.endswith(".csv") else "#29517D"
    )
    draw = ImageDraw.Draw(image)
    draw.text((9, 4), name, font_size=16, fill="white")
    draw.text(
        (9, 29),
        f"{len(payload)} B   {sha256(payload).hexdigest()[:10]}",
        font_size=15,
        fill="white",
    )
    out = BytesIO()
    image.save(out, "PNG")
    return out.getvalue()
