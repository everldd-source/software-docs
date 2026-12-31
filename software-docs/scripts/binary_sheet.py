"""Two exact layouts of one bounded text-only BIFF8 sheet. No OLE activation."""

from io import BytesIO
from struct import pack_into, unpack_from

from baseline import require

OLE_TYPE = "application/vnd.openxmlformats-officedocument.oleObject"


def build(rows):
    import xlwt

    book = xlwt.Workbook()
    sheet = book.add_sheet("登记")
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            sheet.write(i, j, v)
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def office_layout(clean):
    # One FAT sector, one directory sector, then eight Workbook sectors.
    require(len(clean) == 5632, "工作簿超出单流限制")
    buf = bytearray(1536)
    buf[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    pack_into("<5H", buf, 24, 62, 3, 65534, 9, 6)
    free = 0xFFFFFFFF
    end = free - 1
    pack_into("<9I", buf, 44, 1, 1, 0, 4096, end, 0, end, 0, 0)
    buf[80:1024] = b"\xff" * 944
    pack_into("<10I", buf, 512, free - 2, end, *range(3, 10), end)
    for index, name in enumerate(("Root Entry", "Workbook", "", "")):
        offset = 1024 + index * 128
        pack_into("<III", buf, offset + 68, free, free, 1 if not index else free)
        if name:
            raw = name.encode("utf-16-le")
            buf[offset : offset + len(raw)] = raw
            pack_into("<HBB", buf, offset + 64, len(raw) + 2, 2 if index else 5, index)
            pack_into(
                "<II", buf, offset + 116, 2 if index else end, 4096 if index else 0
            )
    return bytes(buf) + clean[512:4608]


def strings(record):
    require(len(record) >= 8, "字符串表截断")
    total, count = unpack_from("<II", record)
    require(1 <= count <= total <= 128, "字符串计数异常")
    pos = 8
    values = []
    for _ in range(count):
        require(pos + 3 <= len(record), "字符串缺失")
        size, wide = unpack_from("<HB", record, pos)
        pos += 3
        require(0 < size <= 128 and wide in (0, 1), "字符串类型或长度不支持")
        end = pos + size * (wide + 1)
        require(end <= len(record), "字符串越界")
        value = record[pos:end].decode("utf-16-le" if wide else "latin-1")
        require(
            value.isprintable() and not value.lstrip().startswith(("=", "+", "-", "@")),
            "非普通文本值",
        )
        values.append(value)
        pos = end
    require(pos == len(record), "多余字符串数据")
    return values, total


def reconstruct(blob):
    # Never follow sector links or open a foreign workbook. Inspect at most 4 KiB.
    require(len(blob) == 5632, "仅支持小型单表二进制工作簿")
    is_office = blob[512:516] == b"\xfd\xff\xff\xff"
    stream = blob[1536:] if is_office else blob[512:4608]
    pos = 0
    values = []
    cells = {}
    total = 0
    while pos + 4 <= len(stream):
        kind, n = unpack_from("<HH", stream, pos)
        if not kind:
            break
        pos += 4
        require(pos + n <= len(stream), "工作簿记录越界")
        if kind == 0xFC:
            require(not values, "重复字符串表")
            values, total = strings(stream[pos : pos + n])
        elif kind == 0xFD:
            require(n == 10, "单元格截断")
            row, col, _, idx = unpack_from("<HHHI", stream, pos)
            require(
                row < 64 and col < 16 and idx < len(values) and (row, col) not in cells,
                "单元格索引或坐标无效",
            )
            cells[row, col] = values[idx]
        pos += n
    require(cells and len(cells) == total, "缺失纯文本单元格")
    height = 1 + max(i for i, _ in cells)
    width = 1 + max(j for _, j in cells)
    require(height * width == total, "工作表须为连续矩形")
    rows = [[cells[i, j] for j in range(width)] for i in range(height)]
    clean = build(rows)
    generated = office_layout(clean) if is_office else clean
    require(generated == blob, "容器、工作簿或填充与原生纯值重建结果不同")
    return office_layout(clean), rows
