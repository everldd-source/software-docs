"""Two exact layouts of bounded data-only BIFF8 sheets. No OLE activation."""

from io import BytesIO
from math import isfinite
from struct import pack_into, unpack_from

from baseline import require

OLE_TYPE = "application/vnd.openxmlformats-officedocument.oleObject"


def build(rows):
    return build_book({"登记": rows})


def build_book(sheets):
    import xlwt

    book = xlwt.Workbook()
    for name, rows in sheets.items():
        sheet = book.add_sheet(name)
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                sheet.write(i, j, v)
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def office_layout(clean):
    # One FAT sector, one directory sector, then contiguous Workbook sectors.
    size = len(clean) - 1536
    require(4096 <= size <= 32768 and size % 4096 == 0, "工作簿超出单流限制")
    sectors = size // 512
    buf = bytearray(1536)
    buf[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    pack_into("<5H", buf, 24, 62, 3, 65534, 9, 6)
    free = 0xFFFFFFFF
    end = free - 1
    pack_into("<9I", buf, 44, 1, 1, 0, 4096, end, 0, end, 0, 0)
    buf[80:1024] = b"\xff" * 944
    pack_into(f"<{sectors + 2}I", buf, 512, free - 2, end, *range(3, sectors + 2), end)
    for index, name in enumerate(("Root Entry", "Workbook", "", "")):
        offset = 1024 + index * 128
        pack_into("<III", buf, offset + 68, free, free, 1 if not index else free)
        if name:
            raw = name.encode("utf-16-le")
            buf[offset : offset + len(raw)] = raw
            pack_into("<HBB", buf, offset + 64, len(raw) + 2, 2 if index else 5, index)
            pack_into(
                "<II", buf, offset + 116, 2 if index else end, size if index else 0
            )
    return bytes(buf) + clean[512:-1024]


def strings(record):
    require(len(record) >= 8, "字符串表截断")
    total, count = unpack_from("<II", record)
    require(0 <= count <= total <= 1024, "字符串计数异常")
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


def rk(data, offset):
    # xlwt packs signed integers and hundredths as tagged 30-bit integers.
    raw = unpack_from("<i", data, offset)[0]
    require(raw & 2, "未知压缩数值")
    return (raw >> 2) / 100 if raw & 1 else raw >> 2


def read_sheets(stream):
    names = {}
    shared = None
    used = 0
    tables = {}
    cells = None
    pos = 0
    for _ in range(4096):
        if pos + 4 > len(stream):
            break
        start = pos
        kind, n = unpack_from("<HH", stream, pos)
        if not kind:
            break
        pos += 4
        require(pos + n <= len(stream), "工作簿记录越界")
        data = stream[pos : pos + n]
        pos += n
        if kind == 0x85:
            require(
                n >= 8 and len(names) < 8 and data[4:6] == b"\0\0" and data[7] <= 1,
                "隐藏或非数据工作表",
            )
            offset = unpack_from("<I", data)[0]
            name = data[8:].decode("utf-16-le" if data[7] else "latin-1")
            require(
                0 < data[6] <= 31
                and n == 8 + data[6] * (1 + data[7])
                and name.isprintable()
                and not set(name).intersection("[]:*?/\\")
                and not name.startswith("'")
                and offset not in names
                and name.casefold() not in {k.casefold() for k in names.values()},
                "表名或偏移不合法",
            )
            names[offset] = name
        elif kind == 0xFC:
            require(shared is None, "重复字符串表")
            shared, total = strings(data)
        elif kind == 0x809 and start:
            require(start in names and shared is not None, "工作表起点异常")
            cells = {}
            tables[names[start]] = cells
        elif kind in (0xFD, 0x203, 0x205, 0x27E, 0xBD):
            require(cells is not None and n >= 8, "单元格截断")
            row, col = unpack_from("<HH", data)
            if kind == 0xBD:
                last = unpack_from("<H", data, n - 2)[0]
                require(
                    col <= last < 32 and n == 6 + 6 * (last - col + 1), "成组数值越界"
                )
                values = [rk(data, 6 + i * 6) for i in range(last - col + 1)]
            elif kind == 0xFD:
                require(n == 10, "文本单元格截断")
                idx = unpack_from("<I", data, 6)[0]
                require(idx < len(shared), "缺少字符串")
                used += 1
                values = [shared[idx]]
            elif kind == 0x205:
                require(n == 8 and data[7] == 0 and data[6] <= 1, "布尔值或错误码异常")
                values = [bool(data[6])]
            elif kind == 0x27E:
                require(n == 10, "压缩数值截断")
                values = [rk(data, 6)]
            else:
                require(n == 14, "数字截断")
                number = unpack_from("<d", data, 6)[0]
                require(isfinite(number) and abs(number) <= 1e15, "数值超限")
                values = [number]
            for j, value in enumerate(values, col):
                require(
                    row < 256 and j < 32 and (row, j) not in cells,
                    "单元格索引或坐标无效",
                )
                cells[row, j] = value
    require(
        tables
        and len(tables) == len(names)
        and used == total
        and sum(map(len, tables.values())) <= 1024,
        "工作表或单元格数量异常",
    )
    result = {}
    for name, table in tables.items():
        require(table, "不支持空表")
        height = max(i for i, _ in table) + 1
        width = max(j for _, j in table) + 1
        require(height * width == len(table), "工作表须为连续矩形")
        result[name] = [[table[i, j] for j in range(width)] for i in range(height)]
    return result


def reconstruct(blob):
    # Never follow foreign sector pointers. Only exact, independently rebuilt bytes pass.
    size = len(blob) - 1536
    require(4096 <= size <= 32768 and size % 4096 == 0, "不支持的工作簿容量")
    is_office = blob[512:516] == b"\xfd\xff\xff\xff"
    sheets = read_sheets(blob[1536:] if is_office else blob[512:-1024])
    clean = build_book(sheets)
    generated = office_layout(clean) if is_office else clean
    require(generated == blob, "容器、工作簿或填充与原生纯值重建结果不同")
    return office_layout(clean), sheets["登记"] if list(sheets) == ["登记"] else sheets
