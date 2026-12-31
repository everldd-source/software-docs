"""QL acceptance checklist. Do not derive from plans or generated bindings."""


def expected_locations():
    rows = []

    def add(doc, block, uid, field, key=None, col=""):
        rows.append([doc, block, uid, field, key or {}, col])

    for n, count in enumerate((7, 5, 2, 1, 2), 1):
        sysid, req, case = f"SYS{n:02}", f"SW{n:02}", f"TC{n:02}"
        for spec in [
            "SSS/4",
            "IRS/5",
            "SSDD/5",
            "IDD/4",
            "SRS/5",
            "SDD/6",
            "STP/7",
            "STD/5",
        ]:
            doc, block = spec.split("/")
            for obj, field, col in [
                (req, "id", "软件"),
                (req, "main", "主单元"),
                (req, "interface", "接口"),
                (case, "id", "用例"),
            ]:
                add(doc, block, obj, field, {"系统": sysid}, col)
        for doc, block in [("STR", "4.t.1"), ("SDSR", "11")]:
            add(doc, block, case, "id", {"任务": sysid}, "用例")
            add(doc, block, case, "outputs", {"任务": sysid}, "实测输出（按步）")
        add("SSS", f"3.2.r{n}", req, "statement")
        add("SRS", f"3.2.r{n}", req, "criterion")
        add("STD", f"4.t.c{n}.4", req, "criterion")
        for step in range(1, count + 1):
            for field, col in [
                ("input", "追加参数"),
                ("target", "输出"),
                ("rc", "退出码"),
            ]:
                add("STD", f"4.t.c{n}.6", case, f"{step}.{field}", {"步": step}, col)
            for field, col in [("actual", "输出"), ("rc", "退出码")]:
                add(
                    "STR", "5", case, f"{step}.{field}", {"用例": case, "步": step}, col
                )
        if n >= 3:
            add("DBDD", "6", case, "id", {"软件": req}, "证据")
    for doc, block in [("SSDD", "4.1"), ("SDD", "4.1"), ("SPS", "5.1")]:
        for unit in ("U01", "U02", "U03", "U04"):
            add(doc, block, unit, "name", {"标识": unit}, "入口")
    for doc in ("IRS", "IDD"):
        add(doc, "3.frame", "IF01", "name", col="@title")
        add(doc, "3.user", "IF02", "name", col="@title")

    for doc in ("SVD", "FSM"):
        block = "3.2" if doc == "SVD" else "3.dev.2"
        for uid, filename in [("U04", "ql.py"), ("U01", "scale.hex")]:
            add(doc, block, uid, "size", {"文件": filename}, "字节数")
            add(doc, block, uid, "digest", {"文件": filename}, "SHA-256 前16位")
    for doc, block in [("SDP", "5.12"), ("STrP", "3.7")]:
        for uid in ("U04", "U01"):
            add(doc, block, uid, "filename")
    for case, step, action in [
        ("TC01", 5, "取帧"),
        ("TC03", 2, "录入"),
        ("TC05", 1, "查回"),
    ]:
        add("SUM", "5.8", case, f"{step}.actual", {"任务": action}, "示例结果")
        add("SIP", "5.a.2", case, f"{step}.actual")
        add("SVD", "3.6", case, f"{step}.actual")
    add("SDP", "4.2.4", "SW03", "id")
    add("SDP", "4.2.4", "SW04", "id")
    add("OCD", "6", "TC04", "1.actual")
    add("OCD", "6", "TC05", "2.actual")
    add("SUM", "5.7", "TC05", "2.actual", {"含义": "未查到"}, "返回")
    add("CPM", "4.5", "U01", "rom")
    add("CPM", "4.5", "TC01", "5.actual")
    add("FSM", "3.dev.2", "U01", "rom")
    return rows
