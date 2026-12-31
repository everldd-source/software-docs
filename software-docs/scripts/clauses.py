"""Bind local drafting and review prompts to the same versioned section map."""

import re
from pathlib import Path

from forms import digest, read

STAMP = re.compile(r"^<!-- rules:([A-Za-z0-9_-]+:[0-9a-f]{64}) -->\r?\n")


def header(md):
    match = STAMP.match(md)
    return match[0] if match else ""


def section_pattern(key, grouped=False):
    parts = key.split(".")
    if grouped and parts[0] == "5":
        del parts[1]
    variables = iter("XY")
    return ".".join(
        s if s.isdecimal() else "Y" if s == "_priority" else next(variables)
        for s in parts
    )


def guidance(code, plan, pack, expected):
    rules = read(pack)
    spec = rules["documents"][code]
    annex, start, end, name = spec["ref"]
    if "clauses" not in rules:
        return {
            "document": name,
            "review": spec["check"],
            "sections": [],
            "status": "自定义目录无条款库，须单独核对",
        }
    data = read(Path(pack).with_name(rules["clauses"]))
    book = data["documents"][annex]
    for key, (page, write, review, *details) in book["sections"].items():
        if not (
            start <= page <= end
            and write.strip()
            and review.strip()
            and all(data["details"][i].strip() for i in details)
        ):
            raise ValueError("条款信息不全 " + annex + key)
    result = {
        "standard": rules["name"],
        "document": name,
        "annex": annex,
        "nature": "资料性" if annex in rules["informative"] else "规范性",
        "clause": f"5.{ord(annex) - 64}",
        "purpose": book["purpose"],
        "general": [
            {"clause": clause, "page": page, "write": write, "check": review}
            for clause, (page, write, review) in data["general"].items()
        ],
        "version": data["version"],
        "stamp": code + ":" + digest([rules, data]),
        "review": spec["check"],
        "sections": [],
        "status": "适用性和内容待逐项核证",
    }
    for num, key, title, why in expected:
        pattern = section_pattern(key, bool(plan.get("groups")))
        page, write, review, *details = book["sections"][pattern]
        row = {
            "id": f"{annex}/{pattern}/{key}",
            "page": page,
            "pattern": pattern,
            "number": num,
            "key": key,
            "title": title,
            "write": write,
            "check": review,
            "sources": plan.get("links", {}).get(key, []),
        }
        if key in plan.get("items", {}) and not plan["items"][key]:
            row["zero_instances"] = "核实无实例声明或外部引用的证据"
        if details:
            row["details"] = {i: data["details"][i] for i in details}
        if why:
            row["cut"] = {
                "scope": key + "及下级",
                "reason": why,
                "evidence": "cut." + key if key in plan.get("cut", {}) else "level",
            }
            row["write"] = ("本条无内容。" if "." in num else "本章无内容。") + why
            row["check"] = "核剪裁授权、依据及下级范围，按4.4保留最高标题和理由"
        result["sections"].append(row)
    return result
