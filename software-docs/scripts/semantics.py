"""Check explicit, scoped Chinese prose claims against a confirmed ledger."""

import re
import unicodedata
from decimal import Decimal

from baseline import require
from docx import Document
from docx.oxml.ns import qn
from forms import digest

UNITS = {
    "毫秒": ("time", 1),
    "ms": ("time", 1),
    "秒": ("time", 1000),
    "s": ("time", 1000),
    "克": ("mass", 1),
    "g": ("mass", 1),
    "千克": ("mass", 1000),
    "公斤": ("mass", 1000),
    "kg": ("mass", 1000),
}
OPS = {
    "不超过": "<=",
    "不得超过": "<=",
    "至多": "<=",
    "小于等于": "<=",
    "≤": "<=",
    "小于": "<",
    "低于": "<",
    "不足": "<",
    "不低于": ">=",
    "至少": ">=",
    "≥": ">=",
    "大于": ">",
    "超过": ">",
    "为": "=",
    "是": "=",
    "等于": "=",
}
NUMBER = re.compile(
    r"(不得超过|不超过|不低于|小于等于|小于|低于|不足|至少|至多|大于|超过|[<>]=?|[≤≥=]|为|是|等于)?\s*([+−-]?\d+(?:\.\d+)?)\s*(毫秒|ms|秒|s|公斤|千克|kg|克|g)(?![A-Za-z])"
)
CODE = re.compile(
    r"(不应|不得|禁止|不能|不会|并非|不是|不)?(?:再|应|将|会|直接|自动|为|的|时|则|需|码|错误码|返回码|响应码|结果|提示码|[ ,:])*?(?:返回|应答|显示|提示|输出|得到|报出|报|改为|为|是)(?:码|值|错误|应|为|是|改为|[: ,“”「」\x22])*\s*([A-Z][A-Z0-9_-]*)\b",
    re.ASCII,
)
HISTORY = re.compile(
    r"旧版|原版本|历史版本|此前|曾经|上一版|过去|以往|原来|前版(?!相比)"
)
UNCERTAIN = re.compile(
    r"可能|拟议|假设|或许|尚待|待定|待核|不一定|无法确定|未确认|不排除|如果|若改|建议|假如|[?？]"
)
MODES = {
    "forecast": r"预计|预测|计划|拟将",
    "actual": r"实测|实际测得|测得|测量结果",
    "requirement": r"要求|指标|合同规定|应当",
}


def statements(path, keys):
    """Include tables, fields' visible results and managed controls in reading order."""
    anchors = {"SD" + digest(k)[:28]: k for k in keys}
    doc = Document(path)
    section = "前置页"
    ordinal = 0
    for block in doc._element.body:
        for mark in block.xpath(".//w:bookmarkStart") if block.tag == qn("w:p") else ():
            if mark.get(qn("w:name")) in anchors:
                section = anchors[mark.get(qn("w:name"))]
        for p in block.iter(qn("w:p")):
            ordinal += 1
            raw = "".join(t.text or "" for t in p.iter(qn("w:t")))
            for phrase in re.split(r"[。；！;\n]|(?<=[？?])", raw):
                if phrase.strip():
                    yield section, ordinal, phrase.strip()


def quantity(value, unit, op):
    require(unit in UNITS, "未知单位 " + unit)
    dimension, factor = UNITS[unit]
    num = Decimal(str(value).replace("−", "-")) * factor
    return f"{dimension} {OPS.get(op, op) or '='} {num.normalize():f}"


def resolve(policy, results):
    kind = policy["kind"]
    if kind == "code":
        return results[policy["step"]] if "step" in policy else policy["value"]
    if kind == "verdict":
        # Batch execution already rejects any failed or missing step.
        require(
            bool(results) and len(results) == policy["steps"], "判定与实测步骤数不一致"
        )
        return True
    if kind == "quantity":
        return quantity(policy["value"], policy["unit"], policy.get("op", "="))
    require(kind == "action" and isinstance(policy["value"], bool), "未知语义比较方式")
    return policy["value"]


def claims(text, rule):
    text = unicodedata.normalize("NFKC", text).strip()
    terms = sorted(rule["terms"], key=len, reverse=True)
    require(terms and all(terms), "语义对象缺少别名")
    matches = list(re.finditer("|".join(map(re.escape, terms)), text))
    for i, m in enumerate(matches):
        tail = text[m.end() : matches[i + 1].start() if i + 1 < len(matches) else None]
        context = text[: m.start()]
        if re.fullmatch("修订.*返回码", text):
            continue
        if HISTORY.search(context) and not re.search("现版|当前|本版|现行", context):
            continue
        kind = rule["kind"]
        if kind == "verdict":
            hit = re.search(
                "未全部通过|未全部符合|未通过|不合格|不符合|有失败|失败|全部通过|全部符合|全部合格|均通过|均符合",
                tail,
            )
            if not hit or hit.start() > 10:
                continue
            value = hit[0].startswith(("全部", "均"))
            neg = False
        elif kind == "code":
            hit = CODE.search(tail)
            if not hit or hit.start() > 10:
                if re.search("返回|应答|提示|报错|输出|显示", tail[:9]):
                    yield None, False, "返回值不明确"
                continue
            neg = bool(hit[1]) or bool(
                re.search("并非|不得|不能|不是|不再|不会", tail[: hit.start()])
            )
            value = hit[2]
            if re.search(r"(?:并非不|不是不|不能不)", tail[: hit.start() + 2]):
                yield None, False, "否定范围待核"
                continue
            rest = tail[hit.end() :]
            if re.search(r"(?:或|/|、)\s*[A-Z]", rest) or (
                re.match(r"\s*,?\s*(?:但|却|也|而|实际|仍)", rest)
                and CODE.search(rest)
            ):
                yield None, False, "多个备选值"
                continue
        elif kind == "action":
            hit = re.search("|".join(map(re.escape, rule["verbs"])), tail)
            keep = rule.get("opposites", [])
            inverse = re.search("|".join(map(re.escape, keep)), tail) if keep else None
            if inverse and not hit:
                hit = inverse
            if not hit or hit.start() > 22:
                continue
            if inverse and hit is not inverse:
                yield None, False, "同时出现正反动作"
                continue
            # A negation in an earlier clause may modify a different action.
            sub = re.split(r"[,但却]|然而|仍然|仍会", tail[: hit.start()])[-1]
            if re.search(r"不是不|并非不|不能不|无法确认|能否", sub):
                yield None, False, "否定范围待核"
                continue
            value = bool(re.search(r"不|禁止|拒绝|避免|不得|严禁|无须", sub)) == (
                hit is inverse
            )
            neg = False
        else:
            hit = NUMBER.search(tail)
            if not hit or hit.start() > 12:
                yield None, False, "缺少数值或适用单位"
                continue
            if NUMBER.search(tail, hit.end()):
                yield None, False, "多个量值待核"
                continue
            value = quantity(hit[2], hit[3], hit[1])
            neg = bool(re.search("并非|不是|不得为", tail[: hit.start()]))
        reason = ""
        if UNCERTAIN.search(text):
            reason = "条件、推测或疑问"
        elif rule.get("condition") and rule["condition"] not in text:
            reason = "适用条件不符"
        elif rule.get("condition") and any(
            other in text for other in rule.get("other_conditions", [])
        ):
            reason = "多个条件待核"
        else:
            modes = {k for k, v in MODES.items() if re.search(v, text)}
            expected = rule.get("mode", "behavior")
            if (expected != "behavior" and modes != {expected}) or (
                expected == "behavior" and "forecast" in modes
            ):
                reason = "事实类型不符"
        yield value, neg, reason


def audit_prose(policies, corpus, results):
    """Only comparable, unambiguous, present-tense statements provide coverage."""
    errors, pending, findings = [], [], {}
    for rule in policies:
        uid = rule["id"]
        require(uid and uid not in findings and rule["source"], "语义依据缺失或重复")
        expected = resolve(rule, results)
        hits = []
        covered = set()
        for code, lines in corpus.items():
            for section, ordinal, raw in lines:
                for value, neg, reason in claims(raw, rule):
                    place = f"{code}/{section}/段{ordinal}"
                    if reason:
                        pending.append(f"{uid} {place} {reason} {raw}")
                    elif (value == expected) == neg:
                        errors.append(
                            f"{uid} {place} 与 {rule['source']} 冲突，期望 {expected}。{raw}"
                        )
                    elif not neg:
                        covered.add(code)
                    hits.append(
                        {
                            "document": code,
                            "block": section,
                            "paragraph": ordinal,
                            "text": raw,
                            "value": value,
                            "negated": neg,
                            "review": reason,
                        }
                    )
        missing = set(rule.get("required", [])) - covered
        if missing:
            errors.append(f"{uid} 缺可核陈述 {sorted(missing)}")
        findings[uid] = {
            "expected": expected,
            "source": rule["source"],
            "documents": sorted(covered),
            "hits": hits,
        }
    return findings, errors, pending
