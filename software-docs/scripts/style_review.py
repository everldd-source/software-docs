"""Extract formatting differences without copying a customer's content."""

import argparse
from collections import Counter
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from forms import read, write
from rules import REF
from word import sample_styles


def profile(path):
    doc = Document(path)
    roles = {}
    for p in doc.paragraphs:
        if p.style.name.startswith("Heading "):
            role = p.style.name
        elif p.style.name in ("Normal", "SD Body", "Body Text"):
            role = "body"
        else:
            continue
        for run in p.runs:
            if not run.text.strip():
                continue
            fonts = run._r.xpath("./w:rPr/w:rFonts")
            east = fonts[0].get(qn("w:eastAsia")) if fonts else None
            style = p.style
            size = run.font.size
            latin = run.font.name
            while style:
                font = style.element.xpath("./w:rPr/w:rFonts")
                if not east and font:
                    east = font[0].get(qn("w:eastAsia"))
                latin = latin or style.font.name
                size = size or style.font.size
                style = style.base_style
            roles.setdefault(role, Counter())[
                (east, latin, size.pt if size else None)
            ] += len(run.text)
    cfg = sample_styles(path)
    levels = read(REF / "layout.yaml")["levels"]
    evidence = {}
    for role, counts in roles.items():
        (east, latin, size), weight = counts.most_common(1)[0]
        evidence[role] = {
            "majority": round(weight / sum(counts.values()), 2),
            "variants": len(counts),
        }
        if weight * 2 <= sum(counts.values()):
            continue
        if role == "body":
            if east:
                cfg["font"] = east
            if latin:
                cfg["latin"] = latin
            if size:
                cfg["size"] = size
        else:
            level = int(role.split()[-1])
            if level == 1 and east:
                cfg["heading"] = east
            if level <= len(levels) and size:
                levels[level - 1][0] = size
    cfg["levels"] = levels
    return cfg, evidence


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("sample", type=Path)
    parser.add_argument("proposal", type=Path)
    parser.add_argument("--before")
    args = parser.parse_args()
    layout, summary = profile(args.sample)
    if args.before:
        old, _ = profile(args.before)
        layout = {k: v for k, v in layout.items() if old.get(k) != v}
    write(args.proposal, layout)
    print("仅为候选样式，直接格式与继承统计", summary)
