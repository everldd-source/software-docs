"""Static inventory of explicitly selected files. Never import or execute the target."""

import ast
import hashlib
import re
from pathlib import Path

from baseline import local, require


def python_symbols(data):
    tree = ast.parse(data)

    def walk(node, prefix):
        for child in ast.iter_child_nodes(node):
            if isinstance(child, (ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)):
                name = prefix + child.name
                yield name, child.lineno, child.end_lineno, ast.dump(child)
                yield from walk(child, name + ".")
            else:
                yield from walk(child, prefix)

    yield from walk(tree, "")


# The first parse is only used to protect literal and preprocessor spans.
_QT = re.compile(
    rb"\b(?:class|struct)[ \t]+(?P<export>[A-Z][A-Z0-9_]*_EXPORT)"
    rb"(?=[ \t]+[A-Za-z_]\w*(?:\s+final)?\s*[:{])"
    rb"|^[ \t]*(?P<macro>Q(?:_DECLARE_TR_FUNCTIONS|_DECLARE_FLAGS|_DECLARE_METATYPE|"
    rb"_DECLARE_OPERATORS_FOR_FLAGS|TEST_MAIN)\([ \t\w:,*]+\);?)[ \t]*\r?$"
    rb"|^[ \t]*(?P<emit>emit|Q_EMIT)(?=[ \t]+[a-zA-Z_]\w*\s*\()"
    rb"|\b(?P<signal>signals|Q_SIGNALS)(?=\s*:)"
    rb"|\b(?P<annotation>Q_OBJECT|Q_INVOKABLE|Q_SIGNAL|Q_SLOT|Q_SLOTS|slots)\b",
    re.MULTILINE,
)


def qt_source(data, parser):
    """Mask only supported Qt syntax, preserving source byte and line offsets."""
    root = parser.parse(data).root_node
    out = bytearray(data)
    for match in _QT.finditer(data):
        start, end = match.span(match.lastgroup)
        line_start = data.rfind(b"\n", 0, start) + 1
        if data[line_start:start].lstrip().startswith(b"#"):
            continue
        node = root.descendant_for_byte_range(start, start + 1)
        while node:
            if node.type in {
                "comment",
                "string_literal",
                "raw_string_literal",
                "char_literal",
                "preproc_arg",
                "preproc_def",
                "preproc_function_def",
                "preproc_call",
                "preproc_include",
            }:
                break
            node = node.parent
        else:
            replacement = b"public" if match.lastgroup == "signal" else b""
            out[start:end] = replacement.ljust(end - start)
    return bytes(out)


def cpp_symbols(data):
    try:
        import tree_sitter_cpp
        from tree_sitter import Language, Parser
    except ImportError as exc:
        raise ValueError(
            "C++ 分析需安装 tree-sitter 0.25 和 tree-sitter-cpp 0.23"
        ) from exc
    parser = Parser(Language(tree_sitter_cpp.language()))
    tree = parser.parse(qt_source(data, parser))

    def walk(node, prefix):
        if node.type in ("namespace_definition", "class_specifier", "struct_specifier"):
            name = node.child_by_field_name("name")
            if name:
                prefix += name.text.decode() + "::"
        if node.type in ("function_definition", "field_declaration", "declaration"):
            decl = node.child_by_field_name("declarator")
            while decl and decl.type != "function_declarator":
                decl = decl.child_by_field_name("declarator")
            if decl:
                yield (
                    prefix + decl.text.decode(),
                    node.start_point.row + 1,
                    node.end_point.row + 1,
                    data[node.start_byte : node.end_byte],
                )
                return
        for child in node.named_children:
            yield from walk(child, prefix)

    return list(walk(tree.root_node, "")), tree.root_node.has_error


def inventory(root, names):
    result = {}
    for name in names:
        p = local(Path(root), name)
        data = p.read_bytes()
        symbols = {}
        partial = False
        state = "parsed"
        try:
            if p.suffix.lower() == ".py":
                items = list(python_symbols(data))
            elif p.suffix.lower() in {".h", ".hpp", ".cpp", ".cc", ".cxx", ".c"}:
                items, partial = cpp_symbols(data)
            else:
                state, items = "unsupported", []
        except (SyntaxError, UnicodeError, RecursionError):
            state, items = "failed", []
        for uid, a, b, value in items:
            if uid in symbols:
                partial = True
                continue
            raw = value.encode() if isinstance(value, str) else value
            symbols[uid] = {"lines": [a, b], "sha256": hashlib.sha256(raw).hexdigest()}
        require(name not in result, "重复文件 " + name)
        result[name] = {
            "sha256": hashlib.sha256(data).hexdigest(),
            "symbols": symbols,
            "partial": partial or state != "parsed",
            "analysis": "partial" if partial else state,
        }
    return result


def changed(before, after, bindings):
    """Bindings are confirmed by humans. Do not infer requirements from names."""
    changes = []
    for file in sorted(before.keys() | after.keys()):
        old, new = before.get(file, {}), after.get(file, {})
        if old == new:
            continue
        a, b = old.get("symbols", {}), new.get("symbols", {})
        delta = {
            s
            for s in a.keys() | b.keys()
            if a.get(s, {}).get("sha256") != b.get(s, {}).get("sha256")
        }
        # A changed function can coincide with a change outside every symbol.
        uncertain = (
            old.get("sha256") != new.get("sha256")
            or not delta
            or any(x.get("partial") for x in (old, new))
        )
        sections = set()
        matched = set()
        for row in bindings:
            if row["file"] == file and (
                uncertain or not row.get("symbol") or row["symbol"] in delta
            ):
                sections.update(row["sections"])
                if row.get("symbol"):
                    matched.add(row["symbol"])
        changes.append(
            {
                "file": file,
                "symbols": sorted(delta),
                "review": sorted(sections),
                "review_file": uncertain or not sections or bool(delta - matched),
            }
        )
    return changes
