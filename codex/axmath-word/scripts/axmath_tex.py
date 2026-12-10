"""Conservative repairs for AxMath's exported LaTeX."""
from dataclasses import dataclass
import re

ENV_TOKEN = re.compile(r"\\(begin|end)\s*\{([A-Za-z]+\*?)\}")
CONTROL = re.compile(r"\\(?:[A-Za-z@]+|[\s\S])")
RELATION = re.compile(
    r"(?:\\=|=|<|>|\\(?:le|leq|ge|geq|ne|neq|approx|equiv|sim|simeq|cong|propto|coloneqq)(?![A-Za-z]))"
)
TOP_DISPLAY = {"align", "alignat", "flalign", "gather", "multline", "equation"}
NARY_ATOM = re.compile(
    r"(\\(?:i?i?int|oint|sum|prod|coprod)(?![A-Za-z])"
    r"(?:\s*[_^]\s*(?:\{[^{}]+\}|\\[A-Za-z]+|[^{}\\\s]))*\s*)"
    r"\{([A-Za-z])\}((?:\s*[_^]\s*(?:\{[^{}]+\}|\\[A-Za-z]+|[A-Za-z0-9]))+)"
)
HTML_TAB = re.compile(r"&#(?:0*9|[xX]0*9);")
SINGLE_LINE_ESCAPE = re.compile(r"(?<!\\)\\(?=[ \t]*\n)")


@dataclass
class Token:
    kind: str
    offset: int
    end: int
    depth: int
    environments: tuple
    value: str = ""


def scan(tex):
    tokens = []
    issues = []
    opens = []
    depth = 0
    pos = 0
    while pos < len(tex):
        start = pos
        char = tex[pos]
        if char == "%":
            end = tex.find("\n", pos)
            pos = len(tex) if end < 0 else end
            continue
        if char == "\\":
            env = ENV_TOKEN.match(tex, pos)
            if env:
                action, name = env.groups()
                if action == "end":
                    if not opens or opens[-1] != name:
                        issues.append(f"Mismatched environment ending: {name}.")
                    else:
                        opens.pop()
                tokens.append(Token(action, start, env.end(), depth, tuple(opens), name))
                if action == "begin":
                    opens.append(name)
                pos = env.end()
                continue
            command = CONTROL.match(tex, pos)
            if command:
                pos = command.end()
                if command.group() == r"\\":
                    tokens.append(Token("row", start, pos, depth, tuple(opens)))
                continue
        if char == "{":
            depth += 1
        elif char == "}":
            depth -= 1
            if depth < 0:
                issues.append("Unmatched closing brace.")
                depth = 0
        elif char == "&":
            tokens.append(Token("alignment", start, start+1, depth, tuple(opens)))
        pos += 1
    if depth:
        issues.append("Unclosed brace group.")
    if opens:
        issues.append("Unclosed environment: " + ", ".join(opens) + ".")
    return tokens, list(dict.fromkeys(issues))


def unwrap(tex):
    for old_start, old_end, inline in (("$$", "$$", False), (r"\[", r"\]", False),
                                      (r"\(", r"\)", True), ("$", "$", True)):
        if tex.startswith(old_start) and tex.endswith(old_end) and len(tex) > len(old_start + old_end):
            return tex[len(old_start):-len(old_end)].strip(), inline
    return tex, None


def cleanup_transport(raw, repairs):
    value = raw.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff").strip()
    has_html_tab = HTML_TAB.search(value) is not None
    if has_html_tab:
        value = HTML_TAB.sub("\t", value)
        repairs.append("Decoded pasted HTML tab markers.")
    # Markdown-style hard breaks occur in copied examples with encoded HTML tabs.
    if has_html_tab or re.match(r"^(?:\$\$|\\\[)\\[ \t]*\n", value):
        cleaned = SINGLE_LINE_ESCAPE.sub("", value)
        cleaned = re.sub(r"(\\{2,})(?=[ \t]*\n)", lambda m: (
            m.group()[:-1] if len(m.group()) % 2 else m.group()
        ), cleaned)
        if cleaned != value:
            value = cleaned
            repairs.append("Removed pasted line-break escapes.")
    return value


def split_rows(tex):
    tokens, issues = scan(tex)
    if issues:
        return None
    breaks = [t for t in tokens if t.kind == "row" and not t.depth and not t.environments]
    rows = []
    start = 0
    for br in breaks:
        rows.append(tex[start:br.offset].strip())
        start = br.end
    tail = tex[start:].strip()
    if tail:
        rows.append(tail)
    return rows


def rewrite_derivation(core, pasted_html=False):
    tokens, issues = scan(core)
    if issues:
        return None
    matrices = [t for t in tokens if t.kind in ("begin", "end") and t.value == "matrix"
                and t.depth == 0 and not t.environments]
    if len(matrices) != 2 or matrices[0].kind != "begin" or matrices[1].kind != "end":
        return None
    begin, end = matrices
    lhs = core[:begin.offset].strip()
    if not lhs or core[end.end:].strip():
        return None
    body = re.match(r"\s*\{l\}([\s\S]*)", core[begin.end:end.offset])
    if not body:
        return None
    rows = split_rows(body.group(1))
    if pasted_html and rows is not None:
        rows = [row for row in rows if row]
    if not rows or len(rows) < 2:
        return None
    aligned = []
    for row in rows:
        if row.startswith("&"):
            row = row[1:].lstrip()
        match = RELATION.match(row)
        row_tokens, _ = scan(row)
        if (not match or not row[match.end():].strip()
                or any(t.kind == "alignment" and not t.depth and not t.environments for t in row_tokens)):
            return None
        if match.group() == r"\=":
            row = "=" + row[2:]
        aligned.append("&" + row)
    aligned[0] = lhs + " " + aligned[0]
    return (" \\\\\n").join(aligned)


def normalized_tex(raw, kind=None):
    repairs = []
    warnings = []
    source = cleanup_transport(raw, repairs)
    core, source_inline = unwrap(source)
    inline = kind == "inline" if kind else bool(source_inline)
    if not core:
        return {"raw_tex": raw, "tex": "", "repairs": repairs, "warnings": ["Empty math expression."]}

    compact = re.sub(r"\n[ \t]*\n+", "\n", core)
    if compact != core:
        core = compact
        repairs.append("Removed blank lines inside math mode.")
    tokens, issues = scan(core)
    alignment = rewrite_derivation(core, HTML_TAB.search(raw) is not None) if not issues else None
    if alignment is not None:
        repairs.append("Converted an AxMath left-aligned derivation to an amsmath alignment.")
        environment = "aligned" if inline else "align*"
        core = "\\begin{" + environment + "}\n" + alignment + "\n\\end{" + environment + "}"
        tokens, issues = scan(core)

    if not issues and not re.search(r"\\(?:text|mbox|verb)(?![A-Za-z])|%", core):
        grouped = NARY_ATOM.sub(lambda m: m[1] + "{" + m[2] + m[3] + "}", core)
        if grouped != core:
            core = grouped
            repairs.append("Grouped a single scripted operand after a large operator.")
        tokens, issues = scan(core)

    # Preserve genuine matrices, including nested matrices in an aligned row.
    if re.search(r"\\begin\s*\{(?:matrix|pmatrix|bmatrix|cases)\}\s*\{[lcr|]+\}", core):
        warnings.append("Possible AxMath column specification on a matrix or cases environment. Review its intent.")
    if re.search(r"(?:^|\\\\|\n)\s*(?:&\s*)?\\=", core):
        warnings.append(r"A row starts with \=, which LaTeX normally interprets as an accent.")
    if any(t.kind in {"alignment", "row"} and not t.depth and not t.environments for t in tokens):
        warnings.append("Top-level alignment marker or row break has no enclosing alignment environment.")
    warnings.extend(issues)
    standalone = (len(tokens) >= 2 and tokens[0].kind == "begin"
                  and tokens[0].value.removesuffix("*") in TOP_DISPLAY and tokens[0].offset == 0
                  and tokens[-1].kind == "end" and tokens[-1].value == tokens[0].value
                  and tokens[-1].end == len(core) and not issues)
    if standalone:
        wrapped = core.replace("\t", " ")
        if source_inline is not None and alignment is None:
            repairs.append("Removed a redundant math wrapper around a display environment.")
    elif inline:
        wrapped = r"\(" + core.replace("\t", " ") + r"\)"
    else:
        wrapped = "\\[\n" + core.replace("\t", " ") + "\n\\]"
    return {"raw_tex": raw, "tex": wrapped, "repairs": repairs, "warnings": list(dict.fromkeys(warnings))}


# AxMath consumes the first atom after a large operator as its operand.
NARY_SCRIPTED_LETTER = re.compile(
    r"(\\(?:i?i?int|oint|sum|prod|coprod)(?![A-Za-z])"
    r"(?:\s*[_^]\s*(?:\{[^{}]+\}|\\[A-Za-z]+|[^{}\\\s]))*\s*)"
    r"([A-Za-z])((?:\s*[_^]\s*(?:\{[^{}]+\}|\\[A-Za-z]+|[A-Za-z0-9]))+)"
)
TOKEN = re.compile(r"\\[A-Za-z@]+|\\.|[^\s]")
IMPORT_ALIASES = {
    r"\dfrac": r"\frac", r"\tfrac": r"\frac", r"\mathrm": r"\text",
    r"\le": r"\leq", r"\ge": r"\geq", r"\ne": r"\neq",
    r"\to": r"\rightarrow", r"\mid": "|",
}
COSMETIC = {r"\left", r"\right", r"\,", r"\:", r"\;", r"\!", r"\quad", r"\qquad", r"\ "}
DIGIT_FRACTION = re.compile(r"\\(frac|dfrac|tfrac)\s*([0-9])\s*([0-9])")
SINGLE_ATOM = re.compile(r"\{(\\[A-Za-z@]+|[A-Za-z0-9])\}")


def prepare_import_tex(raw, kind):
    normalized = normalized_tex(raw, kind)
    if normalized["warnings"]:
        raise ValueError(" ".join(normalized["warnings"]))
    core, _ = unwrap(normalized["tex"])
    if not core:
        raise ValueError("New formula TeX is empty.")
    if not re.search(r"\\(?:text|mbox|verb)(?![A-Za-z])|%", core):
        core = NARY_SCRIPTED_LETTER.sub(lambda m: m[1] + "{" + m[2] + m[3] + "}", core)
        core = DIGIT_FRACTION.sub(lambda m: "\\" + m[1] + "{" + m[2] + "}{" + m[3] + "}", core)
    return core


def verification_tokens(tex, kind):
    normalized = normalized_tex(tex, kind)
    if normalized["warnings"]:
        raise ValueError(" ".join(normalized["warnings"]))
    core, _ = unwrap(normalized["tex"])
    core = SINGLE_ATOM.sub(lambda match: " " + match[1] + " ", core)
    return [IMPORT_ALIASES.get(part, part) for part in TOKEN.findall(core) if part not in COSMETIC]


def verify_import_tex(expected, actual, kind):
    # A converted sum/integral may look valid in TeX while AxMath put the
    # following script outside its operand in the Word preview.
    operand, _ = unwrap(actual.strip())
    if NARY_ATOM.search(operand):
        raise ValueError("AxMath moved a script outside a large-operator operand.")
    if verification_tokens(expected, kind) != verification_tokens(actual, kind):
        raise ValueError(f"AxMath TeX round-trip differs. Input: {expected!r}; exported: {actual.strip()!r}.")
