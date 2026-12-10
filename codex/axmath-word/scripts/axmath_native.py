"""Rebuild TeX from the AxMath Contents layout observed in version 2.x samples."""
from dataclasses import dataclass
import math
import re
import struct


AXMATH_CLSID = "B18C2BCC-4E79-436A-A2A5-A7F8D25A9A28"

# Observed node codes. Reject unfamiliar codes instead of inferring a symbol.
SYMBOLS = {
    0x0062: r"\,",
    0x0412: "+",
    0x0413: "-",
    0x0414: r"\cdot ",
    0x0419: "=",
    0x0424: "<",
    0x0427: r"\geq ",
    0x0433: r"\cap ",
    0x0463: r"\mid ",
}
FRACTIONS = {0x0080: r"\frac", 0x0082: r"\dfrac"}
SCRIPTS = {0x00AD: (1, "^"), 0x00AE: (1, "_"), 0x00AF: (2, "")}
OPERATORS = {0x0122: (r"\int", 3), 0x0133: (r"\sum", 2), 0x0134: (r"\sum", 3)}
DELIMITERS = {
    0x0151: ("(", ")", {0, 0x39}),
    0x0152: ("[", "]", {0xDB}),
    0x0153: (r"\{", r"\}", {0xDB}),
}
FIXED_DELIMITERS = {0x0111: ("(", ")"), 0x0212: ("[", "]"), 0x0515: ("|", "|")}
UPRIGHT_FUNCTIONS = {name: "\\" + name + " " for name in ("sin", "cos", "exp")}
UPRIGHT_FUNCTIONS["sim"] = r"\operatorname{sim} "
GREEK = dict(zip(
    "αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΥΦΨΩϵϑϖϱςϕ",
    ("alpha beta gamma delta varepsilon zeta eta theta iota kappa lambda mu nu xi "
     "pi rho sigma tau upsilon varphi chi psi omega Gamma Delta Theta Lambda Xi "
     "Pi Sigma Upsilon Phi Psi Omega epsilon vartheta varpi varrho varsigma phi").split(),
))
NODE_KINDS = ({1, 2, 6, 0x0088, 0x0150, 0x0173} | SYMBOLS.keys() | FRACTIONS.keys()
              | SCRIPTS.keys() | OPERATORS.keys() | DELIMITERS.keys())


class UnsupportedEquation(ValueError):
    """The source does not match the supported AxMath layout."""


@dataclass(frozen=True)
class Node:
    kind: int
    value: int
    children: tuple
    shape: tuple = ()
    accent: str = ""


def archived_string_end(data, offset):
    # AxMath uses the MFC Unicode CString prefix in the style header.
    if data[offset:offset+3] != bytes.fromhex("ff fe ff") or offset + 4 > len(data):
        raise UnsupportedEquation("Unrecognized AxMath style header.")
    length = data[offset + 3]
    if length >= 0xFF or offset + 4 + 2 * length > len(data):
        raise UnsupportedEquation("Unsupported AxMath style name length.")
    return offset + 4 + 2 * length


class ContentsReader:
    def __init__(self, data):
        style_end = archived_string_end(data, archived_string_end(data, 0))
        # The observed profile has a fixed-width style body and root-list prefix.
        self.pos = style_end + 415
        if (data[self.pos-23:self.pos] != b"\x01" + bytes(22)
                or self.pos + 10 > len(data) or data[-9] != 0):
            raise UnsupportedEquation("Unrecognized AxMath record layout.")
        dimensions = struct.unpack_from("<ff", data, len(data) - 8)
        if any(not math.isfinite(value) or value < 0 for value in dimensions):
            raise UnsupportedEquation("Invalid AxMath size footer.")
        self.data = data
        self.end = len(data) - 9
        self.node_count = 0

    def take(self, size):
        if self.pos + size > self.end:
            raise UnsupportedEquation("Truncated AxMath expression.")
        data = self.data[self.pos:self.pos+size]
        self.pos += size
        return data

    def read_list(self, depth=0):
        if depth > 64:
            raise UnsupportedEquation("AxMath expression nesting exceeds the supported depth.")
        nodes = []
        while True:
            marker = self.take(1)[0]
            if marker == 0:
                return tuple(nodes)
            if marker != 1:
                raise UnsupportedEquation(f"Unrecognized AxMath list marker 0x{marker:02x}.")
            self.node_count += 1
            if self.node_count > 20_000:
                raise UnsupportedEquation("AxMath expression exceeds the supported node count.")
            body = self.take(19)
            kind = int.from_bytes(body[:4], "little")
            if kind not in NODE_KINDS:
                raise UnsupportedEquation(f"Unrecognized AxMath node 0x{kind:04x}.")
            value = int.from_bytes(body[5:9], "little")
            # A glyph with one overbar stores its decoration code and one trailer byte.
            overbar = (kind == 2 and body[9:15] == bytes((0, 0, 1, 0, 0, 0))
                       and body[15:19] == b"\x0b\x00\x00\x00")
            if overbar:
                if self.take(1) != b"\x00":
                    raise UnsupportedEquation("Unrecognized AxMath overbar attributes.")
                nodes.append(Node(kind, value, (), accent=r"\bar"))
                continue
            if kind == 6:
                if body[4] or any(body[9:15]) or value != 0xEB:
                    raise UnsupportedEquation("Unrecognized AxMath outline glyph.")
                points = int.from_bytes(body[15:19], "little")
                if not points:
                    raise UnsupportedEquation("AxMath arrow outline has no points.")
                outline = self.take(points * 9 - 1)
                trailer = self.take(39)
                code = int.from_bytes(trailer[-6:-2], "little")
                if not all(op in (0, 1, 3) for op in outline[8::9]) or code != 0x2192:
                    raise UnsupportedEquation("Unrecognized AxMath arrow outline.")
                nodes.append(Node(kind, code, ()))
                continue
            if body[4] or (kind != 0x0173 and any(body[9:15])):
                raise UnsupportedEquation(f"Unsupported attributes on AxMath node 0x{kind:04x}.")
            shape = ()
            if kind == 0x0173:
                rows, columns = body[15:17]
                count = int.from_bytes(body[17:19] + self.take(2), "little")
                if (not rows or not columns or count != rows * columns or count * 20 > self.end - self.pos
                        or value or body[9:15] != bytes((0, 0, rows, 0, 0, 0))):
                    raise UnsupportedEquation("Unrecognized AxMath matrix layout.")
                shape = (rows, columns)
                expected = count
            else:
                count = int.from_bytes(body[15:19], "little")
                if kind in FRACTIONS:
                    expected = 2
                elif kind in OPERATORS:
                    expected = OPERATORS[kind][1]
                elif kind in DELIMITERS or kind in (0x0088, 0x0150):
                    expected = 1
                elif kind in SCRIPTS:
                    expected = SCRIPTS[kind][0]
                else:
                    expected = 0
            if count != expected:
                raise UnsupportedEquation(f"Unexpected children on AxMath node 0x{kind:04x}.")
            children = []
            for _ in range(count):
                if self.take(19) != bytes(19):
                    raise UnsupportedEquation("Unrecognized AxMath child-list attributes.")
                children.append(self.read_list(depth + 1))
            nodes.append(Node(kind, value, tuple(children), shape))


def group(tex):
    return "{" + tex + "}"


def glyph(node):
    if node.value > 0x10FFFF:
        raise UnsupportedEquation("Invalid AxMath character code.")
    char = chr(node.value)
    if char in GREEK and node.kind == 2:
        return "\\" + GREEK[char] + " "
    if re.fullmatch(r"[0-9.,]", char):
        return char
    if re.fullmatch(r"[A-Za-z]", char):
        return char if node.kind == 2 else r"\mathrm" + group(char)
    raise UnsupportedEquation(f"Unrecognized AxMath character U+{node.value:04X}.")


def render(nodes):
    result = []
    index = 0
    while index < len(nodes):
        node = nodes[index]
        index += 1
        kind = node.kind
        if kind in (1, 2):
            if kind == 1 and 65 <= node.value <= 122:
                end = index
                while end < len(nodes) and nodes[end].kind == 1 and (
                    65 <= nodes[end].value <= 90 or 97 <= nodes[end].value <= 122
                ):
                    end += 1
                word = "".join(chr(item.value) for item in nodes[index-1:end])
                if word in UPRIGHT_FUNCTIONS:
                    result.append(UPRIGHT_FUNCTIONS[word])
                    index = end
                    continue
            symbol = glyph(node)
            result.append(node.accent + group(symbol) if node.accent else symbol)
            continue
        if kind == 6:
            result.append(r"\to ")
            continue

        children = [render(child) for child in node.children]
        if kind == 0x0150:
            pair = FIXED_DELIMITERS.get(node.value)
            if pair is None:
                raise UnsupportedEquation(f"Unrecognized AxMath paired-delimiter style 0x{node.value:04x}.")
            left, right = pair
            result.append(r"\left" + left + children[0] + r"\right" + right)
            continue
        if kind in DELIMITERS:
            left, right, allowed = DELIMITERS[kind]
            if node.value not in allowed:
                raise UnsupportedEquation(f"Unrecognized AxMath delimiter style 0x{node.value:04x}.")
            result.append(r"\left" + left + children[0] + r"\right" + right)
            continue
        if node.value:
            raise UnsupportedEquation(f"Unexpected value on AxMath node 0x{kind:04x}.")
        if kind in SYMBOLS:
            result.append(SYMBOLS[kind])
        elif kind in FRACTIONS:
            result.append(FRACTIONS[kind] + group(children[0]) + group(children[1]))
        elif kind == 0x0088:
            result.append(r"\sqrt" + group(children[0]))
        elif kind in SCRIPTS:
            if not result or any(not child for child in children):
                raise UnsupportedEquation("AxMath script is missing a base or operand.")
            if kind == 0x00AF:
                result.append("_" + group(children[1]) + "^" + group(children[0]))
            else:
                result.append(SCRIPTS[kind][1] + group(children[0]))
        elif kind in OPERATORS:
            upper, lower, operand = children if len(children) == 3 else ("", *children)
            limits = ("_" + group(lower) if lower else "") + ("^" + group(upper) if upper else "")
            result.append(OPERATORS[kind][0] + limits + (group(operand) if operand else " "))
        elif kind == 0x0173:
            rows, columns = node.shape
            matrix = r" \\ ".join(" & ".join(children[i*columns:(i+1)*columns]) for i in range(rows))
            result.append(r"\begin{matrix}" + matrix + r"\end{matrix}")
    return "".join(result).strip()


def decode_contents(data):
    reader = ContentsReader(data)
    nodes = reader.read_list()
    if reader.pos != reader.end:
        raise UnsupportedEquation("Unexpected data after the AxMath expression.")
    tex = render(nodes)
    if not tex:
        raise UnsupportedEquation("Empty AxMath expression.")
    return tex


def reconstruct_tex(olefile, payload):
    from io import BytesIO

    try:
        with olefile.OleFileIO(BytesIO(payload), raise_defects=olefile.DEFECT_INCORRECT) as storage:
            if (storage.root.clsid or "").upper() != AXMATH_CLSID or not storage.exists("Contents"):
                raise UnsupportedEquation("Expected native Equation.AxMath compound storage.")
            if storage.get_size("Contents") > 1_000_000:
                raise UnsupportedEquation("AxMath Contents stream exceeds the supported size.")
            data = storage.openstream("Contents").read()
    except OSError as exc:
        raise UnsupportedEquation("Could not read the AxMath Contents stream.") from exc
    return decode_contents(data)
