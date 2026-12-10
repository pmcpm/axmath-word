import struct
import sys
from pathlib import Path
import unittest

SCRIPTS = Path(__file__).resolve().parents[1] / "codex" / "axmath-word" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import axmath_native as native


def node(kind, value=0, children=(), shape=None):
    record = bytearray(20)
    record[0] = 1
    struct.pack_into("<I", record, 1, kind)
    struct.pack_into("<I", record, 6, value)
    if shape:
        row, column = shape
        record.extend(b"\0\0")
        record[12], record[16], record[17] = row, row, column
        struct.pack_into("<I", record, 18, len(children))
    else:
        struct.pack_into("<I", record, 16, len(children))
    return bytes(record) + b"".join(bytes(19) + child + b"\0" for child in children)


def contents(*nodes):
    style = bytes.fromhex("ff fe ff 01") + "A".encode("utf-16-le")
    header = style * 2 + bytes(392) + b"\x01" + bytes(22)
    return header + b"".join(nodes) + b"\0\0" + struct.pack("<ff", 12, 7)


class OfflineDecoderTests(unittest.TestCase):
    def test_integral_children_keep_semantic_order(self):
        x = node(2, ord("x"))
        two = node(1, ord("2"))
        power = node(0xAD, children=(two,))
        integral = node(0x122, children=(node(1, ord("1")), node(1, ord("0")), x + power))
        fraction = node(0x80, children=(node(1, ord("1")), node(1, ord("3"))))
        self.assertEqual(native.decode_contents(contents(integral, node(0x0419), fraction)),
                         r"\int_{0}^{1}{x^{2}}=\frac{1}{3}")

    def test_matrix_cells_keep_row_major_order(self):
        children = tuple(node(2, ord(char)) for char in "abcd")
        matrix = node(0x173, children=children, shape=(2, 2))
        bracket = node(0x152, 0xDB, (matrix,))
        self.assertEqual(native.decode_contents(contents(bracket)),
                         r"\left[\begin{matrix}a & b \\ c & d\end{matrix}\right]")

    def test_unsupported_node_refuses_output(self):
        with self.assertRaisesRegex(native.UnsupportedEquation, "0x7fff"):
            native.decode_contents(contents(node(0x7FFF)))

    def test_incomplete_payload_refuses_output(self):
        data = contents(node(0x80, children=(node(1, ord("1")), node(1, ord("2")))))
        with self.assertRaises(native.UnsupportedEquation):
            native.decode_contents(data[:-27] + data[-8:])


    def test_overbar_and_script_remain_separate_nodes(self):
        glyph = bytearray(node(2, ord("S")))
        glyph[12] = 1
        glyph[16] = 0x0B
        accent = bytes(glyph) + b"\0"
        subscript = node(0xAE, children=(node(2, ord("i")),))
        self.assertEqual(native.decode_contents(contents(accent, subscript)), r"\bar{S}_{i}")

    def test_arrow_outline_requires_the_recorded_character_code(self):
        arrow = bytearray(node(6, 0xEB))
        struct.pack_into("<I", arrow, 16, 1)
        trailer = bytes(33) + struct.pack("<I", 0x2192) + bytes(2)
        glyph = bytes(arrow) + bytes(8) + trailer
        self.assertEqual(native.decode_contents(contents(glyph)), r"\to")
        invalid = glyph[:-6] + struct.pack("<I", 0x2190) + bytes(2)
        with self.assertRaisesRegex(native.UnsupportedEquation, "arrow outline"):
            native.decode_contents(contents(invalid))

if __name__ == "__main__":
    unittest.main()
