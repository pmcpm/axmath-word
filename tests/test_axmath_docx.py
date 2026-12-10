import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree as xml

SCRIPTS = Path(__file__).resolve().parents[1] / "codex" / "axmath-word" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import axmath_docx as ax

NS = ax.NS
q = ax.q
node = ax.node


def make_minimal_docx(path: Path, body_xml: str, styles_xml: str | None = None,
                      sect_xml: str | None = None, extra_parts: dict | None = None):
    if styles_xml is None:
        styles_xml = (
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
            '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style>'
            '<w:style w:type="character" w:default="1" w:styleId="a0"><w:name w:val="Default Paragraph Font"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
            '</w:styles>'
        )
    if sect_xml is None:
        sect_xml = (
            '<w:sectPr>'
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>'
            '<w:docGrid w:type="lines" w:linePitch="312"/>'
            '</w:sectPr>'
        )
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:o="urn:schemas-microsoft-com:office:office">'
        f'<w:body>{body_xml}{sect_xml}</w:body></w:document>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="wmf" ContentType="image/x-wmf"/>'
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '</Types>'
    )
    parts = {
        "[Content_Types].xml": types_xml.encode("utf-8"),
        "_rels/.rels": root_rels.encode("utf-8"),
        "word/document.xml": doc_xml.encode("utf-8"),
        "word/styles.xml": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + styles_xml).encode("utf-8"),
        "word/_rels/document.xml.rels": rels_xml.encode("utf-8"),
    }
    if extra_parts:
        parts.update(extra_parts)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in parts.items():
            zout.writestr(name, data)


def make_donor_docx(path: Path, height_pt="15.7", dya_orig="314", pos="-10"):
    ole_header = bytes.fromhex("D0CF11E0A1B11AE1") + bytes(504)
    wmf_bytes = b"\xd7\xcd\xc6\x9a" + bytes(32)
    eq_run = (
        f'<w:p><w:r><w:rPr><w:position w:val="{pos}"/></w:rPr>'
        f'<w:object w:dxaOrig="600" w:dyaOrig="{dya_orig}">'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
        'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"/>'
        f'<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:30pt;height:{height_pt}pt" o:ole="">'
        '<v:imagedata r:id="rId2" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Equation.AxMath" ShapeID="_x0000_i1025" '
        'DrawAspect="Content" ObjectID="_1850000001" r:id="rId3"/>'
        '</w:object></w:r></w:p>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/eq1.wmf"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="embeddings/eq1.bin"/>'
        '</Relationships>'
    ).encode("utf-8")
    make_minimal_docx(
        path,
        eq_run,
        extra_parts={
            "word/_rels/document.xml.rels": rels,
            "word/media/eq1.wmf": wmf_bytes,
            "word/embeddings/eq1.bin": ole_header,
        },
    )


class AxMathDocxTests(unittest.TestCase):
    def test_hidden_section_breaks_tab_layout_and_inline_spacing(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            donor_inline = tmp / "donor_inline.docx"
            donor_tall = tmp / "donor_tall.docx"
            make_donor_docx(donor_inline, height_pt="15.7", dya_orig="314", pos="-10")
            make_donor_docx(donor_tall, height_pt="33.45", dya_orig="668", pos="-28")

            src = tmp / "source.docx"
            body = (
                '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>一、绪论</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>[[SEC_1]]</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLine="480"/></w:pPr>'
                '<w:r><w:t>正文包含行内公式[[INL_1]]继续说明。</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>二、综述</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>[[SEC_2]]</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>2.1 小节</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLine="480"/></w:pPr>'
                '<w:r><w:t>[[EQ_1]]</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLine="480"/></w:pPr>'
                '<w:r><w:t>含高分式[[INL_TALL]]的段落不截断。</w:t></w:r></w:p>'
            )
            make_minimal_docx(src, body)

            plan = tmp / "plan.json"
            plan.write_text(json.dumps({
                "operations": [
                    {"section_break": "[[SEC_1]]"},
                    {"section_break": "[[SEC_2]]"},
                    {"marker": "[[INL_1]]", "kind": "inline", "donor": str(donor_inline), "equation": 1},
                    {"marker": "[[EQ_1]]", "kind": "numbered", "donor": str(donor_tall), "equation": 1},
                    {"marker": "[[INL_TALL]]", "kind": "inline", "donor": str(donor_tall), "equation": 1},
                ],
                "numbering": {"format": "section-dash", "font": "Times New Roman", "layout": "tabs"},
            }), encoding="utf-8")

            out = tmp / "out.docx"
            result = ax.run_apply(src, plan, out)
            self.assertEqual(result["numbers"], ["(2-1)"])
            self.assertEqual(result["hidden_section_breaks"], 2)

            pkg = ax.Package(out)
            # 1. AMEquationSection style has vanish before color FF0000
            styles = ax.parse(pkg.files["word/styles.xml"])
            sec_style = next(s for s in styles if s.get(q("w:styleId")) == "AMEquationSection")
            rpr_children = [xml.QName(c).localname for c in sec_style.find("w:rPr", NS)]
            self.assertEqual(rpr_children, ["vanish", "color"])
            self.assertEqual(sec_style.find("w:rPr/w:color", NS).get(q("w:val")), "FF0000")

            # 2. SEC_1 folded into following normal body paragraph; SEC_2 collapsed before heading (not merged into heading)
            paras = list(pkg.body.findall("w:p", NS))
            sec_paras = [p for p in paras if ax.section_break(p)]
            self.assertEqual(len(sec_paras), 2)
            self.assertIn("正文包含行内公式", ax.context(sec_paras[0]))
            self.assertEqual(ax.context(sec_paras[1]), "")
            sp2 = sec_paras[1].find("w:pPr/w:spacing", NS)
            self.assertEqual(sp2.get(q("w:line")), "20")
            self.assertEqual(sp2.get(q("w:lineRule")), "exact")

            # 3. No tables created for numbered equations; AMDisplayEquation has center=4153, right=8306 and 0 before/after lines
            self.assertEqual(len(pkg.body.findall("w:tbl", NS)), 0)
            disp_style = next(s for s in styles if s.get(q("w:styleId")) == "AMDisplayEquation")
            tabs = [(t.get(q("w:val")), t.get(q("w:pos"))) for t in disp_style.findall("w:pPr/w:tabs/w:tab", NS)]
            self.assertEqual(tabs, [("center", "4153"), ("right", "8306")])
            disp_sp = disp_style.find("w:pPr/w:spacing", NS)
            self.assertEqual(disp_sp.get(q("w:before")), "0")
            self.assertEqual(disp_sp.get(q("w:beforeLines")), "0")
            self.assertEqual(disp_sp.get(q("w:after")), "0")
            self.assertEqual(disp_sp.get(q("w:afterLines")), "0")
            self.assertEqual(disp_sp.get(q("w:line")), "240")
            self.assertEqual(disp_sp.get(q("w:lineRule")), "auto")

            eq_para = next(p for p in paras if ax.numbered(p))
            self.assertEqual(eq_para.find("w:pPr/w:pStyle", NS).get(q("w:val")), "AMDisplayEquation")
            positioned = eq_para.xpath("./w:r/w:ptab", namespaces=NS)
            self.assertEqual([(tab.get(q("w:alignment")), tab.get(q("w:relativeTo"))) for tab in positioned],
                             [("center", "margin"), ("right", "margin")])

            # 4. Inline spacing: normal 15.7pt gets snapToGrid=0 + exact 468 in CT_PPr order; tall 33.45pt keeps auto!
            inl_p = sec_paras[0]
            ppr_names = [xml.QName(c).localname for c in inl_p.find("w:pPr", NS)]
            self.assertEqual(ppr_names, ["snapToGrid", "spacing", "ind"])
            self.assertEqual(inl_p.find("w:pPr/w:snapToGrid", NS).get(q("w:val")), "0")
            self.assertEqual(inl_p.find("w:pPr/w:spacing", NS).get(q("w:line")), "468")
            self.assertEqual(inl_p.find("w:pPr/w:spacing", NS).get(q("w:lineRule")), "exact")

            tall_p = next(p for p in paras if "含高分式" in ax.context(p))
            self.assertEqual(tall_p.find("w:pPr/w:snapToGrid", NS).get(q("w:val")), "0")
            self.assertEqual(tall_p.find("w:pPr/w:spacing", NS).get(q("w:lineRule")), "auto")

            # 5. list recognizes all 3 equations cleanly
            listed = ax.run_list(out)
            self.assertEqual([item["kind"] for item in listed], ["inline", "numbered", "inline"])
            self.assertEqual(listed[1]["number"], "(2-1)")

    def test_residual_visible_section_break_and_legacy_table_unwrap(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            donor = tmp / "donor.docx"
            make_donor_docx(donor, height_pt="15.7", dya_orig="314", pos="-10")
            # Build a doc with a broken visible AMEquationSection style + merged residual section break + legacy 3-col table
            broken_styles = (
                '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style>'
                '<w:style w:type="character" w:default="1" w:styleId="a0"><w:name w:val="Default Paragraph Font"/></w:style>'
                '<w:style w:type="character" w:customStyle="1" w:styleId="AMEquationSection">'
                '<w:name w:val="AMEquationSection"/><w:basedOn w:val="a0"/></w:style>'
                '</w:styles>'
            )
            body = (
                '<w:p>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> MACROBUTTON AMEditEquationSection2 Equation Section (Next)</w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> SEQ AMEqn \\r \\h \\* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> SEQ AMSec \\h \\* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '</w:p>'
                '<w:p><w:r><w:t>后续正文段落。</w:t></w:r></w:p>'
                '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr>'
                '<w:tr>'
                '<w:tc><w:p/></w:tc>'
                '<w:tc><w:p><w:r><w:t>[[EQ_LEGACY]]</w:t></w:r></w:p></w:tc>'
                '<w:tc><w:p>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> MACROBUTTON AMMPlaceRM \\* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> SEQ AMEqn \\h \\* MERGEFORMAT </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '<w:r><w:instrText>(</w:instrText></w:r>'
                '<w:fldSimple w:instr=" SEQ AMSec \\c \\* Arabic \\* MERGEFORMAT "><w:r><w:instrText>1</w:instrText></w:r></w:fldSimple>'
                '<w:r><w:instrText>-</w:instrText></w:r>'
                '<w:fldSimple w:instr=" SEQ AMEqn \\c \\* Arabic \\* MERGEFORMAT "><w:r><w:instrText>1</w:instrText></w:r></w:fldSimple>'
                '<w:r><w:instrText>)</w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                '</w:p></w:tc>'
                '</w:tr></w:tbl>'
            )
            src = tmp / "legacy.docx"
            make_minimal_docx(src, body, styles_xml=broken_styles)
            # Inject an actual AxMath equation inside the legacy middle cell first via inline op
            mid = tmp / "legacy_with_eq.docx"
            p1 = tmp / "p1.json"
            p1.write_text(json.dumps({
                "operations": [{"marker": "[[EQ_LEGACY]]", "kind": "inline", "donor": str(donor), "equation": 1}],
                "hide_section_breaks": False,
                "inline_spacing": "off",
            }), encoding="utf-8")
            ax.run_apply(src, p1, mid)

            # Now run cleanup + layout: tabs!
            out = tmp / "cleaned.docx"
            p2 = tmp / "p2.json"
            p2.write_text(json.dumps({
                "numbering": {"layout": "tabs"},
                "hide_section_breaks": True,
            }), encoding="utf-8")
            res = ax.run_apply(mid, p2, out)
            self.assertEqual(res["hidden_section_breaks"], 1)
            pkg = ax.Package(out)
            # Legacy table unwrapped to 0 tables!
            self.assertEqual(len(pkg.body.findall("w:tbl", NS)), 0)
            # Residual merged section break split & styled with AMEquationSection + folded into body para!
            sec_p = next(p for p in pkg.body.findall("w:p", NS) if ax.section_break(p))
            self.assertIn("后续正文段落", ax.context(sec_p))
            label_runs = [r for r in sec_p.findall("w:r", NS)
                          if r.find("w:rPr/w:rStyle", NS) is not None
                          and r.find("w:rPr/w:rStyle", NS).get(q("w:val")) == "AMEquationSection"]
            self.assertEqual(len(label_runs), 1)
            self.assertEqual(label_runs[0].find("w:instrText", NS).text, "Equation Section (Next)")
            # AMEquationSection style repaired with vanish + FF0000
            styles = ax.parse(pkg.files["word/styles.xml"])
            sec_style = next(s for s in styles if s.get(q("w:styleId")) == "AMEquationSection")
            self.assertIsNotNone(sec_style.find("w:rPr/w:vanish", NS))
            self.assertEqual(sec_style.find("w:rPr/w:color", NS).get(q("w:val")), "FF0000")

    def test_inline_section_break_and_multi_section_tabs(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            donor = tmp / "donor.docx"
            make_donor_docx(donor, height_pt="18.0", dya_orig="360", pos="-10")
            body = (
                '<w:p><w:r><w:t>[[SEC_INLINE]]第一章正文。</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>[[EQ_PORTRAIT]]</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:sectPr>'
                '<w:pgSz w:w="11906" w:h="16838"/>'
                '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:gutter="0"/>'
                '</w:sectPr></w:pPr></w:p>'
                '<w:p><w:r><w:t>[[EQ_LANDSCAPE]]</w:t></w:r></w:p>'
            )
            landscape_sect = (
                '<w:sectPr>'
                '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
                '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:gutter="0"/>'
                '</w:sectPr>'
            )
            src = tmp / "multisec.docx"
            make_minimal_docx(src, body, sect_xml=landscape_sect)
            plan = tmp / "plan.json"
            plan.write_text(json.dumps({
                "operations": [
                    {"section_break": "[[SEC_INLINE]]"},
                    {"marker": "[[EQ_PORTRAIT]]", "kind": "numbered", "donor": str(donor), "equation": 1},
                    {"marker": "[[EQ_LANDSCAPE]]", "kind": "display", "donor": str(donor), "equation": 1},
                ],
                "numbering": {"format": "section-dot", "font": "Times New Roman", "layout": "tabs"},
            }), encoding="utf-8")
            out = tmp / "out.docx"
            res = ax.run_apply(src, plan, out)
            self.assertEqual(res["numbers"], ["(1.1)"])
            pkg = ax.Package(out)
            paras = list(pkg.body.findall("w:p", NS))
            self.assertTrue(ax.section_break(paras[0]))
            self.assertEqual(ax.context(paras[0]), "第一章正文。")
            # Portrait uses AMDisplayEquation style tabs (4153, 8306); landscape overrides to (6979, 13958)
            styles = ax.parse(pkg.files["word/styles.xml"])
            disp_style = next(s for s in styles if s.get(q("w:styleId")) == "AMDisplayEquation")
            st_tabs = [(t.get(q("w:val")), t.get(q("w:pos"))) for t in disp_style.findall("w:pPr/w:tabs/w:tab", NS)]
            self.assertEqual(st_tabs, [("center", "4153"), ("right", "8306")])
            land_tabs = [(t.get(q("w:val")), t.get(q("w:pos"))) for t in paras[3].findall("w:pPr/w:tabs/w:tab", NS)]
            self.assertIn(("center", "6979"), land_tabs)
            self.assertIn(("right", "13958"), land_tabs)

            # Explicit display_spacing override works when declared
            out2 = tmp / "out_spaced.docx"
            plan2 = tmp / "plan2.json"
            plan2.write_text(json.dumps({
                "display_spacing": {"before_lines": 0.5, "after_pt": 6},
            }), encoding="utf-8")
            ax.run_apply(out, plan2, out2)
            pkg2 = ax.Package(out2)
            styles2 = ax.parse(pkg2.files["word/styles.xml"])
            disp2 = next(s for s in styles2 if s.get(q("w:styleId")) == "AMDisplayEquation")
            sp2 = disp2.find("w:pPr/w:spacing", NS)
            self.assertEqual(sp2.get(q("w:beforeLines")), "50")
            self.assertEqual(sp2.get(q("w:after")), "120")
            self.assertIsNone(sp2.get(q("w:afterLines")))


    def test_multiple_inline_markers_on_one_run(self):
        with tempfile.TemporaryDirectory() as folder:
            directory = Path(folder)
            source, donor, out = (directory / name for name in ("src.docx", "donor.docx", "out.docx"))
            make_donor_docx(donor)
            make_minimal_docx(source, "<w:p><w:r><w:t>[[SEC]]A[[LEFT]]B[[RIGHT]]C</w:t></w:r></w:p>")
            p = directory / "plan.json"
            p.write_text(json.dumps([
                {"section_break": "[[SEC]]"},
                {"marker": "[[LEFT]]", "kind": "inline", "donor": "donor.docx", "equation": 1},
                {"marker": "[[RIGHT]]", "kind": "inline", "donor": "donor.docx", "equation": 1},
            ]), encoding="utf-8")
            ax.run_apply(source, p, out)
            result = ax.Package(out)
            paragraph = result.body.find("w:p", NS)
            self.assertTrue(ax.section_break(paragraph))
            self.assertEqual(ax.context(paragraph), "ABC")
            self.assertEqual(len(result.equations()), 2)

    def test_new_formula_plan_verifies_ole_round_trip(self):
        from unittest.mock import patch

        with tempfile.TemporaryDirectory() as folder:
            directory = Path(folder)
            source, donor, out = (directory / name for name in ("src.docx", "donor.docx", "out.docx"))
            make_donor_docx(donor)
            make_minimal_docx(source, "<w:p><w:r><w:t>Text [[MARK]].</w:t></w:r></w:p>")
            p = directory / "plan.json"
            p.write_text(json.dumps([{"marker": "[[MARK]]", "kind": "inline",
                                      "tex": r"\int_0^1 x^2\,\mathrm{d}x=\frac13"}]), encoding="utf-8")
            raw = r"$$\int_0^1{x^2}\,\text{d}x=\frac{1}{3}$$"
            with patch.object(ax, "registered_axmath", return_value=True), \
                 patch("axmath_ole.generate_objects", return_value=(donor.read_bytes(), [])) as gen, \
                 patch("axmath_ole.export_objects", return_value=([raw], [])) as exporter:
                ax.run_apply(source, p, out)
                self.assertIn("{x^2}", gen.call_args.args[0][0]["tex"])
                self.assertTrue(exporter.called)
                self.assertEqual(len(ax.Package(out).equations()), 1)
                exporter.return_value = ([r"$$\int_0^1{x}^2\,\text{d}x=\frac{1}{3}$$"], [])
                rejected = directory / "rejected.docx"
                with self.assertRaisesRegex(ValueError, "outside"):
                    ax.run_apply(source, p, rejected)
                self.assertFalse(rejected.exists())

    def test_tall_replacement_relaxes_existing_exact_spacing(self):
        with tempfile.TemporaryDirectory() as folder:
            directory = Path(folder)
            source, donor, out = (directory / name for name in ("src.docx", "donor.docx", "out.docx"))
            make_donor_docx(donor, height_pt="36", dya_orig="720")
            make_minimal_docx(
                source, '<w:p><w:pPr><w:spacing w:line="312" w:lineRule="exact"/></w:pPr>'
                        '<w:r><w:t>Inline [[MARK]].</w:t></w:r></w:p>',
            )
            p = directory / "plan.json"
            p.write_text(json.dumps([{"marker": "[[MARK]]", "kind": "inline",
                                      "donor": "donor.docx", "equation": 1}]), encoding="utf-8")
            ax.run_apply(source, p, out)
            result = ax.Package(out)
            spacing = result.body.find("w:p/w:pPr/w:spacing", NS)
            self.assertEqual(spacing.get(q("w:lineRule")), "atLeast")
            self.assertEqual(spacing.get(q("w:line")), "312")

if __name__ == "__main__":
    unittest.main()
