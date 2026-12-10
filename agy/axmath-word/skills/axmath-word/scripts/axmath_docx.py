"""Insert and replace editable AxMath OLE equations in a DOCX copy, offline."""
import argparse
from copy import deepcopy
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import hashlib
import json
import os
import posixpath
import re
import sys
import tempfile
import uuid
import zipfile

from lxml import etree as xml

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "cust": "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}
MAIN = "word/document.xml"
RELS = "word/_rels/document.xml.rels"
TYPES = "[Content_Types].xml"
PROGID = "Equation.AxMath"
CONTINUOUS = "continuous"
DOT = "section-dot"
DASH = "section-dash"
SEPARATORS = {DOT: ".", DASH: "-"}
AX_LAYOUT = "AxMath equation"
AXMATH_FORMATS = {CONTINUOUS: "(#E1)", DOT: "(#S1.#E1)", DASH: "(#S1-#E1)"}
RESET = re.compile(r"\\r(?:\s+(-?\d+))?(?=\s|$)", re.I)
AX_MARK = "AMMPlaceRM"
DISPLAY = "AMDisplayEquation"
SECTION_STYLE = "AMEquationSection"
SEQUENCE = re.compile(r"\s*SEQ\s+(AMEqn|AMSec|AMChap)\b(.*)", re.I)
SHAPE_HEIGHT_PT = re.compile(r"(?:^|;)\s*height\s*:\s*([0-9]+(?:\.[0-9]+)?)\s*pt\b", re.I)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
PPR_ORDER = (
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
)
PPR_RANK = {name: index for index, name in enumerate(PPR_ORDER)}
RPR_ORDER = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
)
RPR_RANK = {name: index for index, name in enumerate(RPR_ORDER)}
STYLE_ORDER = (
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority",
    "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose",
    "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr",
)
STYLE_RANK = {name: index for index, name in enumerate(STYLE_ORDER)}
DISPLAY_CLEANABLE_PPR = {"pStyle", "jc", "ind", "spacing", "tabs", "snapToGrid", "rPr"}
INLINE_SPACING_MODES = ("preserve", "all", "off")
LAYOUT_MODES = ("tabs", "responsive")


def q(tag):
    prefix, local = tag.split(":")
    return f"{{{NS[prefix]}}}{local}"


def node(tag, **attributes):
    return xml.Element(q(tag), {q(f"w:{key}"): value for key, value in attributes.items()})


def find(element, path):
    return element.find(path, NS)


def search(element, path):
    return element.xpath(path, namespaces=NS)


def parse(data):
    return xml.fromstring(data, xml.XMLParser(resolve_entities=False, no_network=True))


def serialize(element):
    return xml.tostring(element, encoding="UTF-8", xml_declaration=True, standalone=True)


def serial_code(value):
    value = " ".join(value.split())
    if AX_MARK in value:
        match = re.search(r"\bSEQ\s+AM(?:Eqn|Sec|Chap)\b", value, re.I)
        if match:
            value = value[match.start():]
    return SEQUENCE.match(value)


def field_code(element):
    return element.get(q("w:instr"), "") if element.tag == q("w:fldSimple") else (element.text or "")


def numbered(paragraph):
    codes = search(paragraph, "./w:r/w:instrText/text()|./w:fldSimple/@w:instr")
    return any(AX_MARK in code for code in codes) and any(
        (match := serial_code(code)) is not None and re.search(r"\\c(?=\s|$)", match.group(2), re.I)
        for code in codes
    )


def kind_of(paragraph):
    if number_paragraph(paragraph) is not None:
        return "numbered"
    style = find(paragraph, "w:pPr/w:pStyle")
    return "display" if style is not None and style.get(q("w:val")) == DISPLAY else "inline"


@dataclass
class Asset:
    run: object
    preview: bytes
    embedding: bytes
    image_ext: str
    image_type: str
    embedding_type: str
    shape_type: object


def object_parts(run):
    obj = find(run, "w:object")
    shape = find(obj, "v:shape") if obj is not None else None
    ole = find(obj, "o:OLEObject") if obj is not None else None
    image = find(shape, "v:imagedata") if shape is not None else None
    if ole is None or image is None or ole.get("Type") != "Embed" or ole.get("ProgID") != PROGID:
        raise ValueError("Requires an embedded AxMath object with a VML preview.")
    return obj, shape, ole, image


class Package:
    def __init__(self, path):
        with zipfile.ZipFile(path) as archive:
            names = [name for name in archive.namelist() if not name.endswith("/")]
            if len(set(names)) != len(names):
                raise ValueError("Duplicate DOCX part names.")
            self.files = {name: archive.read(name) for name in names}
        self.doc = parse(self.files[MAIN])
        self.body = find(self.doc, "w:body")
        self.rels = parse(self.files[RELS])
        self.types = parse(self.files[TYPES])
        self.unused_ids = set()
        self.rids = {rel.get("Id") for rel in self.rels}
        self.shape_ids = set(search(self.doc, ".//v:shape/@id"))
        self.object_ids = set(search(self.doc, ".//o:OLEObject/@ObjectID"))
        self.next_id = 1
        self.next_shape = 1025
        self.next_object = 1850000000

    def equations(self):
        return self.body.xpath(".//w:p/w:r[w:object/o:OLEObject[@ProgID=$prog and @Type='Embed']]",
                               namespaces=NS, prog=PROGID)

    def target(self, rid, role):
        rel = next((rel for rel in self.rels if rel.get("Id") == rid), None)
        if (rel is None or rel.get("Type") != NS["r"] + "/" + role
                or rel.get("TargetMode") == "External"):
            raise ValueError(f"Unexpected {role} relationship {rid}.")
        return relative_part(MAIN, rel.get("Target"))

    def content_type(self, part):
        for item in self.types:
            if item.get("PartName") == "/" + part:
                return item.get("ContentType")
        for item in self.types:
            if item.get("Extension", "").lower() == PurePosixPath(part).suffix[1:].lower():
                return item.get("ContentType")
        raise ValueError(f"Missing content type for {part}.")

    def asset(self, run):
        obj, shape, ole, image = object_parts(run)
        preview = self.target(image.get(q("r:id")), "image")
        embedding = self.target(ole.get(q("r:id")), "oleObject")
        shape_id = shape.get("type", "").removeprefix("#")
        shape_type = next(
            (item for item in self.doc.iter(q("v:shapetype")) if item.get("id") == shape_id), None
        )
        if shape_type is None:
            raise ValueError("Generated AxMath object lacks its VML shape definition.")
        preview_data, embedding_data = self.files[preview], self.files[embedding]
        if not preview_data or not embedding_data.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
            raise ValueError("The donor is missing an OLE container or preview.")
        formula_run = node("w:r")
        properties = find(run, "w:rPr")
        if properties is not None:
            formula_run.append(deepcopy(properties))
        formula_run.append(deepcopy(obj))
        return Asset(formula_run, preview_data, embedding_data,
                     PurePosixPath(preview).suffix[1:], self.content_type(preview),
                     self.content_type(embedding), deepcopy(shape_type))

    def add_part(self, folder, ext, role, content_type, payload):
        part = f"word/{folder}/axmath_{uuid.uuid4().hex}.{ext}"
        extension_entries = [item for item in self.types if item.get("Extension", "").lower() == ext]
        if not extension_entries:
            self.types.insert(0, xml.Element(q("ct:Default"), Extension=ext, ContentType=content_type))
        elif extension_entries[0].get("ContentType") != content_type:
            xml.SubElement(self.types, q("ct:Override"), PartName="/" + part, ContentType=content_type)
        self.files[part] = payload
        while f"rId{self.next_id}" in self.rids:
            self.next_id += 1
        rid = f"rId{self.next_id}"
        self.rids.add(rid)
        xml.SubElement(self.rels, q("rel:Relationship"), Id=rid, Type=NS["r"] + "/" + role,
                       Target=part.removeprefix("word/"))
        return rid

    def put(self, asset, old=None):
        run = deepcopy(asset.run) if old is None else old
        src_obj, src_shape, _, _ = object_parts(asset.run)
        obj, shape, ole, image = object_parts(run)
        for attr in ("dxaOrig", "dyaOrig"):
            key = q("w:" + attr)
            if key in src_obj.attrib:
                obj.set(key, src_obj.get(key))
            else:
                obj.attrib.pop(key, None)
        shape.set("style", src_shape.get("style"))
        if old is not None:
            self.unused_ids.update((ole.get(q("r:id")), image.get(q("r:id"))))
            properties = find(run, "w:rPr")
            position = find(run, "w:rPr/w:position")
            if position is not None:
                properties.remove(position)
            generated = find(asset.run, "w:rPr/w:position")
            if generated is not None:
                if properties is None:
                    properties = node("w:rPr")
                    run.insert(0, properties)
                following = {"sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
                             "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
                             "specVanish", "oMath", "rPrChange"}
                successor = next((child for child in properties
                                  if xml.QName(child).localname in following), None)
                if successor is None:
                    properties.append(deepcopy(generated))
                else:
                    successor.addprevious(deepcopy(generated))
        else:
            obj.attrib.pop(q("w14:anchorId"), None)
            while f"_x0000_i{self.next_shape}" in self.shape_ids:
                self.next_shape += 1
            shape_id = f"_x0000_i{self.next_shape}"
            self.shape_ids.add(shape_id)
            shape.set("id", shape_id)
            ole.set("ShapeID", shape_id)
            while f"_{self.next_object}" in self.object_ids:
                self.next_object += 1
            object_id = f"_{self.next_object}"
            self.object_ids.add(object_id)
            ole.set("ObjectID", object_id)
            for item in obj.findall("v:shapetype", NS):
                obj.remove(item)
            definition = deepcopy(asset.shape_type)
            definition.set("id", "AxMathShape" + str(self.next_shape))
            shape.set("type", "#" + definition.get("id"))
            obj.insert(obj.index(shape), definition)
        image.set(q("r:id"), self.add_part("media", asset.image_ext, "image",
                                          asset.image_type, asset.preview))
        ole.set(q("r:id"), self.add_part("embeddings", "bin", "oleObject",
                                        asset.embedding_type, asset.embedding))
        return run

    def clean_replaced_assets(self):
        referenced = {value for item in self.doc.iter() for key, value in item.items()
                      if key.startswith("{" + NS["r"] + "}")}
        targets = set()
        for rel in list(self.rels):
            if rel.get("Id") in self.unused_ids - referenced:
                targets.add(relative_part(MAIN, rel.get("Target")))
                self.rels.remove(rel)
        if not targets:
            return
        for name, data in self.files.items():
            if not name.endswith(".rels"):
                continue
            owner = "" if name == "_rels/.rels" else name.replace("/_rels/", "/")[:-5]
            rels = self.rels if name == RELS else parse(data)
            for rel in rels:
                if rel.get("TargetMode") != "External":
                    targets.discard(relative_part(owner, rel.get("Target")))
        for target in targets:
            self.files.pop(target, None)
            for item in list(self.types):
                if item.get("PartName") == "/" + target:
                    self.types.remove(item)

    def save(self, output):
        self.clean_replaced_assets()
        self.files.update({MAIN: serialize(self.doc), RELS: serialize(self.rels),
                           TYPES: serialize(self.types)})
        with tempfile.TemporaryDirectory(dir=output.parent, prefix=".axmath-") as temp:
            pending = Path(temp) / "result.docx"
            with zipfile.ZipFile(pending, "w", compression=zipfile.ZIP_DEFLATED) as zipout:
                for name, data in self.files.items():
                    zipout.writestr(name, data)
            os.link(pending, output)


def relative_part(owner, target):
    if target.startswith("/"):
        return target[1:]
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))


def run_text(text, tag="w:t"):
    run = node("w:r")
    child = node(tag)
    child.text = text
    if text.strip() != text:
        child.set(XML_SPACE, "preserve")
    run.append(child)
    return run


def run_child(tag, **attributes):
    run = node("w:r")
    run.append(node(tag, **attributes))
    return run


def marker_span(paragraph, marker):
    """Locate plain text runs while leaving fields, drawings and wrappers intact."""
    group = []
    for child in list(paragraph) + [None]:
        if child is not None and child.tag == q("w:r") and (
            all(element.tag in {q("w:rPr"), q("w:t")} for element in child)
            and len(child.findall("w:t", NS)) == 1
        ):
            item = find(child, "w:t")
            if item.text:
                group.append(item)
            continue
        if group:
            text = "".join(item.text for item in group)
            offset = text.find(marker)
            while offset >= 0:
                next_offset = offset + len(marker)
                cursor = 0
                span = []
                for item in group:
                    end = cursor + len(item.text)
                    if cursor < next_offset and end > offset:
                        span.append((item, max(0, offset - cursor), min(end, next_offset) - cursor))
                    cursor = end
                yield span
                offset = text.find(marker, offset + 1)
            group = []


def set_ordered_child(parent, element, rank_map):
    local = xml.QName(element).localname
    for existing in list(parent):
        if xml.QName(existing).localname == local:
            parent.remove(existing)
    rank = rank_map.get(local, len(rank_map))
    for child in parent:
        if rank_map.get(xml.QName(child).localname, len(rank_map)) > rank:
            child.addprevious(element)
            return element
    parent.append(element)
    return element


def ensure_ppr(paragraph):
    props = find(paragraph, "w:pPr")
    if props is None:
        props = node("w:pPr")
        paragraph.insert(0, props)
    return props


def ensure_rpr(run):
    props = find(run, "w:rPr")
    if props is None:
        props = node("w:rPr")
        run.insert(0, props)
    return props


def replace_marker_runs(span, runs):
    first, start, _ = span[0]
    last, _, end = span[-1]
    first_run = first.getparent()
    prefix, suffix = first.text[:start], last.text[end:]
    last_run = deepcopy(last.getparent())
    tail = find(last_run, "w:t")
    tail.text = suffix
    if suffix:
        tail.set(XML_SPACE, "preserve")
    anchor = first_run
    for inserted in runs:
        anchor.addprevious(inserted)
    if prefix:
        first.text = prefix
        first.set(XML_SPACE, "preserve")
        runs[0].addprevious(first_run)
    if suffix:
        runs[-1].addnext(last_run)
    for item, _, _ in span:
        old = item.getparent()
        if old is not first_run or not prefix:
            old.getparent().remove(old)
    return runs


def replace_marker(span, run):
    return replace_marker_runs(span, [run])[0]


def gutter_at_top(package):
    settings_data = package.files.get("word/settings.xml")
    if not settings_data:
        return False
    settings = parse(settings_data)
    flag = find(settings, "w:gutterAtTop")
    if flag is None:
        return False
    val = flag.get(q("w:val"))
    return val is None or val.lower() not in ("0", "false", "off")


def active_sect_pr(package, paragraph):
    top = paragraph
    while top is not None and top.getparent() is not package.body:
        top = top.getparent()
    cursor = top
    while cursor is not None:
        if cursor.tag == q("w:p"):
            sect = find(cursor, "w:pPr/w:sectPr")
            if sect is not None:
                return sect
        cursor = cursor.getnext()
    return find(package.body, "w:sectPr")


def section_text_width(package, paragraph=None):
    sect = active_sect_pr(package, paragraph) if paragraph is not None else find(package.body, "w:sectPr")
    if sect is None:
        return 8306
    pg_sz = find(sect, "w:pgSz")
    pg_mar = find(sect, "w:pgMar")
    page_w = int(pg_sz.get(q("w:w"), "11906")) if pg_sz is not None else 11906
    left = int(pg_mar.get(q("w:left"), "1800")) if pg_mar is not None else 1800
    right = int(pg_mar.get(q("w:right"), "1800")) if pg_mar is not None else 1800
    gutter = 0 if gutter_at_top(package) else (int(pg_mar.get(q("w:gutter"), "0")) if pg_mar is not None else 0)
    width = page_w - left - right - gutter
    cols = find(sect, "w:cols")
    if cols is not None:
        num = int(cols.get(q("w:num"), "1") or "1")
        if num > 1:
            equal = cols.get(q("w:equalWidth"))
            if equal is None or equal.lower() not in ("0", "false"):
                space = int(cols.get(q("w:space"), "720") or "720")
                width = (width - space * (num - 1)) // num
            else:
                first_col = find(cols, "w:col")
                if first_col is not None and first_col.get(q("w:w")):
                    width = int(first_col.get(q("w:w")))
    return max(width, 2000)


def section_tabs(package, paragraph=None):
    width = section_text_width(package, paragraph)
    return width // 2, width


def build_tabs_element(center_pos, right_pos, clear_positions=()):
    tabs = node("w:tabs")
    for pos in clear_positions:
        if pos not in (center_pos, right_pos):
            tabs.append(node("w:tab", val="clear", pos=str(pos)))
    tabs.append(node("w:tab", val="center", pos=str(center_pos)))
    tabs.append(node("w:tab", val="right", pos=str(right_pos)))
    return tabs


def ensure_style(package, name, kind):
    part = "word/styles.xml"
    styles = parse(package.files[part])
    style = next((item for item in styles if item.get(q("w:styleId")) == name), None)
    if style is None:
        style = node("w:style", type=kind, styleId=name, customStyle="1")
        style.append(node("w:name", val=name))
        default = next((item.get(q("w:styleId")) for item in styles
                        if item.get(q("w:type")) == kind and item.get(q("w:default")) == "1"), None)
        if default:
            style.append(node("w:basedOn", val=default))
        styles.append(style)
        package.files[part] = serialize(styles)
    return style


def ensure_section_style(package):
    part = "word/styles.xml"
    styles = parse(package.files[part])
    style = next((item for item in styles if item.get(q("w:styleId")) == SECTION_STYLE), None)
    if style is None:
        style = node("w:style", type="character", styleId=SECTION_STYLE, customStyle="1")
        style.append(node("w:name", val=SECTION_STYLE))
        default = next((item.get(q("w:styleId")) for item in styles
                        if item.get(q("w:type")) == "character" and item.get(q("w:default")) == "1"), None)
        if default:
            style.append(node("w:basedOn", val=default))
        styles.append(style)
    rpr = find(style, "w:rPr")
    if rpr is None:
        rpr = node("w:rPr")
        set_ordered_child(style, rpr, STYLE_RANK)
    set_ordered_child(rpr, node("w:vanish"), RPR_RANK)
    if find(rpr, "w:color") is None:
        set_ordered_child(rpr, node("w:color", val="FF0000"), RPR_RANK)
    package.files[part] = serialize(styles)


def build_display_spacing(display_spacing=None):
    attrs = {"line": "240", "lineRule": "auto"}
    if not display_spacing:
        attrs.update(before="0", beforeLines="0", after="0", afterLines="0")
        return node("w:spacing", **attrs)
    if "before_lines" in display_spacing:
        lines = display_spacing["before_lines"]
        attrs["beforeLines"] = str(round(lines * 100))
        attrs["before"] = "0" if lines == 0 else str(round(lines * 312))
    elif "before_pt" in display_spacing:
        attrs["before"] = str(round(display_spacing["before_pt"] * 20))
    else:
        attrs["before"] = "0"
        attrs["beforeLines"] = "0"
    if "after_lines" in display_spacing:
        lines = display_spacing["after_lines"]
        attrs["afterLines"] = str(round(lines * 100))
        attrs["after"] = "0" if lines == 0 else str(round(lines * 312))
    elif "after_pt" in display_spacing:
        attrs["after"] = str(round(display_spacing["after_pt"] * 20))
    else:
        attrs["after"] = "0"
        attrs["afterLines"] = "0"
    return node("w:spacing", **attrs)


def ensure_display_style(package, center_pos=None, right_pos=None, display_spacing=None):
    if center_pos is None or right_pos is None:
        center_pos, right_pos = section_tabs(package)
    part = "word/styles.xml"
    styles = parse(package.files[part])
    default = next((item.get(q("w:styleId")) for item in styles
                    if item.get(q("w:type")) == "paragraph" and item.get(q("w:default")) == "1"), None)
    style = next((item for item in styles if item.get(q("w:styleId")) == DISPLAY), None)
    if style is None:
        style = node("w:style", type="paragraph", styleId=DISPLAY, customStyle="1")
        set_ordered_child(style, node("w:name", val=DISPLAY), STYLE_RANK)
        if default:
            set_ordered_child(style, node("w:basedOn", val=default), STYLE_RANK)
            set_ordered_child(style, node("w:next", val=default), STYLE_RANK)
        styles.append(style)
    elif default and find(style, "w:next") is None:
        set_ordered_child(style, node("w:next", val=default), STYLE_RANK)
    ppr = find(style, "w:pPr")
    if ppr is None:
        ppr = node("w:pPr")
        set_ordered_child(style, ppr, STYLE_RANK)
    set_ordered_child(ppr, build_tabs_element(center_pos, right_pos), PPR_RANK)
    set_ordered_child(ppr, build_display_spacing(display_spacing), PPR_RANK)
    set_ordered_child(ppr, node("w:ind", left="0", right="0", firstLine="0", firstLineChars="0"), PPR_RANK)
    set_ordered_child(ppr, node("w:jc", val="left"), PPR_RANK)
    package.files[part] = serialize(styles)
    return center_pos, right_pos


def display_tab(package, paragraph, alignment):
    section = active_sect_pr(package, paragraph)
    cols = find(section, "w:cols") if section is not None else None
    if cols is not None and int(cols.get(q("w:num"), "1") or "1") > 1:
        return node("w:tab")
    return node("w:ptab", alignment=alignment, relativeTo="margin", leader="none")


def tab_children(run):
    return [child for child in run if child.tag in (q("w:tab"), q("w:ptab"))]


def display_tab_run(package, paragraph, alignment):
    run = node("w:r")
    run.append(display_tab(package, paragraph, alignment))
    return run


def ensure_leading_tab(package, paragraph):
    eq_run = next((child for child in paragraph
                   if child.tag == q("w:r")
                   and find(child, "w:object/o:OLEObject") is not None), None)
    if eq_run is None:
        return
    leading_tabs = [tab for run in list(paragraph)[:paragraph.index(eq_run)]
                    if run.tag == q("w:r") for tab in tab_children(run)]
    centered = display_tab(package, paragraph, "center")
    if leading_tabs:
        leading_tabs[0].getparent().replace(leading_tabs[0], centered)
        for extra in leading_tabs[1:]:
            extra.getparent().remove(extra)
    else:
        eq_run.addprevious(display_tab_run(package, paragraph, "center"))


def apply_tab_layout(package, paragraph, style_tabs=None, display_spacing=None):
    para_tabs = section_tabs(package, paragraph)
    if style_tabs is None:
        style_tabs = ensure_display_style(package, *para_tabs, display_spacing=display_spacing)
    props = ensure_ppr(paragraph)
    for child in list(props):
        if xml.QName(child).localname in ("jc", "ind", "spacing", "tabs", "snapToGrid"):
            props.remove(child)
    set_ordered_child(props, node("w:pStyle", val=DISPLAY), PPR_RANK)
    if para_tabs != style_tabs:
        set_ordered_child(props, build_tabs_element(*para_tabs, clear_positions=style_tabs), PPR_RANK)
    ensure_leading_tab(package, paragraph)
    return style_tabs


def add_display_layout(package, paragraph, style_tabs=None, display_spacing=None):
    props = ensure_ppr(paragraph)
    forbidden = [xml.QName(child).localname for child in props
                 if xml.QName(child).localname not in DISPLAY_CLEANABLE_PPR]
    if forbidden:
        raise ValueError("Use a standalone display marker paragraph without section, list, or frame overrides.")
    return apply_tab_layout(package, paragraph, style_tabs=style_tabs, display_spacing=display_spacing)


def sequence_field(counter):
    field = node("w:fldSimple", instr=f" SEQ {counter} \\c \\* Arabic \\* MERGEFORMAT ")
    field.append(run_text("0", "w:instrText"))
    return field


def complex_field(code):
    return [
        run_child("w:fldChar", fldCharType="begin"),
        run_text(f" {code} ", "w:instrText"),
        run_child("w:fldChar", fldCharType="end"),
    ]


def number_runs(mode):
    runs = [
        run_child("w:fldChar", fldCharType="begin"),
        run_text(f" MACROBUTTON {AX_MARK} \\* MERGEFORMAT ", "w:instrText"),
        *complex_field(r"SEQ AMEqn \h \* MERGEFORMAT"),
        run_text("(", "w:instrText"),
    ]
    if mode in SEPARATORS:
        runs.extend((sequence_field("AMSec"), run_text(SEPARATORS[mode], "w:instrText")))
    runs.extend((sequence_field("AMEqn"), run_text(")", "w:instrText"),
                 run_child("w:fldChar", fldCharType="end")))
    return runs


@dataclass
class NumberFields:
    mode: str
    literals: list
    components: list

    def cached(self):
        digits = [number_cache(field).text for field in self.components]
        if self.mode == CONTINUOUS:
            return f"({digits[0]})"
        return f"({digits[0]}{SEPARATORS[self.mode]}{digits[1]})"

    def visible_runs(self):
        return [element.getparent() for element in self.literals] + [
            number_cache(field).getparent() for field in self.components
        ]


def number_cache(field):
    results = search(field, "./w:r/w:t|./w:r/w:instrText")
    if len(results) != 1:
        raise ValueError("AxMath number has an unsupported field cache.")
    return results[0]


def normalized_components(paragraph):
    # Word expands a simple field with a cached result into five runs on Save As.
    for item in search(paragraph, "./w:r/w:instrText"):
        match = serial_code(field_code(item))
        if match is None or not re.search(r"\\c(?=\s|$)", match.group(2), re.I):
            continue
        code = item.getparent()
        begin, separator = code.getprevious(), code.getnext()
        if begin is None or separator is None:
            continue
        result = separator.getnext()
        end = result.getnext() if result is not None else None
        markers = [
            find(run, "w:fldChar").get(q("w:fldCharType"))
            if run is not None and find(run, "w:fldChar") is not None else None
            for run in (begin, separator, end)
        ]
        if markers != ["begin", "separate", "end"]:
            continue
        cached = search(result, "./w:t|./w:instrText")
        if result.tag != q("w:r") or len(cached) != 1 or len(result) > 2:
            continue
        field = node("w:fldSimple", instr=field_code(item))
        for attr in ("fldLock", "dirty"):
            value = find(begin, "w:fldChar").get(q("w:" + attr))
            if value is not None:
                field.set(q("w:" + attr), value)
        paragraph.insert(paragraph.index(begin), field)
        field.append(result)
        for run in (begin, code, separator, end):
            paragraph.remove(run)



def number_fields(paragraph):
    normalized_components(paragraph)
    components = []
    names = []
    for field in search(paragraph, "./w:fldSimple"):
        match = serial_code(field_code(field))
        if match is None:
            continue
        if not re.fullmatch(r"\s+\\c\s+\\\*\s+Arabic(?:\s+\\\*\s+MERGEFORMAT)?\s*", match.group(2), re.I):
            raise ValueError("AxMath number components must use Arabic digits.")
        names.append(match.group(1).lower())
        components.append(field)
    literals = [item for item in search(paragraph, "./w:r/w:instrText")
                if (item.text or "") in ("(", ")", ".", "-")]
    signs = "".join(item.text for item in literals)
    if names == ["ameqn"] and signs == "()":
        mode = CONTINUOUS
    elif names == ["amsec", "ameqn"] and signs in ("(.)", "(-)"):
        mode = DOT if signs == "(.)" else DASH
    else:
        raise ValueError("Unsupported AxMath number. Expected (n), (section.n), or (section-n).")
    return NumberFields(mode, literals, components)


def legacy_equation_table(equation_paragraph):
    table = next(equation_paragraph.iterancestors(q("w:tbl")), None)
    if table is None:
        return None
    rows = table.findall("w:tr", NS)
    caption = find(table, "w:tblPr/w:tblCaption")
    if caption is not None and caption.get(q("w:val")) == AX_LAYOUT:
        if rows:
            cells = rows[0].findall("w:tc", NS)
            if len(cells) == 3 and equation_paragraph.getparent() is cells[1]:
                return table, cells
        return None
    if len(rows) == 1:
        cells = rows[0].findall("w:tc", NS)
        if len(cells) == 3 and equation_paragraph.getparent() is cells[1]:
            left_p = cells[0].findall("w:p", NS)
            right_p = find(cells[2], "w:p")
            left_empty = all(not context(p) and find(p, ".//w:object") is None for p in left_p)
            if left_empty and not context(equation_paragraph) and right_p is not None and numbered(right_p):
                return table, cells
    return None


def number_paragraph(equation_paragraph):
    legacy = legacy_equation_table(equation_paragraph)
    if legacy is not None:
        _, cells = legacy
        return find(cells[2], "w:p")
    return equation_paragraph if numbered(equation_paragraph) else None


def set_alignment(paragraph, alignment):
    props = ensure_ppr(paragraph)
    set_ordered_child(props, node("w:jc", val=alignment), PPR_RANK)


def unwrap_equation_table(package, equation_paragraph, style_tabs=None, display_spacing=None):
    legacy = legacy_equation_table(equation_paragraph)
    if legacy is None:
        return equation_paragraph, None
    table, cells = legacy
    if table.getparent() is not package.body:
        raise ValueError("Cannot convert a nested legacy equation table to tab-stop layout.")
    right = find(cells[2], "w:p")
    if right is None or not numbered(right):
        raise ValueError("Legacy equation table is missing its right-aligned number paragraph.")
    merged = node("w:p")
    for child in list(equation_paragraph):
        if child.tag != q("w:pPr") and not tab_children(child):
            merged.append(child)
    for child in list(right):
        if child.tag != q("w:pPr") and not tab_children(child):
            merged.append(child)
    table.addprevious(merged)
    package.body.remove(table)
    format_tab_display(package, merged, style_tabs=style_tabs, display_spacing=display_spacing)
    return merged, right


def format_tab_display(package, paragraph, style_tabs=None, display_spacing=None):
    if legacy_equation_table(paragraph) is not None:
        return unwrap_equation_table(package, paragraph, style_tabs=style_tabs, display_spacing=display_spacing)
    if paragraph.getparent() is not package.body:
        return paragraph, None
    if numbered(paragraph):
        marker = next((item for item in search(paragraph, "./w:r/w:instrText")
                       if AX_MARK in (item.text or "")), None)
        if marker is not None:
            begin = marker.getparent().getprevious()
            if begin is not None and find(begin, "w:fldChar") is not None:
                prev = begin.getprevious()
                tabs = tab_children(prev) if prev is not None and prev.tag == q("w:r") else []
                right = display_tab(package, paragraph, "right")
                if tabs:
                    prev.replace(tabs[-1], right)
                else:
                    begin.addprevious(display_tab_run(package, paragraph, "right"))
    apply_tab_layout(package, paragraph, style_tabs=style_tabs, display_spacing=display_spacing)
    return paragraph, None


def section_marker_runs(*, initial=False):
    label = run_text("Equation Chapter 1 Section 1" if initial else "Equation Section (Next)", "w:instrText")
    props = node("w:rPr")
    props.append(node("w:rStyle", val=SECTION_STYLE))
    label.insert(0, props)
    runs = [
        run_child("w:fldChar", fldCharType="begin"),
        run_text(r" MACROBUTTON AMEditEquationSection2 ", "w:instrText"),
        label,
        *complex_field(r"SEQ AMEqn \r \h \* MERGEFORMAT"),
        *complex_field(r"SEQ AMSec \r 1 \h \* MERGEFORMAT" if initial else r"SEQ AMSec \h \* MERGEFORMAT"),
    ]
    if initial:
        runs.extend(complex_field(r"SEQ AMChap \r 1 \h \* MERGEFORMAT"))
    runs.append(run_child("w:fldChar", fldCharType="end"))
    return runs


def section_marker(paragraph, *, initial=False):
    paragraph.extend(section_marker_runs(initial=initial))


def section_break(paragraph):
    return any("AMEditEquationSection2" in (value or "") for value in
               search(paragraph, "./w:r/w:instrText/text()"))


def parse_styles_index(package):
    styles = parse(package.files["word/styles.xml"])
    by_id = {item.get(q("w:styleId")): item for item in styles if item.get(q("w:styleId"))}
    default_para = next((item.get(q("w:styleId")) for item in styles
                         if item.get(q("w:type")) == "paragraph" and item.get(q("w:default")) == "1"), None)
    return styles, by_id, default_para


def is_heading_paragraph(by_id, paragraph):
    if find(paragraph, "w:pPr/w:outlineLvl") is not None:
        return True
    style_el = find(paragraph, "w:pPr/w:pStyle")
    style_id = style_el.get(q("w:val")) if style_el is not None else None
    visited = set()
    while style_id and style_id not in visited and style_id in by_id:
        visited.add(style_id)
        style = by_id[style_id]
        if find(style, "w:pPr/w:outlineLvl") is not None:
            return True
        name_el = find(style, "w:name")
        name_val = (name_el.get(q("w:val")) or "").lower() if name_el is not None else ""
        if name_val.startswith("heading ") or name_val.startswith("toc ") or name_val.startswith("标题"):
            return True
        based = find(style, "w:basedOn")
        style_id = based.get(q("w:val")) if based is not None else None
    return False


def normalize_section_break_runs(paragraph):
    depth = 0
    in_section_field = False
    section_depth = 0
    for child in list(paragraph):
        if child.tag != q("w:r"):
            continue
        fld = find(child, "w:fldChar")
        if fld is not None:
            ftype = fld.get(q("w:fldCharType"))
            if ftype == "begin":
                depth += 1
            elif ftype == "end":
                if in_section_field and depth == section_depth:
                    in_section_field = False
                    section_depth = 0
                depth = max(0, depth - 1)
            continue
        instr = find(child, "w:instrText")
        text_el = find(child, "w:t")
        if instr is not None and "AMEditEquationSection2" in (instr.text or ""):
            in_section_field = True
            section_depth = depth
            raw = instr.text or ""
            match = re.search(r"AMEditEquationSection2\s+(.+)$", raw)
            if match and match.group(1).strip():
                prefix_end = match.start(1)
                instr.text = raw[:prefix_end]
                instr.set(XML_SPACE, "preserve")
                label_run = run_text(match.group(1), "w:instrText")
                label_rpr = ensure_rpr(label_run)
                set_ordered_child(label_rpr, node("w:rStyle", val=SECTION_STYLE), RPR_RANK)
                child.addnext(label_run)
            continue
        if not in_section_field:
            continue
        rpr = find(child, "w:rPr")
        if rpr is not None:
            vanish = find(rpr, "w:vanish")
            if vanish is not None and (vanish.get(q("w:val")) or "").lower() in ("0", "false", "off"):
                rpr.remove(vanish)
        if depth == section_depth:
            content = (instr.text if instr is not None else (text_el.text if text_el is not None else "")) or ""
            stripped = content.strip()
            if stripped and not stripped.upper().startswith("SEQ "):
                rpr = ensure_rpr(child)
                set_ordered_child(rpr, node("w:rStyle", val=SECTION_STYLE), RPR_RANK)
                color = find(rpr, "w:color")
                if color is not None:
                    rpr.remove(color)


def is_standalone_section_break(paragraph):
    if paragraph.getparent() is None or paragraph.getparent().tag != q("w:body"):
        return False
    if not section_break(paragraph) or numbered(paragraph):
        return False
    if any(child.tag not in {q("w:pPr"), q("w:r")} for child in paragraph):
        return False
    if any(find(paragraph, path) is not None for path in (
        "w:pPr/w:sectPr", "w:pPr/w:pageBreakBefore",
        ".//w:object", ".//w:drawing", ".//w:pict", ".//w:br", ".//w:bookmarkStart", ".//w:bookmarkEnd"
    )):
        return False
    # Ignore any text inside MACROBUTTON AMEditEquationSection2; check if outside visible text exists
    depth = 0
    for child in paragraph:
        if child.tag != q("w:r"):
            continue
        fld = find(child, "w:fldChar")
        if fld is not None:
            ftype = fld.get(q("w:fldCharType"))
            if ftype == "begin":
                depth += 1
            elif ftype == "end":
                depth = max(0, depth - 1)
            continue
        if depth == 0 and any((el.text or "").strip() for el in child.findall("w:t", NS)):
            return False
    return True


def hide_section_breaks(package):
    styles, by_id, _ = parse_styles_index(package)
    sec_paragraphs = [p for p in package.body.iter(q("w:p")) if section_break(p)]
    if not sec_paragraphs and SECTION_STYLE not in by_id:
        return 0
    ensure_section_style(package)
    styles, by_id, _ = parse_styles_index(package)
    count = 0
    for paragraph in sec_paragraphs:
        normalize_section_break_runs(paragraph)
        count += 1
        if not is_standalone_section_break(paragraph):
            continue
        nxt = paragraph.getnext()
        if (nxt is not None and nxt.tag == q("w:p")
                and not is_heading_paragraph(by_id, nxt)
                and not section_break(nxt)
                and kind_of(nxt) == "inline"
                and bool(context(nxt))):
            insert_at = 1 if find(nxt, "w:pPr") is not None else 0
            for child in list(paragraph):
                if child.tag != q("w:pPr"):
                    paragraph.remove(child)
                    nxt.insert(insert_at, child)
                    insert_at += 1
            paragraph.getparent().remove(paragraph)
        else:
            props = ensure_ppr(paragraph)
            for tag in ("ind",):
                old = find(props, f"w:{tag}")
                if old is not None:
                    props.remove(old)
            set_ordered_child(props, node("w:snapToGrid", val="0"), PPR_RANK)
            set_ordered_child(props, node("w:spacing", before="0", after="0", line="20", lineRule="exact"), PPR_RANK)
    return count


def inline_equation_max_dya(paragraph):
    max_dya = 0
    for run in paragraph.xpath("./w:r[w:object/o:OLEObject[@ProgID=$prog and @Type='Embed']]",
                               namespaces=NS, prog=PROGID):
        obj, shape, _, _ = object_parts(run)
        dya = 0
        style_attr = shape.get("style") or ""
        match = SHAPE_HEIGHT_PT.search(style_attr)
        if match:
            dya = round(float(match.group(1)) * 20)
        elif obj.get(q("w:dyaOrig")):
            dya = int(obj.get(q("w:dyaOrig")))
        if dya > max_dya:
            max_dya = dya
    return max_dya


def resolve_paragraph_metrics(package, styles_root, by_id, default_para, paragraph):
    ppr_chain = []
    rpr_chain = []
    direct_ppr = find(paragraph, "w:pPr")
    if direct_ppr is not None:
        ppr_chain.append(direct_ppr)
        direct_rpr = find(direct_ppr, "w:rPr")
        if direct_rpr is not None:
            rpr_chain.append(direct_rpr)
    style_el = find(direct_ppr, "w:pStyle") if direct_ppr is not None else None
    style_id = style_el.get(q("w:val")) if style_el is not None else default_para
    visited = set()
    while style_id and style_id not in visited and style_id in by_id:
        visited.add(style_id)
        style = by_id[style_id]
        sppr = find(style, "w:pPr")
        if sppr is not None:
            ppr_chain.append(sppr)
        srpr = find(style, "w:rPr")
        if srpr is not None:
            rpr_chain.append(srpr)
        based = find(style, "w:basedOn")
        style_id = based.get(q("w:val")) if based is not None else None
    doc_defaults = find(styles_root, "w:docDefaults")
    if doc_defaults is not None:
        dppr = find(doc_defaults, "w:pPrDefault/w:pPr")
        if dppr is not None:
            ppr_chain.append(dppr)
        drpr = find(doc_defaults, "w:rPrDefault/w:rPr")
        if drpr is not None:
            rpr_chain.append(drpr)

    line_val = None
    line_rule = None
    snap_to_grid = None
    for ppr in ppr_chain:
        if line_val is None:
            sp = find(ppr, "w:spacing")
            if sp is not None and sp.get(q("w:line")) is not None:
                line_val = int(sp.get(q("w:line")))
                line_rule = sp.get(q("w:lineRule")) or "auto"
        if snap_to_grid is None:
            sg = find(ppr, "w:snapToGrid")
            if sg is not None:
                val = sg.get(q("w:val"))
                snap_to_grid = val is None or val.lower() not in ("0", "false", "off")
    if snap_to_grid is None:
        snap_to_grid = True
    if line_rule is None:
        line_rule = "auto"

    font_half_pts = 24
    for rpr in rpr_chain:
        sz = find(rpr, "w:sz")
        if sz is not None and sz.get(q("w:val")):
            font_half_pts = int(sz.get(q("w:val")))
            break

    sect = active_sect_pr(package, paragraph)
    doc_grid = find(sect, "w:docGrid") if sect is not None else None
    grid_type = doc_grid.get(q("w:type")) if doc_grid is not None else None
    line_pitch = int(doc_grid.get(q("w:linePitch"), "0") or "0") if doc_grid is not None else 0
    has_lines_grid = grid_type in ("lines", "linesAndChars") and line_pitch > 0

    if line_rule == "exact":
        return line_val, has_lines_grid, "exact"
    if line_rule == "atLeast" and line_val:
        return line_val, has_lines_grid, "atLeast"
    eff_line = line_val if line_val is not None else 240
    if has_lines_grid and snap_to_grid:
        normal_dxa = round(line_pitch * (eff_line / 240.0))
    elif eff_line > 240:
        normal_dxa = round(font_half_pts * 10 * 1.15 * (eff_line / 240.0))
    else:
        normal_dxa = None
    return normal_dxa, has_lines_grid, "auto"


def preserve_inline_spacing(package, target_paragraphs):
    styles_root, by_id, default_para = parse_styles_index(package)
    adjusted = 0
    seen = set()
    for paragraph in target_paragraphs:
        if paragraph in seen or paragraph.getparent() is None:
            continue
        seen.add(paragraph)
        if kind_of(paragraph) != "inline" or not context(paragraph):
            continue
        max_dya = inline_equation_max_dya(paragraph)
        if max_dya <= 0:
            continue
        normal_dxa, has_grid, existing_rule = resolve_paragraph_metrics(
            package, styles_root, by_id, default_para, paragraph
        )
        if existing_rule == "exact" and (normal_dxa is None or max_dya <= normal_dxa + 24):
            continue
        if not has_grid and normal_dxa is None:
            continue
        changed = False
        props = ensure_ppr(paragraph)
        if has_grid:
            set_ordered_child(props, node("w:snapToGrid", val="0"), PPR_RANK)
            changed = True
        fits = normal_dxa is not None and max_dya <= normal_dxa + 24
        if fits or existing_rule == "exact":
            existing_sp = find(props, "w:spacing")
            new_sp = node("w:spacing", line=str(normal_dxa), lineRule="exact" if fits else "atLeast")
            if existing_sp is not None:
                for attr_key, attr_val in existing_sp.attrib.items():
                    if xml.QName(attr_key).localname not in ("line", "lineRule"):
                        new_sp.set(attr_key, attr_val)
            set_ordered_child(props, new_sp, PPR_RANK)
            changed = True
        if changed:
            adjusted += 1
    return adjusted


def configure_resets(package, mode):
    for paragraph in package.body.iter(q("w:p")):
        if not section_break(paragraph):
            continue
        for item in search(paragraph, "./w:r/w:instrText"):
            match = serial_code(field_code(item))
            if match is None or match.group(1).lower() != "ameqn":
                continue
            switches = match.group(2)
            if mode == CONTINUOUS:
                switches = RESET.sub(r"\\c", switches)
            elif re.search(r"\\c(?=\s|$)", switches):
                switches = re.sub(r"\\c(?=\s|$)", r"\\r", switches)
            item.text = f" SEQ AMEqn{switches.strip() and ' ' + switches.strip()} "


def ensure_initial_section(package):
    section_active = False
    for paragraph in package.body.iter(q("w:p")):
        if section_break(paragraph):
            section_active = True
        if not numbered(paragraph) or number_fields(paragraph).mode == CONTINUOUS:
            continue
        if not section_active:
            location = paragraph
            while location.getparent() is not package.body:
                location = location.getparent()
            initial = node("w:p")
            section_marker(initial, initial=True)
            location.addprevious(initial)
        return


def set_custom_property(package, name, value):
    part = "docProps/custom.xml"
    if part in package.files:
        root = parse(package.files[part])
    elif value is None:
        return
    else:
        root = xml.Element(q("cust:Properties"), nsmap={None: NS["cust"], "vt": NS["vt"]})
        relationships = parse(package.files["_rels/.rels"])
        ids = {item.get("Id") for item in relationships}
        index = next(i for i in range(1, len(ids) + 2) if f"rId{i}" not in ids)
        xml.SubElement(relationships, q("rel:Relationship"), Id=f"rId{index}", Target=part,
                       Type=NS["r"] + "/custom-properties")
        package.files["_rels/.rels"] = serialize(relationships)
        xml.SubElement(package.types, q("ct:Override"), PartName="/" + part,
                       ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml")
    property_element = next((item for item in root if item.get("name") == name), None)
    if value is None:
        if property_element is not None:
            root.remove(property_element)
            package.files[part] = serialize(root)
        return
    if property_element is None:
        pid = max((int(item.get("pid")) for item in root), default=1) + 1
        property_element = xml.SubElement(root, q("cust:property"), name=name, pid=str(pid),
                                          fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}")
    else:
        for child in list(property_element):
            property_element.remove(child)
    xml.SubElement(property_element, q("vt:lpwstr")).text = value
    package.files[part] = serialize(root)


def set_number_font(fields, font):
    for run in fields.visible_runs():
        props = find(run, "w:rPr")
        if props is None:
            props = node("w:rPr")
            run.insert(0, props)
        existing = find(props, "w:rFonts")
        if existing is not None:
            props.remove(existing)
        rfonts = node("w:rFonts", ascii=font, hAnsi=font, eastAsia=font, cs=font)
        style = find(props, "w:rStyle")
        props.insert(1 if style is not None else 0, rfonts)


def previous_number_font(fields):
    font = find(fields.literals[0].getparent(), "w:rPr/w:rFonts")
    return font.get(q("w:ascii")) if font is not None else None


def change_number(paragraph, fields, mode, font):
    orig_font = previous_number_font(fields)
    if mode != fields.mode:
        if mode == CONTINUOUS:
            paragraph.remove(fields.components[0])
            paragraph.remove(fields.literals[1].getparent())
        elif fields.mode == CONTINUOUS:
            anchor = fields.components[0]
            anchor.addprevious(sequence_field("AMSec"))
            anchor.addprevious(run_text(SEPARATORS[mode], "w:instrText"))
        else:
            fields.literals[1].text = SEPARATORS[mode]
        fields = number_fields(paragraph)
    if font or orig_font:
        set_number_font(fields, font or orig_font)


def refresh_numbers(package, previous):
    values = {"ameqn": 0, "amsec": 0, "amchap": 0}
    for paragraph in package.body.iter(q("w:p")):
        fields = number_fields(paragraph) if numbered(paragraph) else None
        for item in search(paragraph, "./w:r/w:instrText|./w:fldSimple"):
            match = serial_code(field_code(item))
            if match is None:
                continue
            counter, switches = match.group(1).lower(), match.group(2)
            reset = RESET.search(switches)
            if reset:
                values[counter] = int(reset.group(1) or "0")
            elif not re.search(r"\\c(?=\s|$)", switches, re.I):
                values[counter] += 1
            elif fields and item in fields.components:
                if values[counter] < 1:
                    raise ValueError("Missing active AxMath sequence for the requested numbering.")
                number_cache(item).text = str(values[counter])
        if fields and paragraph in previous and previous[paragraph] != fields.cached():
            if (find(paragraph, ".//w:bookmarkStart") is not None
                    or find(paragraph, ".//w:bookmarkEnd") is not None):
                raise ValueError("An equation reference would need updating. Use the AxMath add-in "
                                 "or edit a copy without its reference bookmarks.")




@dataclass
class Edit:
    asset: Asset | None
    paragraph: object
    kind: str
    old: object = None
    span: object = None
    profile: str | None = None
    font: str | None = None
    tex: str | None = None
    font_pt: float | None = None
    verified_tex: str | None = None


def marker_location(paragraphs, marker, inline=False):
    if not isinstance(marker, str) or not marker:
        raise ValueError("Specify a nonempty marker.")
    matches = [(p, span) for p in paragraphs for span in marker_span(p, marker)]
    if len(matches) != 1:
        raise ValueError(f"Expected exactly one plain-text marker {marker!r}; found {len(matches)}.")
    paragraph, span = matches[0]
    if not inline and (
        paragraph.getparent().tag != q("w:body")
        or any(child.tag not in {q("w:r"), q("w:pPr")}
               or (child.tag == q("w:r") and any(
                   item.tag not in {q("w:rPr"), q("w:t")} for item in child))
               for child in paragraph)
        or "".join(search(paragraph, "./w:r/w:t/text()")) != marker
    ):
        raise ValueError("Display and section markers must be alone in a body paragraph.")
    return paragraph, span


def formula_source(package, op, donors, plan_dir):
    if "tex" in op:
        if "donor" in op or "equation" in op:
            raise ValueError("Select either TeX or an existing donor for this operation.")
        if not isinstance(op["tex"], str):
            raise ValueError("A new formula requires a TeX string.")
        font_pt = op.get("font_pt", 11)
        if not isinstance(font_pt, (int, float)) or isinstance(font_pt, bool) or not 1 <= font_pt <= 100:
            raise ValueError("font_pt must be a number between 1 and 100.")
        return None, op["tex"], font_pt
    if "font_pt" in op:
        raise ValueError("font_pt applies to formulas generated from TeX.")
    donor_path = op.get("donor")
    if donor_path is not None and (not isinstance(donor_path, str)
                                   or Path(donor_path).suffix.lower() != ".docx"):
        raise ValueError("Donor must be a .docx path relative to the plan or an absolute path.")
    donor_index = op.get("equation")
    if type(donor_index) is not int or donor_index < 1:
        raise ValueError("Each operation needs TeX or a 1-based donor equation index.")
    donor = package
    if donor_path is not None:
        path = (plan_dir / donor_path).resolve()
        if path not in donors:
            donors[path] = Package(path)
        donor = donors[path]
    equations = donor.equations()
    if donor_index > len(equations):
        raise ValueError(f"Donor equation {donor_index} is outside the available range.")
    return donor.asset(equations[donor_index - 1]), None, None


def materialize_new_equations(edits):
    pending = [(index, edit) for index, edit in enumerate(edits, 1) if edit.tex is not None]
    if not pending:
        return []
    if not registered_axmath():
        raise RuntimeError("Generating new AxMath objects requires Windows Word, registered AxMath, and pywin32.")
    from axmath_ole import export_objects, generate_objects
    from axmath_tex import prepare_import_tex, verify_import_tex

    formulas = []
    for index, edit in pending:
        try:
            tex = prepare_import_tex(edit.tex, edit.kind)
        except ValueError as exc:
            raise ValueError(f"Operation {index}: {exc}") from exc
        formulas.append({"tex": tex, "font_pt": edit.font_pt, "inline": edit.kind == "inline"})
    data, warnings = generate_objects(formulas)
    with tempfile.TemporaryDirectory(prefix="axmath-donor-") as scratch:
        path = Path(scratch) / "donor.docx"
        path.write_bytes(data)
        donor = Package(path)
    runs = donor.equations()
    if len(runs) != len(pending):
        raise RuntimeError("The generated donor does not match the number of planned formulas.")
    assets = [donor.asset(run) for run in runs]
    raw, export_warnings = export_objects((i, asset.embedding) for i, asset in enumerate(assets, 1))
    for (index, edit), formula, asset, actual in zip(pending, formulas, assets, raw, strict=True):
        try:
            verify_import_tex(formula["tex"], actual, edit.kind)
        except ValueError as exc:
            raise ValueError(f"Operation {index}: {exc}") from exc
        edit.asset = asset
        edit.verified_tex = actual
    return warnings + export_warnings



def plan_edits(package, operations, plan_dir, default_mode, forced_mode):
    if any(name.startswith("_xmlsignatures/") for name in package.files):
        raise ValueError("Editing would invalidate the document's signature.")
    if any(item.get("ContentType", "").endswith("macroEnabled.main+xml") for item in package.types):
        raise ValueError("Use a .docx input.")
    equations = package.equations()
    paragraphs = list(package.body.iter(q("w:p")))
    examples = {p for p in paragraphs if numbered(p)}
    used = set()
    occupied = {}
    _, styles, _ = parse_styles_index(package)
    donors = {}
    edits = []
    for op in operations:
        if isinstance(op, dict) and set(op) == {"section_break"}:
            paragraph, span = marker_location(paragraphs, op["section_break"], inline=True)
            if paragraph.getparent() is not package.body or is_heading_paragraph(styles, paragraph):
                raise ValueError("Place an AxMath section marker in a normal body paragraph.")
            if paragraph in used:
                raise ValueError("Only one section marker can be placed in a paragraph.")
            used.add(paragraph)
            edit = Edit(None, paragraph, "section-break", span=span)
        else:
            if not isinstance(op, dict) or set(op) - {"donor", "equation", "tex", "font_pt", "replace", "marker", "kind"}:
                raise ValueError("Unknown operation keys.")
            asset, tex, font_pt = formula_source(package, op, donors, plan_dir)
            if "replace" in op:
                index = op["replace"]
                if "marker" in op or "kind" in op or type(index) is not int or not 1 <= index <= len(equations):
                    raise ValueError("Replacement requires a valid original AxMath index.")
                old = equations[index - 1]
                object_parts(old)
                if set(old) - {find(old, "w:rPr"), find(old, "w:object")}:
                    raise ValueError("Replacement requires an equation in a dedicated Word run.")
                paragraph = old.getparent()
                edit = Edit(asset, paragraph, kind_of(paragraph), old=old, tex=tex, font_pt=font_pt)
                if old in used:
                    raise ValueError("Use one replacement per equation.")
                used.add(old)
            else:
                marker = op.get("marker")
                kind = op.get("kind")
                if not isinstance(marker, str) or not marker or kind not in ("inline", "display", "numbered"):
                    raise ValueError("Insertion requires a marker and kind inline, display or numbered.")
                paragraph, span = marker_location(paragraphs, marker, inline=(kind == "inline"))
                profile = None
                font = None
                if kind == "numbered":
                    pos = paragraphs.index(paragraph)
                    near = next((p for p in reversed(paragraphs[:pos]) if p in examples), None)
                    if near is None:
                        near = next((p for p in paragraphs[pos+1:] if p in examples), None)
                    fields = number_fields(near) if near is not None else None
                    profile = forced_mode or (fields.mode if fields else default_mode)
                    font = previous_number_font(fields) if fields else None
                edit = Edit(asset, paragraph, kind, span=span, profile=profile, font=font,
                            tex=tex, font_pt=font_pt)
        for item, start, end in edit.span or ():
            ranges = occupied.setdefault(item, [])
            if any(start < right and end > left for left, right in ranges):
                raise ValueError("Planned placeholder ranges overlap.")
            ranges.append((start, end))
        if any(xml.QName(parent).localname in {"ins", "del", "moveFrom", "moveTo", "sdt"}
               for parent in edit.paragraph.iterancestors()):
            raise ValueError("Tracked or content-controlled equation targets are unsupported.")
        edits.append(edit)
    return edits



def validate_display_spacing(value):
    if value is None:
        return None
    if not isinstance(value, dict) or set(value) - {"before_lines", "after_lines", "before_pt", "after_pt"}:
        raise ValueError("display_spacing accepts before_lines, after_lines, before_pt, and after_pt.")
    if "before_lines" in value and "before_pt" in value:
        raise ValueError("Specify either before_lines or before_pt, not both.")
    if "after_lines" in value and "after_pt" in value:
        raise ValueError("Specify either after_lines or after_pt, not both.")
    for key, num in value.items():
        if isinstance(num, bool) or not isinstance(num, (int, float)) or num < 0:
            raise ValueError(f"display_spacing.{key} must be a nonnegative number.")
    return value


def read_plan(value):
    if isinstance(value, list) and value:
        return value, {}, "preserve", True, None
    allowed = {"operations", "numbering", "inline_spacing", "hide_section_breaks", "display_spacing"}
    if not isinstance(value, dict) or set(value) - allowed:
        raise ValueError("Use an operation array or an object with operations, numbering, inline_spacing, display_spacing, or hide_section_breaks.")
    operations = value.get("operations", [])
    settings = value.get("numbering", {})
    inline_spacing = value.get("inline_spacing", "preserve")
    hide_sections = value.get("hide_section_breaks", True)
    display_spacing = validate_display_spacing(value.get("display_spacing"))
    if (not isinstance(operations, list) or not isinstance(settings, dict)
            or not (operations or settings or "inline_spacing" in value
                    or "hide_section_breaks" in value or "display_spacing" in value)):
        raise ValueError("The plan must contain operations or layout/numbering settings.")
    if set(settings) - {"format", "font", "layout"}:
        raise ValueError("Unknown numbering settings.")
    if "format" in settings and (not isinstance(settings["format"], str)
                                 or settings["format"] not in AXMATH_FORMATS):
        raise ValueError("Numbering format must be section-dot, section-dash, or continuous.")
    if "layout" in settings and settings["layout"] not in LAYOUT_MODES:
        raise ValueError("Supported numbering layout values are tabs (or responsive alias).")
    if "font" in settings and (not isinstance(settings["font"], str) or not settings["font"].strip()):
        raise ValueError("Specify a nonempty Word font family name.")
    if inline_spacing not in INLINE_SPACING_MODES:
        raise ValueError("inline_spacing must be preserve, all, or off.")
    if not isinstance(hide_sections, bool):
        raise ValueError("hide_section_breaks must be a boolean.")
    return operations, settings, inline_spacing, hide_sections, display_spacing


def run_apply(source, plan, output):
    if source.resolve() == output.resolve() or output.exists() or not output.parent.is_dir():
        raise ValueError("Use a new output path in an existing directory.")
    package = Package(source)
    operations, settings, inline_spacing, hide_sections, display_spacing = read_plan(
        json.loads(plan.read_text(encoding="utf-8-sig"))
    )
    mode = settings.get("format")
    font = settings.get("font")
    layout_mode = settings.get("layout")
    paragraphs = list(package.body.iter(q("w:p")))
    original_numbers = [p for p in paragraphs if numbered(p)]
    section_requested = any(isinstance(op, dict) and "section_break" in op for op in operations)
    default_mode = mode or (DOT if section_requested or any(section_break(p) for p in paragraphs)
                            else CONTINUOUS)
    edits = plan_edits(package, operations, plan.resolve().parent, default_mode, mode)
    refresh = bool(mode or section_requested or any(edit.kind == "numbered" for edit in edits))
    previous = {p: number_fields(p).cached() for p in original_numbers} if refresh else {}
    generation_warnings = materialize_new_equations(edits)
    completed = {}
    style_tabs = None
    inline_touched = []
    first_section_exists = any(section_break(p) for p in paragraphs)
    section_edits_in_order = [edit for edit in edits if edit.kind == "section-break"]
    first_new_section = (min(section_edits_in_order, key=lambda e: paragraphs.index(e.paragraph))
                         if section_edits_in_order and not first_section_exists else None)

    paragraph_order = {paragraph: order for order, paragraph in enumerate(paragraphs)}

    def edit_order(pair):
        _, edit = pair
        if edit.span:
            item, start, _ = edit.span[0]
            return paragraph_order[edit.paragraph], -edit.paragraph.index(item.getparent()), -start
        return paragraph_order[edit.paragraph], 0, 0

    for index, edit in sorted(enumerate(edits, 1), key=edit_order):
        if edit.kind == "section-break":
            ensure_section_style(package)
            is_initial = (edit is first_new_section)
            runs = section_marker_runs(initial=is_initial)
            if edit.span is not None:
                replace_marker_runs(edit.span, runs)
            else:
                for child in list(edit.paragraph):
                    if child.tag != q("w:pPr"):
                        edit.paragraph.remove(child)
                edit.paragraph.extend(runs)
            continue
        run = package.put(edit.asset, edit.old)
        if edit.old is None:
            replace_marker(edit.span, run)
            if edit.kind != "inline":
                style_tabs = add_display_layout(
                    package, edit.paragraph, style_tabs=style_tabs, display_spacing=display_spacing
                )
            else:
                inline_touched.append(edit.paragraph)
            if edit.kind == "numbered":
                edit.paragraph.append(display_tab_run(package, edit.paragraph, "right"))
                edit.paragraph.extend(number_runs(edit.profile))
                if edit.font:
                    set_number_font(number_fields(edit.paragraph), edit.font)
        elif edit.kind == "inline":
            inline_touched.append(edit.paragraph)
        completed[index] = {"kind": edit.kind, "object_sha256": hashlib.sha256(edit.asset.embedding).hexdigest()}
        if edit.verified_tex is not None:
            completed[index]["verified_tex"] = edit.verified_tex

    if layout_mode in LAYOUT_MODES or display_spacing is not None:
        for paragraph in list(dict.fromkeys(run.getparent() for run in package.equations())):
            if kind_of(paragraph) in ("display", "numbered") or legacy_equation_table(paragraph) is not None:
                if style_tabs is None:
                    style_tabs = ensure_display_style(
                        package, *section_tabs(package, paragraph), display_spacing=display_spacing
                    )
                moved, old_number = format_tab_display(
                    package, paragraph, style_tabs=style_tabs, display_spacing=display_spacing
                )
                if old_number is not None and old_number in previous:
                    previous[moved] = previous.pop(old_number)
    if mode or font:
        for paragraph in package.body.iter(q("w:p")):
            if numbered(paragraph):
                fields = number_fields(paragraph)
                change_number(paragraph, fields, mode or fields.mode, font)

    if refresh:
        if any(number_fields(p).mode in SEPARATORS for p in package.body.iter(q("w:p")) if numbered(p)):
            ensure_section_style(package)
            ensure_initial_section(package)
        refresh_mode = mode
        if refresh_mode is None:
            active = {number_fields(p).mode for p in package.body.iter(q("w:p")) if numbered(p)}
            if bool(active & SEPARATORS.keys()) and CONTINUOUS in active:
                if section_requested:
                    raise ValueError("Select a numbering format explicitly before adding a section to mixed numbering.")
            else:
                refresh_mode = CONTINUOUS if active == {CONTINUOUS} else DOT
        if refresh_mode:
            configure_resets(package, refresh_mode)
        refresh_numbers(package, previous)

    hidden_sections = hide_section_breaks(package) if hide_sections else 0
    if inline_spacing == "all" or (inline_spacing == "preserve" and layout_mode in LAYOUT_MODES):
        inline_targets = list(dict.fromkeys(run.getparent() for run in package.equations()))
        inline_adjusted = preserve_inline_spacing(package, inline_targets)
    elif inline_spacing == "preserve":
        inline_adjusted = preserve_inline_spacing(package, inline_touched)
    else:
        inline_adjusted = 0

    if section_requested or (refresh and any(section_break(p) for p in package.body.iter(q("w:p")))):
        set_custom_property(package, "AMEquationSection", "1")
    formats = {number_fields(p).mode for p in package.body.iter(q("w:p")) if numbered(p)} if refresh else set()
    document_mode = mode or (next(iter(formats)) if section_requested and len(formats) == 1 else None)
    if document_mode:
        set_custom_property(package, "AMEquationNumber2", AXMATH_FORMATS[document_mode])
        set_custom_property(package, "AMCustomEquationNumber", "1" if document_mode == DASH else None)

    package.save(output)
    return {"output": str(output), "equations": [completed[i] for i in sorted(completed)],
            "generation_warnings": generation_warnings,
            "section_breaks": sum(edit.kind == "section-break" for edit in edits),
            "hidden_section_breaks": hidden_sections,
            "inline_spacing_adjusted": inline_adjusted,
            "numbers": [number_fields(p).cached() for p in package.body.iter(q("w:p"))
                        if numbered(p)] if refresh or settings else None}




def context(paragraph):
    return "".join(search(paragraph, "./w:r/w:t/text()")).strip()


def run_list(source, package=None):
    package = Package(source) if package is None else package
    paragraphs = list(package.body.iter(q("w:p")))
    paragraph_numbers = {p: i for i, p in enumerate(paragraphs, 1)}
    result = []
    for index, run in enumerate(package.equations(), 1):
        paragraph = run.getparent()
        nearby = context(paragraph)
        if not nearby:
            nearby = next((context(p) for p in reversed(paragraphs[:paragraph_numbers[paragraph]-1])
                           if context(p)), "")
        _, _, ole, _ = object_parts(run)
        data = package.files[package.target(ole.get(q("r:id")), "oleObject")]
        record = {
            "index": index, "paragraph": paragraph_numbers[paragraph], "kind": kind_of(paragraph),
            "context": nearby, "object_sha256": hashlib.sha256(data).hexdigest(),
        }
        number = number_paragraph(paragraph)
        if number is not None:
            try:
                fields = number_fields(number)
                record.update(number=fields.cached(), number_format=fields.mode,
                              number_font=previous_number_font(fields))
            except ValueError:
                record["number_format"] = "unsupported"
        result.append(record)
    return result


def write_result(path, text):
    if path is None:
        return
    with tempfile.TemporaryDirectory(dir=path.parent, prefix=".axmath-export-") as directory:
        pending = Path(directory) / "result"
        pending.write_text(text, encoding="utf-8", newline="\n")
        os.link(pending, path)


def validate_result_paths(source, output, report=None):
    targets = [p.resolve() for p in (output, report) if p is not None]
    if (len(set(targets)) != len(targets) or source.resolve() in targets
            or any(p.exists() or not p.parent.is_dir() for p in targets)):
        raise ValueError("Export outputs must be new files in existing directories.")


def registered_axmath():
    if sys.platform != "win32":
        return False
    import importlib.util
    import winreg

    if importlib.util.find_spec("pythoncom") is None:
        return False
    server = r"CLSID\{B18C2BCC-4E79-436A-A2A5-A7F8D25A9A28}\LocalServer32"
    for flags in (winreg.KEY_READ, winreg.KEY_READ | winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, server, 0, flags):
                return True
        except OSError:
            continue
    return False


def selected_indexes(equations, indexes):
    selected = indexes or list(range(1, len(equations) + 1))
    if (not selected or len(set(selected)) != len(selected)
            or any(index < 1 or index > len(equations) for index in selected)):
        raise ValueError("Select unique equation indexes from the list command.")
    return selected


def preview_files(source, indexes, directory):
    package = Package(source)
    equations = package.equations()
    selected = selected_indexes(equations, indexes)
    items = []
    for index in selected:
        _, _, _, image = object_parts(equations[index - 1])
        part = package.target(image.get(q("r:id")), "image")
        suffix = PurePosixPath(part).suffix.lower()
        if suffix not in (".wmf", ".emf", ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg"):
            raise ValueError(f"Equation {index}: unsupported preview file format.")
        items.append((index, suffix, package.files[part]))
    directory.mkdir()
    results = []
    for index, suffix, content in items:
        path = directory / f"equation-{index:04d}{suffix}"
        with path.open("xb") as target:
            target.write(content)
        results.append({"index": index, "preview": str(path)})
    return {"source": str(source), "equations": results}


def offline_dependency_available():
    from importlib.util import find_spec

    return find_spec("olefile") is not None


def export_tex(source, indexes, output, report, backend="auto"):
    from axmath_tex import normalized_tex

    validate_result_paths(source, output, report)
    package = Package(source)
    equations = package.equations()
    inventory = run_list(source, package)
    selected = selected_indexes(equations, indexes)
    auto = backend == "auto"
    if auto:
        backend = "ole" if registered_axmath() else "offline"
    objects = []
    for index in selected:
        _, _, ole, _ = object_parts(equations[index - 1])
        payload = package.files[package.target(ole.get(q("r:id")), "oleObject")]
        objects.append((index, payload))

    records = []
    warnings = []
    if backend == "ole":
        from axmath_ole import export_objects

        try:
            raw, warnings = export_objects(objects)
        except (RuntimeError, TimeoutError, OSError) as exc:
            if not auto:
                raise
            if not offline_dependency_available():
                raise RuntimeError(f"{exc} Install olefile or use a working AxMath OLE environment.") from exc
            warnings = [f"AxMath OLE was unavailable; used offline reconstruction. {exc}"]
            backend = "offline"
        else:
            for index, tex in zip(selected, raw, strict=True):
                record = inventory[index - 1]
                records.append({**record, **normalized_tex(tex, record["kind"])})
    if backend == "offline":
        try:
            import olefile
        except ModuleNotFoundError as exc:
            raise RuntimeError("Offline AxMath export requires the olefile package (pip install olefile).") from exc
        from axmath_native import UnsupportedEquation, reconstruct_tex

        for index, payload in objects:
            record = inventory[index - 1]
            try:
                reconstructed = reconstruct_tex(olefile, payload)
            except UnsupportedEquation as exc:
                records.append({**record, "tex": None, "raw_tex": None, "status": "unsupported",
                                "reconstructed_tex": None, "repairs": [], "warnings": [str(exc)]})
            else:
                normalized = normalized_tex(reconstructed, record["kind"])
                records.append({**record, **normalized, "raw_tex": None, "status": "reconstructed",
                                "reconstructed_tex": reconstructed})
        failed = [row["index"] for row in records if row["status"] == "unsupported"]
        if failed:
            warnings.append(f"{len(failed)} equation(s) use unsupported storage. "
                            "Use extract-previews to inspect those equations or export them with AxMath.")

    result = {"source": str(source), "output": str(output) if output else None, "backend": backend,
              "equations": records, "warnings": warnings}
    text = "\n\n".join(row["tex"] or f"% AxMath equation {row['index']} could not be reconstructed."
                       for row in records)
    write_result(output, text + "\n")
    write_result(report, json.dumps(result, ensure_ascii=False, indent=2) + "\n")
    return result




def normalize_tex(source, kind, output):
    from axmath_tex import normalized_tex

    validate_result_paths(source, output)
    data = normalized_tex(source.read_bytes().decode("utf-8-sig"), kind)
    write_result(output, data["tex"] + "\n")
    return data




def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("list", "apply", "export-tex", "normalize-tex", "extract-previews"):
        command = sub.add_parser(name)
        command.add_argument("source", type=Path)
        if name == "apply":
            command.add_argument("--plan", type=Path, required=True)
            command.add_argument("--output", type=Path, required=True)
        if name in ("export-tex", "normalize-tex"):
            command.add_argument("--output", type=Path)
        if name in ("export-tex", "extract-previews"):
            command.add_argument("indexes", type=int, nargs="*")
        if name == "export-tex":
            command.add_argument("--report", type=Path)
            command.add_argument("--backend", choices=("auto", "ole", "offline"), default="auto",
                                 help="Choose AxMath OLE or built-in storage reconstruction.")
        if name == "extract-previews":
            command.add_argument("--output-dir", type=Path, required=True)
        if name == "normalize-tex":
            command.add_argument("--kind", choices=("inline", "display"))
    args = parser.parse_args()
    try:
        if args.command != "normalize-tex" and args.source.suffix.lower() != ".docx":
            raise ValueError("Expected a .docx source.")
        if args.command == "list":
            result = run_list(args.source)
        elif args.command == "export-tex":
            result = export_tex(args.source, args.indexes, args.output, args.report, args.backend)
        elif args.command == "normalize-tex":
            result = normalize_tex(args.source, args.kind, args.output)
        elif args.command == "extract-previews":
            result = preview_files(args.source, args.indexes, args.output_dir)
        else:
            if args.output.suffix.lower() != ".docx":
                raise ValueError("Expected a .docx output.")
            result = run_apply(args.source, args.plan, args.output)
        print(json.dumps(result, ensure_ascii=False, indent=2))
    except Exception as exc:
        print(f"AxMath: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
