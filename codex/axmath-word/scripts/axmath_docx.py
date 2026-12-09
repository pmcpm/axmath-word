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
SEQUENCE = re.compile(r"\s*SEQ\s+(AMEqn|AMSec|AMChap)\b(.*)", re.I)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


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


def replace_marker(span, run):
    first, start, _ = span[0]
    last, _, end = span[-1]
    first_run = first.getparent()
    prefix, suffix = first.text[:start], last.text[end:]
    last_run = deepcopy(last.getparent())
    tail = find(last_run, "w:t")
    tail.text = suffix
    if suffix:
        tail.set(XML_SPACE, "preserve")
    first_run.addprevious(run)
    if prefix:
        first.text = prefix
        first.set(XML_SPACE, "preserve")
        run.addprevious(first_run)
    if suffix:
        run.addnext(last_run)
    for item, _, _ in span:
        old = item.getparent()
        if old is not first_run or not prefix:
            old.getparent().remove(old)
    return run


def add_display_layout(package, paragraph):
    props = find(paragraph, "w:pPr")
    if props is None:
        props = node("w:pPr")
        paragraph.insert(0, props)
    if any(child.tag != q("w:pStyle") for child in props):
        raise ValueError("Use a standalone display marker paragraph without direct layout overrides.")
    ensure_style(package, DISPLAY, "paragraph")
    style = find(props, "w:pStyle")
    if style is not None:
        props.remove(style)
    props.insert(0, node("w:pStyle", val=DISPLAY))
    set_alignment(paragraph, "center")


def ensure_style(package, name, kind):
    part = "word/styles.xml"
    styles = parse(package.files[part])
    if any(style.get(q("w:styleId")) == name for style in styles):
        return
    style = node("w:style", type=kind, styleId=name, customStyle="1")
    style.append(node("w:name", val=name))
    default = next((item.get(q("w:styleId")) for item in styles
                    if item.get(q("w:type")) == kind and item.get(q("w:default")) == "1"), None)
    if default:
        style.append(node("w:basedOn", val=default))
    styles.append(style)
    package.files[part] = serialize(styles)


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


def number_paragraph(equation_paragraph):
    table = next(equation_paragraph.iterancestors(q("w:tbl")), None)
    caption = find(table, "w:tblPr/w:tblCaption") if table is not None else None
    if caption is not None and caption.get(q("w:val")) == AX_LAYOUT:
        cells = find(table, "w:tr").findall("w:tc", NS)
        if len(cells) == 3 and equation_paragraph.getparent() is cells[1]:
            return find(cells[2], "w:p")
    return equation_paragraph if numbered(equation_paragraph) else None


def set_alignment(paragraph, alignment):
    props = find(paragraph, "w:pPr")
    if props is None:
        props = node("w:pPr")
        paragraph.insert(0, props)
    existing = find(props, "w:jc")
    if existing is not None:
        existing.set(q("w:val"), alignment)
    else:
        alignment_node = node("w:jc", val=alignment)
        following = {"textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
                     "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"}
        successor = next((child for child in props if xml.QName(child).localname in following), None)
        if successor is None:
            props.append(alignment_node)
        else:
            successor.addprevious(alignment_node)


def responsive_number(package, paragraph, number):
    if paragraph is not number:
        return number
    if paragraph.getparent() is not package.body or find(paragraph, "w:pPr/w:sectPr") is not None:
        raise ValueError("Responsive layout requires a standalone main-body equation paragraph.")
    marker = next(item for item in search(paragraph, "./w:r/w:instrText") if AX_MARK in (item.text or ""))
    begin = marker.getparent().getprevious()
    tab = begin.getprevious() if begin is not None else None
    if (begin is None or find(begin, "w:fldChar") is None
            or find(begin, "w:fldChar").get(q("w:fldCharType")) != "begin"
            or tab is None or find(tab, "w:tab") is None):
        raise ValueError("Could not isolate the right-aligned AxMath number.")
    prefix = list(paragraph)[:paragraph.index(tab)]
    if any(child.tag != q("w:pPr") and find(child, "w:tab") is None
           and find(child, "w:object/o:OLEObject") is None for child in prefix):
        raise ValueError("Responsive layout requires an equation on its own line.")
    if (find(paragraph, ".//w:bookmarkStart") is not None
            or find(paragraph, ".//w:bookmarkEnd") is not None):
        raise ValueError("Moving an equation with a bookmark to a table requires checking its reference range.")
    end = paragraph[-1]
    if find(end, "w:fldChar") is None or find(end, "w:fldChar").get(q("w:fldCharType")) != "end":
        raise ValueError("Could not locate the closing AxMath number field.")
    trailing = list(paragraph)[paragraph.index(begin):]
    right = node("w:p")
    set_alignment(right, "right")
    right.extend(trailing)
    for child in list(paragraph):
        if find(child, "w:tab") is not None:
            paragraph.remove(child)
    set_alignment(paragraph, "center")

    table = node("w:tbl")
    properties = node("w:tblPr")
    properties.extend((node("w:tblW", w="5000", type="pct"), node("w:jc", val="left"),
                       node("w:tblInd", w="0", type="dxa")))
    borders = node("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(node("w:" + side, val="nil"))
    margins = node("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        margins.append(node("w:" + side, w="0", type="dxa"))
    properties.extend((borders, node("w:tblLayout", type="fixed"), margins,
                       node("w:tblCaption", val=AX_LAYOUT)))
    grid = node("w:tblGrid")
    row = node("w:tr")
    rowprops = node("w:trPr")
    rowprops.append(node("w:cantSplit"))
    row.append(rowprops)
    paragraph.addprevious(table)
    for pct, content in ((600, node("w:p")), (3800, paragraph), (600, right)):
        grid.append(node("w:gridCol"))
        cell = node("w:tc")
        props = node("w:tcPr")
        props.extend((node("w:tcW", w=str(pct), type="pct"), node("w:vAlign", val="center")))
        cell.extend((props, content))
        row.append(cell)
    table.extend((properties, grid, row))
    return right


def section_marker(paragraph, *, initial=False):
    label = run_text("Equation Chapter 1 Section 1" if initial else "Equation Section (Next)", "w:instrText")
    props = node("w:rPr")
    props.append(node("w:rStyle", val="AMEquationSection"))
    label.insert(0, props)
    paragraph.extend((
        run_child("w:fldChar", fldCharType="begin"),
        run_text(r" MACROBUTTON AMEditEquationSection2 ", "w:instrText"),
        label,
        *complex_field(r"SEQ AMEqn \r \h \* MERGEFORMAT"),
        *complex_field(r"SEQ AMSec \r 1 \h \* MERGEFORMAT" if initial else r"SEQ AMSec \h \* MERGEFORMAT"),
    ))
    if initial:
        paragraph.extend(complex_field(r"SEQ AMChap \r 1 \h \* MERGEFORMAT"))
    paragraph.append(run_child("w:fldChar", fldCharType="end"))


def section_break(paragraph):
    return any("AMEditEquationSection2" in (value or "") for value in
               search(paragraph, "./w:r/w:instrText/text()"))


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


def plan_edits(package, operations, plan_dir, default_mode, forced_mode):
    if any(name.startswith("_xmlsignatures/") for name in package.files):
        raise ValueError("Editing would invalidate the document's signature.")
    if any(item.get("ContentType", "").endswith("macroEnabled.main+xml") for item in package.types):
        raise ValueError("Use a .docx input.")
    equations = package.equations()
    paragraphs = list(package.body.iter(q("w:p")))
    examples = {p for p in paragraphs if numbered(p)}
    used = set()
    donors = {}
    edits = []
    for op in operations:
        if isinstance(op, dict) and set(op) == {"section_break"}:
            paragraph, _ = marker_location(paragraphs, op["section_break"])
            if paragraph in used or find(paragraph, "w:pPr/w:sectPr") is not None:
                raise ValueError("Use a separate marker paragraph for an AxMath section break.")
            used.add(paragraph)
            edits.append(Edit(None, paragraph, "section-break"))
            continue
        if not isinstance(op, dict) or set(op) - {"donor", "equation", "replace", "marker", "kind"}:
            raise ValueError("Unknown operation keys.")
        donor_path = op.get("donor")
        if donor_path is not None and (not isinstance(donor_path, str)
                                       or Path(donor_path).suffix.lower() != ".docx"):
            raise ValueError("Donor must be a .docx path relative to the plan or an absolute path.")
        donor_index = op.get("equation")
        if type(donor_index) is not int or donor_index < 1:
            raise ValueError("Each operation needs a 1-based donor equation index.")
        donor = package
        if donor_path is not None:
            path = (plan_dir / donor_path).resolve()
            if path not in donors:
                donors[path] = Package(path)
            donor = donors[path]
        donor_equations = donor.equations()
        if donor_index > len(donor_equations):
            raise ValueError(f"Donor equation {donor_index} is outside the available range.")
        asset = donor.asset(donor_equations[donor_index - 1])
        if "replace" in op:
            index = op["replace"]
            if "marker" in op or "kind" in op or type(index) is not int or not 1 <= index <= len(equations):
                raise ValueError("Replacement requires a valid original AxMath index and an equation donor.")
            old = equations[index - 1]
            object_parts(old)
            if set(old) - {find(old, "w:rPr"), find(old, "w:object")}:
                raise ValueError("Replacement requires an equation in a dedicated Word run.")
            paragraph = old.getparent()
            edit = Edit(asset, paragraph, kind_of(paragraph), old=old)
            key = old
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
            edit = Edit(asset, paragraph, kind, span=span, profile=profile, font=font)
            key = paragraph
        if key in used:
            raise ValueError("Use one insertion per original paragraph and one replacement per equation.")
        if any(xml.QName(parent).localname in {"ins", "del", "moveFrom", "moveTo", "sdt"}
               for parent in paragraph.iterancestors()):
            raise ValueError("Tracked or content-controlled equation targets are unsupported.")
        used.add(key)
        edits.append(edit)
    return edits



def read_plan(value):
    if isinstance(value, list) and value:
        return value, {}
    if not isinstance(value, dict) or set(value) - {"operations", "numbering"}:
        raise ValueError("Use an operation array or an object with operations and numbering.")
    operations = value.get("operations", [])
    settings = value.get("numbering", {})
    if not isinstance(operations, list) or not isinstance(settings, dict) or not (operations or settings):
        raise ValueError("The plan must contain operations or numbering settings.")
    if set(settings) - {"format", "font", "layout"}:
        raise ValueError("Unknown numbering settings.")
    if "format" in settings and (not isinstance(settings["format"], str)
                                 or settings["format"] not in AXMATH_FORMATS):
        raise ValueError("Numbering format must be section-dot, section-dash, or continuous.")
    if "layout" in settings and settings["layout"] != "responsive":
        raise ValueError("The supported numbering layout is responsive.")
    if "font" in settings and (not isinstance(settings["font"], str) or not settings["font"].strip()):
        raise ValueError("Specify a nonempty Word font family name.")
    return operations, settings


def run_apply(source, plan, output):
    if source.resolve() == output.resolve() or output.exists() or not output.parent.is_dir():
        raise ValueError("Use a new output path in an existing directory.")
    package = Package(source)
    operations, settings = read_plan(json.loads(plan.read_text(encoding="utf-8-sig")))
    mode = settings.get("format")
    font = settings.get("font")
    paragraphs = list(package.body.iter(q("w:p")))
    original_numbers = [p for p in paragraphs if numbered(p)]
    section_requested = any(isinstance(op, dict) and "section_break" in op for op in operations)
    default_mode = mode or (DOT if section_requested or any(section_break(p) for p in paragraphs)
                            else CONTINUOUS)
    edits = plan_edits(package, operations, plan.resolve().parent, default_mode, mode)
    refresh = bool(mode or section_requested or any(edit.kind == "numbered" for edit in edits))
    previous = {p: number_fields(p).cached() for p in original_numbers} if refresh else {}
    completed = []
    for edit in edits:
        if edit.kind == "section-break":
            for child in list(edit.paragraph):
                if child.tag != q("w:pPr"):
                    edit.paragraph.remove(child)
            ensure_style(package, "AMEquationSection", "character")
            section_marker(edit.paragraph)
            continue
        run = package.put(edit.asset, edit.old)
        if edit.old is None:
            replace_marker(edit.span, run)
            if edit.kind != "inline":
                add_display_layout(package, edit.paragraph)
            if edit.kind == "numbered":
                edit.paragraph.append(run_child("w:tab"))
                edit.paragraph.extend(number_runs(edit.profile))
                new_number = responsive_number(package, edit.paragraph, edit.paragraph)
                if edit.font:
                    set_number_font(number_fields(new_number), edit.font)
        completed.append({"kind": edit.kind, "object_sha256": hashlib.sha256(edit.asset.embedding).hexdigest()})

    if settings.get("layout") == "responsive":
        for paragraph in dict.fromkeys(run.getparent() for run in package.equations()):
            number = number_paragraph(paragraph)
            if number is not None:
                moved = responsive_number(package, paragraph, number)
                if number in previous and number is not moved:
                    previous[moved] = previous.pop(number)
    if mode or font:
        for paragraph in package.body.iter(q("w:p")):
            if numbered(paragraph):
                fields = number_fields(paragraph)
                change_number(paragraph, fields, mode or fields.mode, font)

    if refresh:
        if any(number_fields(p).mode in SEPARATORS for p in package.body.iter(q("w:p")) if numbered(p)):
            ensure_style(package, "AMEquationSection", "character")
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
    if section_requested or (refresh and any(section_break(p) for p in package.body.iter(q("w:p")))):
        set_custom_property(package, "AMEquationSection", "1")
    formats = {number_fields(p).mode for p in package.body.iter(q("w:p")) if numbered(p)} if refresh else set()
    document_mode = mode or (next(iter(formats)) if section_requested and len(formats) == 1 else None)
    if document_mode:
        set_custom_property(package, "AMEquationNumber2", AXMATH_FORMATS[document_mode])
        set_custom_property(package, "AMCustomEquationNumber", "1" if document_mode == DASH else None)

    package.save(output)
    return {"output": str(output), "equations": completed,
            "section_breaks": sum(edit.kind == "section-break" for edit in edits),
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


def export_tex(source, indexes, output, report):
    from axmath_ole import export_objects
    from axmath_tex import normalized_tex

    validate_result_paths(source, output, report)
    package = Package(source)
    equations = package.equations()
    inventory = run_list(source, package)
    selected = indexes or list(range(1, len(equations) + 1))
    if (not selected or len(set(selected)) != len(selected)
            or any(index < 1 or index > len(equations) for index in selected)):
        raise ValueError("Select unique equation indexes from the list command.")
    objects = []
    for index in selected:
        _, _, ole, _ = object_parts(equations[index - 1])
        payload = package.files[package.target(ole.get(q("r:id")), "oleObject")]
        objects.append((index, payload))
    raw, warnings = export_objects(objects)
    records = []
    for index, tex in zip(selected, raw, strict=True):
        record = inventory[index - 1]
        records.append({**record, **normalized_tex(tex, record["kind"])})
    result = {"source": str(source), "output": str(output) if output else None,
              "equations": records, "warnings": warnings}
    write_result(output, "\n\n".join(record["tex"] for record in records) + "\n")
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
    for name in ("list", "apply", "export-tex", "normalize-tex"):
        command = sub.add_parser(name)
        command.add_argument("source", type=Path)
        if name == "apply":
            command.add_argument("--plan", type=Path, required=True)
            command.add_argument("--output", type=Path, required=True)
        if name in ("export-tex", "normalize-tex"):
            command.add_argument("--output", type=Path)
        if name == "export-tex":
            command.add_argument("indexes", type=int, nargs="*")
            command.add_argument("--report", type=Path)
        if name == "normalize-tex":
            command.add_argument("--kind", choices=("inline", "display"))
    args = parser.parse_args()
    try:
        if args.command != "normalize-tex" and args.source.suffix.lower() != ".docx":
            raise ValueError("Expected a .docx source.")
        if args.command == "list":
            result = run_list(args.source)
        elif args.command == "export-tex":
            result = export_tex(args.source, args.indexes, args.output, args.report)
        elif args.command == "normalize-tex":
            result = normalize_tex(args.source, args.kind, args.output)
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
