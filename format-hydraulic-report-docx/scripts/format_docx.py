"""Normalize WordprocessingML in a DOCX copy and report caption decisions."""
import argparse
from collections import Counter
from copy import deepcopy
import json
import os
from pathlib import Path
import re
import tempfile
from zipfile import ZipFile

from lxml import etree as ET


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
BODY_FONT = "仿宋_GB2312"
TITLE_FONT = "黑体"
LATIN_FONT = "Times New Roman"
CAPTION = re.compile(
    r"^\s*(?P<kind>续表|表|图)\s*(?P<number>[0-9]+(?:\.[0-9]+)+[-－—][0-9]+)"
    r"(?![0-9])(?P<gap>[\s　]*)(?P<title>\S.*)$", re.S
)
SECTION = re.compile(r"^\s*([0-9]+\.[0-9]+)(?=[\s、．：:\u3400-\u9fff]|$)")
HEADING_NAMES = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.I)
NOT_BODY = re.compile(
    r"^(?:title|subtitle|caption|toc|目录|封面|副标题|题注|图题|表题|页眉|页脚|"
    r"footer|footnote|endnote|脚注|尾注)", re.I
)
P_ORDER = """pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr
suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct
topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind
contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment
textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange""".split()
R_ORDER = """rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow
emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position
sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout
specVanish oMath rPrChange""".split()
TABLE_ORDER = """tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize
tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout
tblCellMar tblLook tblCaption tblDescription tblPrChange""".split()
CELL_ORDER = """cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar
textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange""".split()
BODY_PATH = "word/document.xml"
DOCUMENT_RELS = "word/_rels/document.xml.rels"
CONTENT_TYPES = "[Content_Types].xml"
SECTION_ORDER = """headerReference footerReference footnotePr endnotePr type pgSz pgMar
paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg
textDirection bidi rtlGutter docGrid printerSettings sectPrChange""".split()
REPORT_MARGINS = {"top": 1616, "bottom": 1446, "left": 1417, "right": 1417,
                  "header": 1134, "footer": 1134, "gutter": 0}


def find(element, name):
    return element.find(W + name) if element is not None else None


def value(element, name="val", default=None):
    return element.get(W + name, default) if element is not None else default


def props(element, name):
    result = find(element, name)
    if result is None:
        result = ET.Element(W + name)
        element.insert(0, result)
    return result


def set_props(parent, name, attrs, order, replace=False):
    item = find(parent, name)
    if item is None:
        item = ET.Element(W + name)
        after = {W + key for key in order[order.index(name) + 1:]}
        for index, sibling in enumerate(parent):
            if sibling.tag in after:
                parent.insert(index, item)
                break
        else:
            parent.append(item)
    if replace:
        item.attrib.clear()
    for key, val in attrs.items():
        item.set(W + key, str(val))
    return item


def remove(parent, *names):
    if parent is not None:
        for name in names:
            for child in parent.findall(W + name):
                parent.remove(child)


def own(element, names):
    """Yield paragraph descendants without entering drawing text boxes or nested paragraphs."""
    wanted = {W + name for name in names}
    excluded = {W + name for name in ("p", "pPr", "rPr", "drawing", "pict", "object", "del")}
    for child in element:
        if child.tag in wanted:
            yield child
        if child.tag not in excluded:
            yield from own(child, names)


def text_nodes(paragraph):
    return [node for node in own(paragraph, ("t", "tab", "br", "cr")) if node.getparent().tag == W + "r"]


def node_text(node):
    if node.tag == W + "t":
        return node.text or ""
    return "\t" if node.tag == W + "tab" else "\n"


def visible(paragraph):
    return "".join(map(node_text, text_nodes(paragraph)))


def set_run_format(pr, font=None, size=None, bold=None, plain_table=False, heading=False):
    fonts = set_props(pr, "rFonts", {}, R_ORDER)
    for key in ("asciiTheme", "hAnsiTheme", "cstheme", "csTheme"):
        fonts.attrib.pop(W + key, None)
    if font is not None:
        fonts.attrib.pop(W + "eastAsiaTheme", None)
        fonts.set(W + "eastAsia", font)
    for key in ("ascii", "hAnsi", "cs"):
        fonts.set(W + key, LATIN_FONT)
    set_props(pr, "color", {"val": "000000"}, R_ORDER, replace=True)
    if size is not None:
        for key in ("sz", "szCs"):
            set_props(pr, key, {"val": size * 2}, R_ORDER)
    if bold is not None:
        for key in ("b", "bCs"):
            set_props(pr, key, {"val": int(bold)}, R_ORDER)
    if heading:
        for key in ("i", "iCs"):
            set_props(pr, key, {"val": 0}, R_ORDER)
    if plain_table:
        set_props(pr, "highlight", {"val": "none"}, R_ORDER)
        set_props(pr, "shd", {"val": "nil"}, R_ORDER, replace=True)


def format_runs(paragraph, font=None, size=None, bold=None, plain_table=False, heading=False):
    ppr = props(paragraph, "pPr")
    marker = set_props(ppr, "rPr", {}, P_ORDER)
    set_run_format(marker, font, size, bold, plain_table, heading)
    for run in own(paragraph, ("r",)):
        if any(child.tag in {W + "t", W + "tab", W + "sym", W + "fldChar", W + "instrText"}
               for child in run):
            set_run_format(props(run, "rPr"), font, size, bold, plain_table, heading)


def format_paragraph(paragraph, mode, bold=None):
    ppr = props(paragraph, "pPr")
    heading = isinstance(mode, int)
    table = mode == "table"
    body_text = mode == "body"
    exact = body_text or heading or mode in ("table_title", "figure")
    align = ("center" if mode in (1, "figure", "table") else
             "both" if body_text else "left")
    lines = 100 if mode == 1 else 50 if heading else 0
    spacing = {
        "before": lines * 5, "after": lines * 5, "beforeLines": lines,
        "afterLines": lines, "beforeAutospacing": 0, "afterAutospacing": 0,
        "line": 500 if exact else 240, "lineRule": "exact" if exact else "auto",
    }
    indent = {"firstLine": 560 if body_text else 0,
              "firstLineChars": 200 if body_text else 0}
    if not body_text:
        indent.update({"left": 0, "right": 0, "leftChars": 0, "rightChars": 0})
    set_props(ppr, "spacing", spacing, P_ORDER, replace=True)
    set_props(ppr, "ind", indent, P_ORDER, replace=True)
    set_props(ppr, "contextualSpacing", {"val": 0}, P_ORDER)
    set_props(ppr, "snapToGrid", {"val": 0}, P_ORDER)
    set_props(ppr, "jc", {"val": align}, P_ORDER)
    if heading:
        set_props(ppr, "outlineLvl", {"val": mode - 1}, P_ORDER)
        set_props(ppr, "keepNext", {"val": 1}, P_ORDER)
    if table:
        set_props(ppr, "shd", {"val": "nil"}, P_ORDER, replace=True)
    size = {1: 18, 2: 16, "table": 9}.get(mode, 14)
    format_runs(paragraph, BODY_FONT if table or body_text else TITLE_FONT,
                size, True if heading else bold, table, heading)


def styles_for(root):
    return {value(item, "styleId"): item for item in root.findall(W + "style")} if root is not None else {}


def style_chain(style_id, styles):
    seen = set()
    while style_id in styles and style_id not in seen:
        seen.add(style_id)
        style = styles[style_id]
        yield style
        style_id = value(find(style, "basedOn"))


def style_name(style_id, styles):
    return value(find(styles.get(style_id), "name"), default=style_id or "")


def heading_level(ppr, styles, style_id):
    outline = value(find(ppr, "outlineLvl"))
    if outline is not None:
        return int(outline) + 1
    for style in style_chain(style_id, styles):
        outline = value(find(find(style, "pPr"), "outlineLvl"))
        if outline is not None:
            return int(outline) + 1
        match = HEADING_NAMES.fullmatch(value(find(style, "name"), default=""))
        if match:
            return int(match.group(1))
    return None


def has_picture(paragraph):
    return bool(list(own(paragraph, ("drawing", "pict", "object"))))


def has_field(paragraph):
    return bool(list(own(paragraph, ("fldSimple", "fldChar", "instrText"))))


def is_blank(paragraph):
    return not (visible(paragraph).strip() or has_picture(paragraph) or has_field(paragraph)
                or list(own(paragraph, ("br", "cr"))) or
                find(find(paragraph, "pPr"), "sectPr") is not None)


def adjacent(nodes, index, direction):
    for i in range(index + direction, len(nodes) if direction > 0 else -1, direction):
        candidate = nodes[i]
        if candidate.tag in {W + "bookmarkStart", W + "bookmarkEnd", W + "proofErr"}:
            continue
        if candidate.tag == W + "p" and is_blank(candidate):
            continue
        return candidate
    return None


def replace_prefix(paragraph, match, new_number, table):
    """Replace only the label and its separator, retaining title runs and bookmarks."""
    head = match["kind"] + new_number
    title_start = match.start("title")
    runs = text_nodes(paragraph)
    position = 0
    first_text = next(node for node in runs if node.tag == W + "t")
    for node in runs:
        original = node_text(node)
        end = position + len(original)
        if node.tag == W + "t" and position < title_start:
            tail = original[max(0, title_start - position):]
            node.text = tail
            if tail:
                node.set(XML_SPACE, "preserve")
        elif node.tag != W + "t" and position < title_start:
            node.getparent().remove(node)
        position = end
    first_run = first_text.getparent()
    title_in_first_run = first_text.text or ""
    first_text.text = head if table else head + "  " + title_in_first_run
    first_text.set(XML_SPACE, "preserve")
    if table:
        index = first_run.index(first_text)
        first_run.insert(index + 1, ET.Element(W + "tab"))
        if title_in_first_run:
            tail = ET.Element(W + "t", {XML_SPACE: "preserve"})
            tail.text = title_in_first_run
            first_run.insert(index + 2, tail)


def int_attr(node, key, default=0):
    return int(value(node, key, default))


def table_area(table, section):
    page = find(section, "pgSz")
    margins = find(section, "pgMar")
    page_width = int_attr(page, "w", 11906)
    text_width = (page_width - int_attr(margins, "left", 1440)
                  - int_attr(margins, "right", 1440) - int_attr(margins, "gutter"))
    columns = find(section, "cols")
    widths = columns.findall(W + "col") if columns is not None else []
    count = max(1, int_attr(columns, "num", 1))
    if count > 1:
        text_width = (min(int_attr(col, "w") for col in widths) if widths else
                      (text_width - int_attr(columns, "space", 720) * (count - 1)) // count)
    pr = find(table, "tblPr")
    preferred = find(pr, "tblW")
    grid = find(table, "tblGrid")
    width = sum(int_attr(col, "w") for col in grid) if grid is not None else 0
    kind = value(preferred, "type")
    if kind == "dxa" and int_attr(preferred, "w") > 0:
        width = int_attr(preferred, "w")
    elif kind == "pct":
        measure = value(preferred, "w", "0")
        width = (round(text_width * float(measure[:-1]) / 100) if measure.endswith("%")
                 else text_width * int(measure) // 5000)
    width = max(1, min(width or text_width, text_width))
    alignment = value(find(pr, "jc"), default="left")
    indent = find(pr, "tblInd")
    if alignment == "center":
        left = (text_width - width) // 2
    elif alignment in ("right", "end"):
        left = text_width - width
    else:
        left = max(0, min(int_attr(indent, "w"), text_width - width))
    return left, text_width - width - left, width


def position_table_title(paragraph, table, section):
    ppr = props(paragraph, "pPr")
    left, right, width = table_area(table, section)
    set_props(ppr, "ind", {"left": left, "right": right, "firstLine": 0}, P_ORDER, replace=True)
    tabs = set_props(ppr, "tabs", {}, P_ORDER)
    for item in list(tabs):
        tabs.remove(item)
    ET.SubElement(tabs, W + "tab", {W + "val": "center", W + "pos": str(left + width // 2)})
    set_props(ppr, "keepNext", {"val": 1}, P_ORDER)
    set_props(ppr, "keepLines", {"val": 1}, P_ORDER)


def normalize_table(table, header_count):
    pr = props(table, "tblPr")
    set_props(pr, "tblStyle", {"val": "HydraulicReportTable"}, TABLE_ORDER)
    set_props(pr, "tblLook", {"val": "0600", "noHBand": 1, "noVBand": 1}, TABLE_ORDER, replace=True)
    set_props(pr, "shd", {"val": "nil"}, TABLE_ORDER, replace=True)
    borders = set_props(pr, "tblBorders", {}, TABLE_ORDER)
    borders.clear()
    for key in ("top", "left", "bottom", "right", "insideH", "insideV"):
        ET.SubElement(borders, W + key, {
            W + "val": "single", W + "sz": "4" if key.startswith("inside") else "12",
            W + "color": "000000", W + "space": "0",
        })
    for i, row in enumerate(table.findall(W + "tr")):
        original_header = find(find(row, "trPr"), "tblHeader")
        header = i < header_count or (original_header is not None and value(original_header) != "0")
        exceptions = find(row, "tblPrEx")
        remove(exceptions, "tblBorders", "shd")
        for cell in row.findall(W + "tc"):
            tcpr = props(cell, "tcPr")
            cell_borders = find(tcpr, "tcBorders")
            if cell_borders is not None:
                for border in list(cell_borders):
                    if border.tag not in (W + "tl2br", W + "tr2bl"):
                        cell_borders.remove(border)
                if not len(cell_borders):
                    tcpr.remove(cell_borders)
            set_props(tcpr, "shd", {"val": "nil"}, CELL_ORDER, replace=True)
            set_props(tcpr, "vAlign", {"val": "center"}, CELL_ORDER)
            for p in cell.iter(W + "p"):
                if next(p.iterancestors(W + "tc"), None) is not cell:
                    continue
                if has_picture(p) or p.find(M + "oMathPara") is not None:
                    format_runs(p, BODY_FONT, 9, True if header else None, True)
                else:
                    format_paragraph(p, "table", True if header else None)


def ensure_table_style(styles):
    if "HydraulicReportTable" not in styles_for(styles):
        style = ET.SubElement(styles, W + "style", {W + "type": "table", W + "styleId": "HydraulicReportTable"})
        ET.SubElement(style, W + "name", {W + "val": "水工报告表格"})


def section_map(nodes):
    section = None
    result = {}
    for node in reversed(nodes):
        if node.tag == W + "sectPr":
            section = node
        elif node.tag == W + "p":
            boundary = find(find(node, "pPr"), "sectPr")
            if boundary is not None:
                section = boundary
        result[node] = section
    return result


def plain_caption(paragraph):
    allowed = {"pPr", "r", "t", "rPr", "tab", "br", "cr", "proofErr", "bookmarkStart", "bookmarkEnd"}
    for child in paragraph:
        if child.tag == W + "pPr":
            continue
        if child.tag not in {W + key for key in allowed}:
            return False
        if child.tag == W + "r" and any(node.tag not in {W + key for key in allowed} for node in child):
            return False
    return True


def starts_after_tab_label(paragraph, match):
    return visible(paragraph)[match.end("number"):match.start("title")] == "\t"


def apply_body(root, styles, overrides, audit, renumber):
    body = find(root, "body")
    if body is None:
        raise ValueError("主文档没有正文节点")
    nodes = list(body)
    sections = section_map(nodes)
    plans = []
    stats, sequence = Counter(), Counter()
    warnings, links, heading_list = [], [], []
    attached = set()
    prefix = None
    previous_table = None
    paragraph_number = 0
    stylesheet = styles_for(styles)
    heading_overrides = overrides.get("headings", {})
    skip = set(overrides.get("skip_paragraphs", []))
    for index, p in enumerate(nodes):
        if p.tag != W + "p":
            continue
        paragraph_number += 1
        if paragraph_number in skip:
            continue
        ppr = find(p, "pPr")
        style_id = value(find(ppr, "pStyle"))
        text = visible(p)
        override = heading_overrides.get(str(paragraph_number), {})
        style = style_name(style_id, stylesheet)
        match = CAPTION.fullmatch(text)
        picture = has_picture(p)
        mode = None
        if override or not (match or picture):
            mode = override.get("level") or heading_level(ppr, stylesheet, style_id)
            # Outline value 9 explicitly means body text.
            if mode == 10:
                mode = None
        if mode in (1, 2, 3, 4):
            if mode in (1, 2):
                section_match = SECTION.match(text) if mode == 2 else None
                prefix = override.get("prefix") or (section_match.group(1) if section_match else None)
                previous_table = None
            heading_list.append({"段": paragraph_number, "层级": mode, "节号": prefix, "文本": text.strip()[:120]})
            stats[f"{mode}级标题"] += 1
            plans.append((p, mode))
        elif match is not None and not picture:
            continuation = match["kind"] == "续表"
            table_title = match["kind"] != "图"
            target = adjacent(nodes, index, 1 if table_title else -1)
            if target is not None and ((table_title and target.tag == W + "tbl")
                                       or (not table_title and target.tag == W + "p" and has_picture(target))):
                attached.add(target)
            else:
                warnings.append(f"正文段 {paragraph_number} 的题注与相应对象位置待核对")
                plans.append((p, "table_title" if table_title else "figure"))
                continue
            old = match["number"]
            number = old
            if continuation:
                if previous_table is not None and previous_table[0] == old:
                    number = previous_table[1]
                else:
                    warnings.append(f"正文段 {paragraph_number} 的续表未匹配上方主表")
            elif prefix:
                key = (prefix, match["kind"])
                sequence[key] += 1
                candidate = prefix + "-" + str(sequence[key])
                if audit or renumber:
                    number = candidate
            else:
                warnings.append(f"正文段 {paragraph_number} 的二级节号待核对")
            simple = plain_caption(p)
            if not simple:
                warnings.append(f"正文段 {paragraph_number} 含域、修订或特殊结构，题注编号及分隔待核对")
            if table_title and not continuation:
                previous_table = (old, number if simple or audit else old)
            if table_title and find(find(target, "tblPr"), "tblpPr") is not None:
                warnings.append(f"正文段 {paragraph_number} 对应浮动表，核对表题对齐")
            links.append({"段": paragraph_number, "原编号": match["kind"] + old,
                          "拟用编号": match["kind"] + number, "可自动改写": simple})
            stats["续表题" if continuation else "表题" if table_title else "图题"] += 1
            if not audit:
                if simple:
                    replace_prefix(p, match, number, table_title)
                format_paragraph(p, "table_title" if table_title else "figure")
                if table_title and (simple or starts_after_tab_label(p, match)):
                    position_table_title(p, target, sections.get(target))
                elif not table_title:
                    set_props(props(target, "pPr"), "keepNext", {"val": 1}, P_ORDER)
        elif re.match(r"^\s*(?:续表|表\s*\d|图\s*\d)", text) and (NOT_BODY.match(style) or
                index + 1 < len(nodes) and nodes[index + 1].tag == W + "tbl" or
                index > 0 and nodes[index - 1].tag == W + "p" and has_picture(nodes[index - 1])):
            warnings.append(f"正文段 {paragraph_number} 疑似特殊题注或续表，核对编号和位置")
            plans.append((p, "figure" if text.lstrip().startswith("图") else "table_title"))
        elif text.strip() and not (picture or mode or
                                   NOT_BODY.match(style) or
                                   p.find(M + "oMathPara") is not None):
            stats["正文"] += 1
            plans.append((p, "body"))
        else:
            plans.append((p, "aux"))
    if not audit:
        for paragraph, mode in plans:
            if mode == "aux":
                if visible(paragraph).strip():
                    format_runs(paragraph)
            else:
                format_paragraph(paragraph, mode)
    width_overrides = overrides.get("table_header_rows", {})
    main_tables = [node for node in nodes if node.tag == W + "tbl"]
    table_numbers = {table: index for index, table in enumerate(main_tables, 1)}
    for table in body.iter(W + "tbl"):
        i = table_numbers.get(table)
        rows = table.findall(W + "tr")
        stats["表格"] += 1
        if i and table not in attached:
            warnings.append(f"正文表 {i} 未识别到独立上方表题，可能是续表或布局表")
        header_count = width_overrides.get(str(i), min(1, len(rows))) if i else min(1, len(rows))
        if type(header_count) is not int or not 0 <= header_count <= len(rows):
            raise ValueError(f"正文表 {i} 的表头行数不在 0–{len(rows)} 范围内")
        if not audit:
            normalize_table(table, header_count)
    for node in nodes:
        if node.tag == W + "p" and has_picture(node) and node not in attached:
            stats["无相邻可识别图题的对象段"] += 1
    changes = Counter(link["原编号"] for link in links if not link["原编号"].startswith("续表"))
    for label in sorted(key for key, count in changes.items() if count > 1):
        warnings.append(f"{label} 在多个题注中出现，逐一核对正文引用")
    stats["编号变化"] = sum(link["原编号"] != link["拟用编号"] for link in links)
    return {"汇总": dict(stats), "标题": heading_list, "题注": links, "核对项": warnings}


def read_xml(package, path):
    if path not in package.namelist():
        return None
    parser = ET.XMLParser(resolve_entities=False, no_network=True)
    return ET.fromstring(package.read(path), parser).getroottree()


def xml_bytes(tree):
    return ET.tostring(tree, encoding="UTF-8", xml_declaration=True, standalone=True)


def report_body_start(body, styles, overrides):
    stylesheet = styles_for(styles)
    paragraph_number = 0
    for index, paragraph in enumerate(body):
        if paragraph.tag != W + "p":
            continue
        paragraph_number += 1
        if paragraph_number in overrides.get("skip_paragraphs", []):
            continue
        ppr = find(paragraph, "pPr")
        override = overrides.get("headings", {}).get(str(paragraph_number), {})
        level = override.get("level") or heading_level(ppr, stylesheet, value(find(ppr, "pStyle")))
        if level == 1 and re.sub(r"\s+", "", visible(paragraph)) not in ("目录", ""):
            return index
    raise ValueError("正式版需要以一级标题标明正文的第一章")


def add_report_part(rels, types, parts, kind, filename, paragraph):
    relation_type = f"{REL}/{kind}"
    relation = next((item for item in rels if item.tag == PKG_REL + "Relationship"
                     and item.get("Target") == filename and item.get("Type") == relation_type
                     and item.get("TargetMode", "Internal") == "Internal"), None)
    if relation is None:
        used_ids = {item.get("Id") for item in rels}
        index = next(i for i in range(1, len(used_ids) + 2) if f"rId{i}" not in used_ids)
        relation = ET.SubElement(rels, PKG_REL + "Relationship", {
            "Id": f"rId{index}", "Target": filename, "Type": relation_type,
        })
    path = f"word/{filename}"
    if not any(item.get("PartName") == f"/{path}" for item in types):
        ET.SubElement(types, TYPES + "Override", {
            "PartName": f"/{path}",
            "ContentType": f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml",
        })
    root = ET.Element(W + ("hdr" if kind == "header" else "ftr"), nsmap={"w": W[1:-1]})
    root.append(paragraph)
    parts[path] = xml_bytes(root)
    return relation.get("Id")


def layout_section(section, header_id, footer_id, start=None):
    remove(section, "headerReference", "footerReference", "titlePg", "pgNumType")
    for kind, part_id in (("header", header_id), ("footer", footer_id)):
        order = SECTION_ORDER.index(f"{kind}Reference")
        for variant in ("default", "even"):
            reference = ET.Element(W + f"{kind}Reference", {
                W + "type": variant, f"{{{REL}}}id": part_id,
            })
            index = next((i for i, child in enumerate(section)
                          if ET.QName(child).localname in SECTION_ORDER[order + 1:]), len(section))
            section.insert(index, reference)
    set_props(section, "pgMar", REPORT_MARGINS, SECTION_ORDER, replace=True)
    if start is not None:
        set_props(section, "pgNumType", {"fmt": "decimal", "start": start}, SECTION_ORDER)


def add_contents(body, styles, section):
    page = find(section, "pgSz")
    width = int_attr(page, "w", 11906) - REPORT_MARGINS["left"] - REPORT_MARGINS["right"]
    for level in (1, 2):
        name = f"toc {level}"
        existing = next((s for s in styles.findall(W + "style")
                         if value(s, "styleId", "").lower() == f"toc{level}"
                         or value(find(s, "name"), default="").lower() == name), None)
        if existing is None:
            existing = ET.SubElement(styles, W + "style", {
                W + "type": "paragraph", W + "styleId": f"TOC{level}",
            })
        name_element = find(existing, "name")
        if name_element is None:
            name_element = ET.SubElement(existing, W + "name")
        name_element.set(W + "val", name)
        ppr = set_props(existing, "pPr", {}, ["pPr", "rPr", "tblPr", "trPr", "tcPr"])
        set_props(ppr, "spacing", {"line": 500, "lineRule": "exact", "before": 0, "after": 0,
                                  "beforeLines": 0, "afterLines": 0}, P_ORDER, replace=True)
        set_props(ppr, "ind", {"left": 0, "right": 0, "firstLine": 0 if level == 1 else 280,
                              "firstLineChars": 0 if level == 1 else 100}, P_ORDER, replace=True)
        tabs = set_props(ppr, "tabs", {}, P_ORDER)
        tabs.clear()
        ET.SubElement(tabs, W + "tab", {W + "val": "right", W + "leader": "dot", W + "pos": str(width)})
        set_props(ppr, "jc", {"val": "left"}, P_ORDER)
        set_props(ppr, "outlineLvl", {"val": 9}, P_ORDER)
        set_run_format(set_props(existing, "rPr", {}, ["rPr", "tblPr", "trPr", "tcPr"]),
                       BODY_FONT, 16 if level == 1 else 14, level == 1, heading=True)
    title = ET.Element(W + "p")
    ET.SubElement(ET.SubElement(title, W + "r"), W + "t", {XML_SPACE: "preserve"}).text = "目  录"
    format_paragraph(title, 2)
    ppr = find(title, "pPr")
    set_props(ppr, "jc", {"val": "center"}, P_ORDER)
    set_props(ppr, "outlineLvl", {"val": 9}, P_ORDER)
    body.insert(0, title)
    field = ET.Element(W + "p")
    for element, attrs, text in (
        ("fldChar", {W + "fldCharType": "begin", W + "dirty": "true"}, None),
        ("instrText", {XML_SPACE: "preserve"}, r' TOC \o "1-2" \h \u '),
        ("fldChar", {W + "fldCharType": "separate"}, None),
        ("fldChar", {W + "fldCharType": "end"}, None),
    ):
        ET.SubElement(ET.SubElement(field, W + "r"), W + element, attrs).text = text
    body.insert(1, field)


def apply_report_layout(package, body, stylesheet, report_name, body_start, parts):
    for node in list(body)[:body_start]:
        body.remove(node)
    terminal = find(body, "sectPr")
    if terminal is None:
        terminal = ET.SubElement(body, W + "sectPr")
    sections = [section for p in body.findall(W + "p")
                if (section := find(find(p, "pPr"), "sectPr")) is not None]
    sections.append(terminal)
    rels = read_xml(package, DOCUMENT_RELS)
    rels_root = rels.getroot() if rels is not None else ET.Element(PKG_REL + "Relationships")
    types = read_xml(package, CONTENT_TYPES)
    header = ET.Element(W + "p")
    ET.SubElement(ET.SubElement(header, W + "r"), W + "t").text = report_name
    footer = ET.Element(W + "p")
    page_field = ET.SubElement(footer, W + "fldSimple", {W + "instr": " PAGE "})
    ET.SubElement(ET.SubElement(page_field, W + "r"), W + "t").text = "1"
    blank = ET.Element(W + "p")
    for p in (header, footer, blank):
        set_props(props(p, "pPr"), "jc", {"val": "center"}, P_ORDER)
        set_props(find(p, "pPr"), "spacing", {"before": 0, "after": 0}, P_ORDER)
        format_runs(p, BODY_FONT, 10, False, heading=True)
    header_id = add_report_part(rels_root, types.getroot(), parts, "header", "hydraulic-header.xml", header)
    footer_id = add_report_part(rels_root, types.getroot(), parts, "footer", "hydraulic-footer.xml", footer)
    blank_id = add_report_part(rels_root, types.getroot(), parts, "footer", "hydraulic-toc-footer.xml", blank)
    parts[DOCUMENT_RELS] = xml_bytes(rels_root)
    parts[CONTENT_TYPES] = xml_bytes(types)
    for index, section in enumerate(sections):
        layout_section(section, header_id, footer_id, start=1 if index == 0 else None)
    set_props(sections[0], "type", {"val": "nextPage"}, SECTION_ORDER)
    toc_section = deepcopy(sections[0])
    layout_section(toc_section, header_id, blank_id)
    remove(toc_section, "pgBorders", "lnNumType", "vAlign", "cols", "sectPrChange")
    set_props(toc_section, "cols", {"num": 1}, SECTION_ORDER)
    add_contents(body, stylesheet, toc_section)
    boundary = ET.Element(W + "p")
    ppr = props(boundary, "pPr")
    set_props(ppr, "spacing", {"before": 0, "after": 0, "line": 20, "lineRule": "exact"}, P_ORDER)
    ppr.append(toc_section)
    body.insert(2, boundary)


def run(source, output=None, overrides=None, renumber=False, report_name=None):
    with ZipFile(source) as package:
        document = read_xml(package, BODY_PATH)
        stylesheet = read_xml(package, "word/styles.xml")
        if document is None or stylesheet is None:
            raise ValueError("需要含主文档和样式部件的 Word DOCX")
        audit = output is None
        overrides = overrides or {}
        body = find(document.getroot(), "body")
        body_start = None
        if report_name is not None:
            if not report_name.strip() or body is None or not len(body):
                raise ValueError("正式版需要报告名称和正文")
            body_start = report_body_start(body, stylesheet.getroot(), overrides)
            for section in body.iter(W + "sectPr"):
                set_props(section, "pgMar", REPORT_MARGINS, SECTION_ORDER, replace=True)
        report = apply_body(document.getroot(), stylesheet.getroot(), overrides, audit, renumber)
        if body_start is not None:
            report["正式版"] = {"目录层级": 2, "首章前移除的正文块数": body_start, "正文起始页码": 1}
        if audit:
            return report
        modified = {}
        if body_start is not None:
            apply_report_layout(package, body, stylesheet.getroot(), report_name.strip(), body_start, modified)
        ensure_table_style(stylesheet.getroot())
        modified["word/styles.xml"] = xml_bytes(stylesheet)
        numbering = read_xml(package, "word/numbering.xml")
        if numbering is not None:
            for level in numbering.iter(W + "lvl"):
                if value(find(level, "numFmt")) in ("bullet", "none"):
                    continue
                label_format = find(level, "rPr")
                if label_format is None:
                    label_format = ET.SubElement(level, W + "rPr")
                set_run_format(label_format)
            modified["word/numbering.xml"] = xml_bytes(numbering)
        auxiliary = re.compile(r"word/(?:header\d+|footer\d+|footnotes|endnotes)\.xml$")
        for filename in package.namelist():
            if auxiliary.fullmatch(filename):
                tree = read_xml(package, filename)
                for paragraph in tree.iter(W + "p"):
                    if visible(paragraph).strip() or has_field(paragraph):
                        format_runs(paragraph)
                modified[filename] = xml_bytes(tree)
        for paragraph in document.iter(W + "p"):
            if any(parent.tag == W + "txbxContent" for parent in paragraph.iterancestors()):
                format_runs(paragraph)
        modified[BODY_PATH] = xml_bytes(document)
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix=".docx", delete=False) as temp:
            temp_path = Path(temp.name)
        try:
            with ZipFile(temp_path, "w") as result:
                for info in package.infolist():
                    data = modified.get(info.filename)
                    result.writestr(info, data if data is not None else package.read(info))
                for filename in modified.keys() - set(package.namelist()):
                    result.writestr(filename, modified[filename])
            os.replace(temp_path, output)
        finally:
            temp_path.unlink(missing_ok=True)
    return report


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source", type=Path)
    cli.add_argument("output", type=Path, nargs="?")
    cli.add_argument("--audit", action="store_true", help="Print the formatting and proposed caption plan")
    cli.add_argument("--renumber", action="store_true", help="Apply verified chapter-based numbering")
    cli.add_argument("--overrides", type=Path, help="JSON with verified document-specific overrides")
    cli.add_argument("--report-name", help="Build the submission layout and use this name in the header")
    args = cli.parse_args()
    if args.audit == (args.output is not None):
        cli.error("specify --audit or an output DOCX path")
    if args.output is not None:
        if args.source.suffix.lower() != ".docx" or args.output.suffix.lower() != ".docx":
            cli.error("input and output must be DOCX files")
        if args.source.resolve() == args.output.resolve() or (
            args.output.exists() and os.path.samefile(args.source, args.output)
        ):
            cli.error("output must differ from input")
    overrides = json.loads(args.overrides.read_text(encoding="utf-8-sig")) if args.overrides else {}
    for override in overrides.get("headings", {}).values():
        if override.get("level") not in (1, 2, 3, 4):
            cli.error("heading level must be 1–4")
        if "prefix" in override and (override["level"] != 2 or
                not re.fullmatch(r"[0-9]+\.[0-9]+", override["prefix"])):
            cli.error("prefix must be a level 2 section number such as 5.1")
    result = run(args.source, args.output, overrides, args.renumber, args.report_name)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()

