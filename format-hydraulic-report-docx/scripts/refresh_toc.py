"""Cache actual DOCX contents and page numbers without round-tripping the document."""
import argparse
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree as ET
from pypdf import PdfReader

from format_docx import (
    BODY_PATH, P_ORDER, W, XML_SPACE, find, heading_level, props, read_xml, set_props,
    styles_for, value, visible, xml_bytes,
)


def rendered_entries(soffice, source, work, profile):
    pdf = work / (source.stem + ".pdf")
    pdf.unlink(missing_ok=True)
    result = subprocess.run([
        str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless",
        "--convert-to", "pdf", "--outdir", str(work), str(source),
    ], capture_output=True, timeout=180)
    if result.returncode or not pdf.is_file():
        diagnostic = (result.stdout + result.stderr).decode(errors="replace").strip()
        raise ValueError(f"LibreOffice 未生成用于核实目录的 PDF：{diagnostic}")
    reader = PdfReader(pdf)
    outline = reader.outline
    entries = []
    for index, item in enumerate(outline):
        if isinstance(item, list):
            continue
        entries.append((1, item.title, reader.get_destination_page_number(item)))
        if index + 1 < len(outline) and isinstance(outline[index + 1], list):
            entries.extend((2, sub.title, reader.get_destination_page_number(sub))
                           for sub in outline[index + 1] if not isinstance(sub, list))
    if not entries or entries[0][2] < 1 or any(page < entries[0][2] for _, _, page in entries):
        raise ValueError("未找到位于目录之后的正文标题，请检查分页和大纲级别")
    start = entries[0][2]
    return [(level, title, page - start + 1) for level, title, page in entries]


def normalized(text):
    return re.sub(r"\s+", "", text)


def write_cache(source, destination, entries):
    with ZipFile(source) as package:
        tree = read_xml(package, BODY_PATH)
        body = find(tree.getroot(), "body")
        styles = styles_for(read_xml(package, "word/styles.xml").getroot())
        toc_styles = {value(find(style, "name"), default="").lower(): style_id
                      for style_id, style in styles.items()}
        # The unpopulated TOC produced by the formatter is one paragraph at the front.
        field = body[1]
        if not any((node.text or "").lstrip().startswith("TOC ")
                   for node in field.iter(W + "instrText")):
            raise ValueError("请先使用 --report-name 生成含空目录域的报告")
        headings = []
        for paragraph in body.findall(W + "p"):
            ppr = find(paragraph, "pPr")
            level = heading_level(ppr, styles, value(find(ppr, "pStyle")))
            if level in (1, 2) and visible(paragraph).strip():
                headings.append((level, paragraph))
        if len(headings) != len(entries):
            raise ValueError("PDF 大纲与正文标题数量不一致，请在 Word 中更新目录")
        existing = list(tree.iter(W + "bookmarkStart"))
        used_names = {value(mark, "name") for mark in existing}
        mark_id = max((int(value(mark, "id")) for mark in existing), default=-1)
        next(field.iter(W + "fldChar")).attrib.pop(W + "dirty", None)
        last = field[-1]
        field.remove(last)
        for i, ((level, title, page), (expected, heading)) in enumerate(zip(entries, headings), 1):
            if level != expected or not normalized(title).endswith(normalized(visible(heading))):
                raise ValueError(f"目录条目与正文标题不一致：{title}")
            mark_id += 1
            name = f"_HydraulicToc{mark_id}"
            while name in used_names:
                mark_id += 1
                name = f"_HydraulicToc{mark_id}"
            heading.insert(int(find(heading, "pPr") is not None), ET.Element(
                W + "bookmarkStart", {W + "id": str(mark_id), W + "name": name}))
            ET.SubElement(heading, W + "bookmarkEnd", {W + "id": str(mark_id)})
            item = field if i == 1 else ET.Element(W + "p")
            if i != 1:
                body.insert(i, item)
            set_props(props(item, "pPr"), "pStyle", {"val": toc_styles[f"toc {level}"]}, P_ORDER)
            link = ET.SubElement(item, W + "hyperlink", {W + "anchor": name})
            ET.SubElement(ET.SubElement(link, W + "r"), W + "t", {XML_SPACE: "preserve"}).text = title
            ET.SubElement(ET.SubElement(link, W + "r"), W + "tab")
            ET.SubElement(ET.SubElement(link, W + "r"), W + "t").text = str(page)
        item.append(last)
        document_bytes = xml_bytes(tree)
        with ZipFile(destination, "w") as updated:
            for member in package.infolist():
                data = document_bytes if member.filename == BODY_PATH else package.read(member)
                updated.writestr(member, data)


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source", type=Path)
    cli.add_argument("output", type=Path)
    cli.add_argument("--soffice", required=True, type=Path)
    args = cli.parse_args()
    if args.source.resolve() == args.output.resolve():
        cli.error("input and output must differ")
    if args.source.suffix.lower() != ".docx" or args.output.suffix.lower() != ".docx":
        cli.error("input and output must be DOCX files")
    with TemporaryDirectory(dir=args.output.parent, prefix="hydraulic-toc-") as folder:
        work = Path(folder).resolve()
        profile = work / "lo"
        candidate = work / "updated.docx"
        entries = rendered_entries(args.soffice.resolve(), args.source.resolve(), work, profile)
        for _ in range(3):
            write_cache(args.source, candidate, entries)
            checked = rendered_entries(args.soffice.resolve(), candidate, work, profile)
            if checked == entries:
                candidate.replace(args.output)
                print(f"已按后台分页核对 {len(entries)} 项目录")
                return
            entries = checked
        raise ValueError("目录分页未稳定，请在 Word 中更新目录")


if __name__ == "__main__":
    main()
