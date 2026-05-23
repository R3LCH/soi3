from __future__ import annotations

import copy
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
PANDOC = ROOT / ".venv/lib/python3.12/site-packages/pypandoc/files/pandoc"
COVER = ROOT / "first_page.docx"
BODY_MD = ROOT / "build/report_body.md"
BODY_DOCX = ROOT / "build/report-body.docx"
REFERENCE = ROOT / "build/reference.docx"
FINAL_DOCX = ROOT / "output/music_survey_report.docx"
FINAL_PDF = ROOT / "output/music_survey_report.pdf"

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
ET.register_namespace("w", NS["w"])
ET.register_namespace("r", NS["r"])


def q(name: str) -> str:
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def make_body_markdown() -> None:
    text = (ROOT / "build/report.md").read_text(encoding="utf-8")
    marker = "# ОГЛАВЛЕНИЕ"
    idx = text.index(marker)
    body = "---\nlang: ru-RU\n---\n\n" + text[idx:]
    BODY_MD.write_text(body, encoding="utf-8")


def run_pandoc() -> None:
    subprocess.run(
        [
            str(PANDOC),
            str(BODY_MD),
            "-o",
            str(BODY_DOCX),
            "--reference-doc",
            str(REFERENCE),
            "--resource-path=build:figures:output",
            "--syntax-highlighting=none",
        ],
        cwd=ROOT,
        check=True,
    )


def set_page_number_field(paragraph: ET.Element) -> None:
    for child in list(paragraph):
        paragraph.remove(child)
    ppr = ET.SubElement(paragraph, q("w:pPr"))
    jc = ET.SubElement(ppr, q("w:jc"))
    jc.set(q("w:val"), "center")
    run = ET.SubElement(paragraph, q("w:r"))
    begin = ET.SubElement(run, q("w:fldChar"))
    begin.set(q("w:fldCharType"), "begin")
    instr = ET.SubElement(run, q("w:instrText"))
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = " PAGE "
    end = ET.SubElement(run, q("w:fldChar"))
    end.set(q("w:fldCharType"), "end")


def make_toc_field_paragraphs(entries: list[str]) -> list[ET.Element]:
    begin_p = ET.Element(q("w:p"))
    run = ET.SubElement(begin_p, q("w:r"))
    begin = ET.SubElement(run, q("w:fldChar"))
    begin.set(q("w:fldCharType"), "begin")
    instr = ET.SubElement(run, q("w:instrText"))
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    separate = ET.SubElement(run, q("w:fldChar"))
    separate.set(q("w:fldCharType"), "separate")

    result: list[ET.Element] = [begin_p]
    for idx, entry in enumerate(entries, start=3):
        p = ET.Element(q("w:p"))
        ppr = ET.SubElement(p, q("w:pPr"))
        tabs = ET.SubElement(ppr, q("w:tabs"))
        tab = ET.SubElement(tabs, q("w:tab"))
        tab.set(q("w:val"), "right")
        tab.set(q("w:leader"), "dot")
        tab.set(q("w:pos"), "9000")
        ind = ET.SubElement(ppr, q("w:ind"))
        ind.set(q("w:firstLine"), "0")
        r = ET.SubElement(p, q("w:r"))
        t = ET.SubElement(r, q("w:t"))
        t.text = entry
        r_tab = ET.SubElement(p, q("w:r"))
        ET.SubElement(r_tab, q("w:tab"))
        r_page = ET.SubElement(p, q("w:r"))
        page = ET.SubElement(r_page, q("w:t"))
        page.text = str(idx)
        result.append(p)

    end_p = ET.Element(q("w:p"))
    end_run = ET.SubElement(end_p, q("w:r"))
    end = ET.SubElement(end_run, q("w:fldChar"))
    end.set(q("w:fldCharType"), "end")
    result.append(end_p)

    page_break = ET.Element(q("w:p"))
    br_run = ET.SubElement(page_break, q("w:r"))
    br = ET.SubElement(br_run, q("w:br"))
    br.set(q("w:type"), "page")
    result.append(page_break)
    return result


def patch_body_footer(docx_path: Path) -> None:
    tmp = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/footer1.xml":
                root = ET.fromstring(data)
                p = root.find("w:p", NS)
                if p is None:
                    p = ET.SubElement(root, q("w:p"))
                set_page_number_field(p)
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    tmp.replace(docx_path)


def text_of(element: ET.Element) -> str:
    return "".join(t.text or "" for t in element.findall(".//w:t", NS))


def set_paragraph_text(paragraph: ET.Element, new_text: str) -> None:
    texts = paragraph.findall(".//w:t", NS)
    if not texts:
        run = ET.SubElement(paragraph, q("w:r"))
        texts = [ET.SubElement(run, q("w:t"))]
    texts[0].text = new_text
    for t in texts[1:]:
        t.text = ""


def format_cover_topic(paragraph: ET.Element) -> None:
    ppr = ensure_ppr(paragraph)
    for tag in ["w:pStyle", "w:tabs", "w:numPr"]:
        node = ppr.find(tag, NS)
        if node is not None:
            ppr.remove(node)
    ind = ppr.find("w:ind", NS)
    if ind is None:
        ind = ET.SubElement(ppr, q("w:ind"))
    ind.set(q("w:left"), "1110")
    ind.set(q("w:right"), "822")
    ind.set(q("w:firstLine"), "0")
    jc = ppr.find("w:jc", NS)
    if jc is None:
        jc = ET.SubElement(ppr, q("w:jc"))
    jc.set(q("w:val"), "center")
    spacing = ppr.find("w:spacing", NS)
    if spacing is None:
        spacing = ET.SubElement(ppr, q("w:spacing"))
    spacing.set(q("w:before"), "120")
    spacing.set(q("w:after"), "0")
    for run in paragraph.findall("w:r", NS):
        rpr = run.find("w:rPr", NS)
        if rpr is None:
            rpr = ET.Element(q("w:rPr"))
            run.insert(0, rpr)
        bold = rpr.find("w:b", NS)
        if bold is None:
            bold = ET.SubElement(rpr, q("w:b"))
        bold.set(q("w:val"), "1")
        size = rpr.find("w:sz", NS)
        if size is None:
            size = ET.SubElement(rpr, q("w:sz"))
        size.set(q("w:val"), "24")
        size_cs = rpr.find("w:szCs", NS)
        if size_cs is None:
            size_cs = ET.SubElement(rpr, q("w:szCs"))
        size_cs.set(q("w:val"), "24")


def patch_cover_content(cover_body: ET.Element) -> None:
    for p in cover_body.findall("w:p", NS):
        txt = text_of(p)
        if "ПО ПРАКТИЧЕСКОМУ ЗАНЯТИЮ" in txt:
            set_paragraph_text(p, "ПО ПРАКТИЧЕСКОМУ ЗАНЯТИЮ № 3.")
        elif txt.startswith("Тема:"):
            set_paragraph_text(p, "Тема: Музыкальные предпочтения студентов")
            format_cover_topic(p)


def relationship_map(rels_xml: bytes) -> dict[str, tuple[str, str]]:
    rels = ET.fromstring(rels_xml)
    result = {}
    for rel in rels.findall("rel:Relationship", NS):
        result[rel.attrib["Id"]] = (rel.attrib["Type"], rel.attrib["Target"])
    return result


def next_rid(rels_root: ET.Element) -> int:
    max_id = 0
    for rel in rels_root.findall("rel:Relationship", NS):
        rid = rel.attrib.get("Id", "")
        match = re.fullmatch(r"rId(\d+)", rid)
        if match:
            max_id = max(max_id, int(match.group(1)))
    return max_id + 1


def copy_cover_resources_and_rewrite_ids(
    cover_zip: zipfile.ZipFile,
    body_zip: zipfile.ZipFile,
    out_zip: zipfile.ZipFile,
    cover_root: ET.Element,
    body_rels_root: ET.Element,
) -> None:
    cover_rels = relationship_map(cover_zip.read("word/_rels/document.xml.rels"))
    rid_map: dict[str, str] = {}
    rid_num = next_rid(body_rels_root)
    existing_names = set(body_zip.namelist())

    for old_rid, (rel_type, target) in cover_rels.items():
        if not target.startswith("media/"):
            continue
        old_name = f"word/{target}"
        suffix = Path(target).suffix
        new_target = f"media/cover_{old_rid}{suffix}"
        new_name = f"word/{new_target}"
        while new_name in existing_names:
            rid_num += 1
            new_target = f"media/cover_{old_rid}_{rid_num}{suffix}"
            new_name = f"word/{new_target}"
        out_zip.writestr(new_name, cover_zip.read(old_name))
        new_rid = f"rId{rid_num}"
        rid_num += 1
        rel = ET.SubElement(body_rels_root, f"{{{NS['rel']}}}Relationship")
        rel.set("Id", new_rid)
        rel.set("Type", rel_type)
        rel.set("Target", new_target)
        rid_map[old_rid] = new_rid

    for elem in cover_root.iter():
        for attr_name, attr_val in list(elem.attrib.items()):
            if attr_name.startswith(f"{{{NS['r']}}}") and attr_val in rid_map:
                elem.set(attr_name, rid_map[attr_val])


def hide_cover_table_borders(element: ET.Element) -> None:
    for tbl in element.findall(".//w:tbl", NS):
        tbl_pr = tbl.find("w:tblPr", NS)
        if tbl_pr is None:
            tbl_pr = ET.SubElement(tbl, q("w:tblPr"))
        borders = tbl_pr.find("w:tblBorders", NS)
        if borders is None:
            borders = ET.SubElement(tbl_pr, q("w:tblBorders"))
        for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
            node = borders.find(f"w:{side}", NS)
            if node is None:
                node = ET.SubElement(borders, q(f"w:{side}"))
            node.set(q("w:val"), "nil")


def merge_cover_and_body() -> None:
    tmp = FINAL_DOCX.with_suffix(".merged.tmp.docx")
    with zipfile.ZipFile(COVER, "r") as cover_zip, zipfile.ZipFile(BODY_DOCX, "r") as body_zip, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out_zip:
        body_document = ET.fromstring(body_zip.read("word/document.xml"))
        cover_document = ET.fromstring(cover_zip.read("word/document.xml"))
        body_rels_root = ET.fromstring(body_zip.read("word/_rels/document.xml.rels"))

        body_body = body_document.find("w:body", NS)
        cover_body = cover_document.find("w:body", NS)
        if body_body is None or cover_body is None:
            raise RuntimeError("DOCX body not found")

        patch_cover_content(cover_body)
        hide_cover_table_borders(cover_body)
        copy_cover_resources_and_rewrite_ids(cover_zip, body_zip, out_zip, cover_document, body_rels_root)

        cover_children = [copy.deepcopy(child) for child in list(cover_body) if child.tag != q("w:sectPr")]
        cover_sect = copy.deepcopy(cover_body.find("w:sectPr", NS))
        if cover_sect is None:
            cover_sect = ET.Element(q("w:sectPr"))
        for node in list(cover_sect):
            if node.tag in {q("w:footerReference"), q("w:headerReference")}:
                cover_sect.remove(node)
        pg_num = cover_sect.find("w:pgNumType", NS)
        if pg_num is None:
            pg_num = ET.SubElement(cover_sect, q("w:pgNumType"))
        pg_num.set(q("w:start"), "1")
        sect_type = cover_sect.find("w:type", NS)
        if sect_type is None:
            sect_type = ET.SubElement(cover_sect, q("w:type"))
        sect_type.set(q("w:val"), "nextPage")

        section_break = ET.Element(q("w:p"))
        ppr = ET.SubElement(section_break, q("w:pPr"))
        ppr.append(cover_sect)
        cover_children.append(section_break)

        for child in reversed(cover_children):
            body_body.insert(0, child)

        final_sect = body_body.find("w:sectPr", NS)
        if final_sect is not None:
            pg_num = final_sect.find("w:pgNumType", NS)
            if pg_num is None:
                pg_num = ET.SubElement(final_sect, q("w:pgNumType"))
            pg_num.set(q("w:start"), "2")

        document_bytes = ET.tostring(body_document, encoding="utf-8", xml_declaration=True)
        rels_bytes = ET.tostring(body_rels_root, encoding="utf-8", xml_declaration=True)

        written = {"word/document.xml", "word/_rels/document.xml.rels"}
        for item in body_zip.infolist():
            if item.filename in written:
                continue
            data = body_zip.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = ensure_image_content_types(data)
            out_zip.writestr(item, data)
        out_zip.writestr("word/document.xml", document_bytes)
        out_zip.writestr("word/_rels/document.xml.rels", rels_bytes)
    tmp.replace(FINAL_DOCX)


def ensure_image_content_types(content_types_xml: bytes) -> bytes:
    root = ET.fromstring(content_types_xml)
    existing = {node.attrib.get("Extension") for node in root.findall("ct:Default", NS)}
    needed = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}
    for ext, content_type in needed.items():
        if ext not in existing:
            node = ET.SubElement(root, f"{{{NS['ct']}}}Default")
            node.set("Extension", ext)
            node.set("ContentType", content_type)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def ensure_ppr(p: ET.Element) -> ET.Element:
    ppr = p.find("w:pPr", NS)
    if ppr is None:
        ppr = ET.Element(q("w:pPr"))
        p.insert(0, ppr)
    return ppr


def ensure_tcpr(tc: ET.Element) -> ET.Element:
    tcpr = tc.find("w:tcPr", NS)
    if tcpr is None:
        tcpr = ET.Element(q("w:tcPr"))
        tc.insert(0, tcpr)
    return tcpr


def set_table_centered(tbl: ET.Element) -> ET.Element:
    tbl_pr = tbl.find("w:tblPr", NS)
    if tbl_pr is None:
        tbl_pr = ET.Element(q("w:tblPr"))
        tbl.insert(0, tbl_pr)
    jc = tbl_pr.find("w:jc", NS)
    if jc is None:
        jc = ET.SubElement(tbl_pr, q("w:jc"))
    jc.set(q("w:val"), "center")
    return tbl_pr


def remove_tabs_and_trim_text(p: ET.Element) -> None:
    for tab in p.findall(".//w:tab", NS):
        parent = None
        for candidate in p.iter():
            if tab in list(candidate):
                parent = candidate
                break
        if parent is not None:
            parent.remove(tab)
    for text_node in p.findall(".//w:t", NS):
        if text_node.text:
            text_node.text = text_node.text.strip()


def center_only_paragraph(p: ET.Element) -> None:
    ppr = ensure_ppr(p)
    for child in list(ppr):
        ppr.remove(child)
    ind = ET.SubElement(ppr, q("w:ind"))
    ind.set(q("w:left"), "0")
    ind.set(q("w:right"), "0")
    ind.set(q("w:firstLine"), "0")
    ind.set(q("w:hanging"), "0")
    spacing = ET.SubElement(ppr, q("w:spacing"))
    spacing.set(q("w:before"), "0")
    spacing.set(q("w:after"), "0")
    jc = ET.SubElement(ppr, q("w:jc"))
    jc.set(q("w:val"), "center")
    for run in p.findall("w:r", NS):
        rpr = run.find("w:rPr", NS)
        if rpr is not None:
            run.remove(rpr)
    remove_tabs_and_trim_text(p)


def strip_appendix_a1_cells(tbl: ET.Element) -> None:
    set_table_centered(tbl)
    for tc in tbl.findall(".//w:tc", NS):
        tcpr = tc.find("w:tcPr", NS)
        if tcpr is not None:
            for child in list(tcpr):
                tcpr.remove(child)
        else:
            tcpr = ensure_tcpr(tc)
        tcmar = ET.SubElement(tcpr, q("w:tcMar"))
        for side in ["top", "left", "bottom", "right"]:
            node = ET.SubElement(tcmar, q(f"w:{side}"))
            node.set(q("w:w"), "0")
            node.set(q("w:type"), "dxa")
        valign = ET.SubElement(tcpr, q("w:vAlign"))
        valign.set(q("w:val"), "center")
        for p in tc.findall(".//w:p", NS):
            center_only_paragraph(p)


def strip_body_table_cells(tbl: ET.Element) -> None:
    set_table_centered(tbl)
    for tc in tbl.findall(".//w:tc", NS):
        tcpr = ensure_tcpr(tc)
        tcmar = tcpr.find("w:tcMar", NS)
        if tcmar is None:
            tcmar = ET.SubElement(tcpr, q("w:tcMar"))
        for side in ["top", "left", "bottom", "right"]:
            node = tcmar.find(f"w:{side}", NS)
            if node is None:
                node = ET.SubElement(tcmar, q(f"w:{side}"))
            node.set(q("w:w"), "0")
            node.set(q("w:type"), "dxa")
        valign = tcpr.find("w:vAlign", NS)
        if valign is None:
            valign = ET.SubElement(tcpr, q("w:vAlign"))
        valign.set(q("w:val"), "center")
        for p in tc.findall(".//w:p", NS):
            center_only_paragraph(p)


def postprocess_final_docx(docx_path: Path) -> None:
    tmp = docx_path.with_suffix(".post.tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        document = ET.fromstring(zin.read("word/document.xml"))
        body = document.find("w:body", NS)
        if body is None:
            raise RuntimeError("DOCX body not found")
        children = list(body)

        for i, child in enumerate(children):
            if child.tag == q("w:p") and text_of(child).strip() == "ОГЛАВЛЕНИЕ":
                entries: list[str] = []
                remove_count = 0
                for next_child in children[i + 1 :]:
                    if next_child.tag != q("w:p"):
                        break
                    txt = text_of(next_child).strip()
                    if not txt:
                        remove_count += 1
                        continue
                    if txt == "ВВЕДЕНИЕ":
                        break
                    entries.append(txt)
                    remove_count += 1
                for _ in range(remove_count):
                    body.remove(children[i + 1])
                    children.pop(i + 1)
                for offset, p in enumerate(make_toc_field_paragraphs(entries), start=1):
                    body.insert(i + offset, p)
                break

        tables = body.findall(".//w:tbl", NS)
        for table_idx, tbl in enumerate(tables):
            if table_idx == 0:
                continue
            if table_idx == len(tables) - 1:
                strip_appendix_a1_cells(tbl)
                continue
            strip_body_table_cells(tbl)
            tbl_pr = set_table_centered(tbl)
            borders = tbl_pr.find("w:tblBorders", NS)
            if borders is None:
                borders = ET.SubElement(tbl_pr, q("w:tblBorders"))
            for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
                node = borders.find(f"w:{side}", NS)
                if node is None:
                    node = ET.SubElement(borders, q(f"w:{side}"))
                node.set(q("w:val"), "single")
                node.set(q("w:sz"), "4")
                node.set(q("w:space"), "0")
                node.set(q("w:color"), "000000")
        document_bytes = ET.tostring(document, encoding="utf-8", xml_declaration=True)
        for item in zin.infolist():
            data = document_bytes if item.filename == "word/document.xml" else zin.read(item.filename)
            zout.writestr(item, data)
    tmp.replace(docx_path)


def convert_pdf() -> None:
    subprocess.run(
        [
            "libreoffice",
            "-env:UserInstallation=file:///tmp/lo-osi3",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(FINAL_PDF.parent),
            str(FINAL_DOCX),
        ],
        cwd=ROOT,
        check=True,
    )


def main() -> None:
    make_body_markdown()
    run_pandoc()
    patch_body_footer(BODY_DOCX)
    merge_cover_and_body()
    postprocess_final_docx(FINAL_DOCX)
    Document(FINAL_DOCX).save(FINAL_DOCX)
    convert_pdf()
    print(f"Wrote {FINAL_DOCX}")
    print(f"Wrote {FINAL_PDF}")


if __name__ == "__main__":
    main()
