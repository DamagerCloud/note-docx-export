#!/usr/bin/env python3
"""Add real page-bottom footnotes to a DOCX produced by python-docx."""

from __future__ import annotations

import os
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

SKILL_ROOT = Path(__file__).resolve().parent.parent
TMP_DIR = SKILL_ROOT / "tmp"
TMP_DIR.mkdir(parents=True, exist_ok=True)
tempfile.tempdir = str(TMP_DIR)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W, "r": R}
TOKEN = re.compile(r"\[\[FN(MD|URL)(\d+)\]\]")


def xml_bytes(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def is_toc_run(run: etree._Element) -> bool:
    paragraph = run.getparent()
    if paragraph is None or paragraph.tag != f"{{{W}}}p":
        return False
    style = paragraph.find(f"{{{W}}}pPr/{{{W}}}pStyle")
    return style is not None and style.get(f"{{{W}}}val") in {"TOC1", "TOC2"}


def set_font_and_reference_properties(run: etree._Element) -> None:
    r_pr = run.find(f"{{{W}}}rPr")
    if r_pr is None:
        r_pr = etree.Element(f"{{{W}}}rPr")
        run.insert(0, r_pr)
    vertical = r_pr.find(f"{{{W}}}vertAlign")
    if vertical is None:
        vertical = etree.SubElement(r_pr, f"{{{W}}}vertAlign")
    vertical.set(f"{{{W}}}val", "superscript")


def make_text_run(text: str, *, reference: bool = False) -> etree._Element:
    run = etree.Element(f"{{{W}}}r")
    r_pr = etree.SubElement(run, f"{{{W}}}rPr")
    fonts = etree.SubElement(r_pr, f"{{{W}}}rFonts")
    for name in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(f"{{{W}}}{name}", "Times New Roman")
    etree.SubElement(r_pr, f"{{{W}}}sz").set(f"{{{W}}}val", "30")
    etree.SubElement(r_pr, f"{{{W}}}szCs").set(f"{{{W}}}val", "30")
    if reference:
        etree.SubElement(r_pr, f"{{{W}}}vertAlign").set(f"{{{W}}}val", "superscript")
        etree.SubElement(run, f"{{{W}}}footnoteRef")
    else:
        node = etree.SubElement(run, f"{{{W}}}t")
        node.set(f"{{{XML}}}space", "preserve")
        node.text = text
    return run


def make_footnote(
    note_id: int,
    text: str,
    note_type: str | None = None,
    dot_after_number: bool = False,
) -> etree._Element:
    footnote = etree.Element(f"{{{W}}}footnote")
    if note_type:
        footnote.set(f"{{{W}}}type", note_type)
    footnote.set(f"{{{W}}}id", str(note_id))
    paragraph = etree.SubElement(footnote, f"{{{W}}}p")
    p_pr = etree.SubElement(paragraph, f"{{{W}}}pPr")
    etree.SubElement(p_pr, f"{{{W}}}spacing").attrib.update(
        {
            f"{{{W}}}before": "0",
            f"{{{W}}}after": "0",
            f"{{{W}}}line": "360",
            f"{{{W}}}lineRule": "exact",
        }
    )
    etree.SubElement(p_pr, f"{{{W}}}ind").set(f"{{{W}}}firstLine", "0")
    etree.SubElement(p_pr, f"{{{W}}}jc").set(f"{{{W}}}val", "both")
    if note_type == "separator":
        paragraph.append(make_text_run("", reference=False))
        run = paragraph[-1]
        run.remove(run.find(f"{{{W}}}t"))
        etree.SubElement(run, f"{{{W}}}separator")
    elif note_type == "continuationSeparator":
        paragraph.append(make_text_run("", reference=False))
        run = paragraph[-1]
        run.remove(run.find(f"{{{W}}}t"))
        etree.SubElement(run, f"{{{W}}}continuationSeparator")
    else:
        paragraph.append(make_text_run("", reference=True))
        prefix = ".\u00a0" if dot_after_number else "\u00a0"
        paragraph.append(make_text_run(prefix + text))
    return footnote


def build_footnotes_xml(
    note_texts: dict[int, str], web_note_ids: set[int], url_dot_after_number: bool
) -> bytes:
    root = etree.Element(f"{{{W}}}footnotes", nsmap={"w": W, "r": R})
    root.append(make_footnote(-1, "", "separator"))
    root.append(make_footnote(0, "", "continuationSeparator"))
    for note_id in sorted(note_texts):
        root.append(
            make_footnote(
                note_id,
                note_texts[note_id],
                dot_after_number=url_dot_after_number and note_id in web_note_ids,
            )
        )
    return xml_bytes(root)


def update_settings(data: bytes) -> bytes:
    root = etree.fromstring(data)
    properties = root.find(f"{{{W}}}footnotePr")
    if properties is None:
        properties = etree.SubElement(root, f"{{{W}}}footnotePr")
    for child in list(properties):
        properties.remove(child)
    etree.SubElement(properties, f"{{{W}}}numFmt").set(f"{{{W}}}val", "decimal")
    etree.SubElement(properties, f"{{{W}}}numStart").set(f"{{{W}}}val", "1")
    etree.SubElement(properties, f"{{{W}}}numRestart").set(f"{{{W}}}val", "continuous")
    return xml_bytes(root)


def update_relationships(data: bytes) -> bytes:
    root = etree.fromstring(data)
    relationship_type = f"{R}/footnotes"
    for relationship in root:
        if relationship.get("Type") == relationship_type:
            return data
    used = {relationship.get("Id") for relationship in root}
    index = 1
    while f"rId{index}" in used:
        index += 1
    relationship = etree.SubElement(root, f"{{{PACKAGE_REL}}}Relationship")
    relationship.set("Id", f"rId{index}")
    relationship.set("Type", relationship_type)
    relationship.set("Target", "footnotes.xml")
    return xml_bytes(root)


def update_content_types(data: bytes) -> bytes:
    root = etree.fromstring(data)
    for override in root.findall(f"{{{CONTENT_TYPES}}}Override"):
        if override.get("PartName") == "/word/footnotes.xml":
            return data
    override = etree.SubElement(root, f"{{{CONTENT_TYPES}}}Override")
    override.set("PartName", "/word/footnotes.xml")
    override.set(
        "ContentType",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
    )
    return xml_bytes(root)


def add_footnotes_to_docx(
    document_path: Path,
    markdown_notes: dict[int, str],
    web_notes: list[str],
    url_dot_after_number: bool = True,
) -> dict[str, int]:
    """Replace FN tokens with footnoteReference elements and add footnotes.xml."""
    with zipfile.ZipFile(document_path) as archive:
        infos = archive.infolist()
        parts = {info.filename: archive.read(info.filename) for info in infos}

    document = etree.fromstring(parts["word/document.xml"])
    tokens: list[dict[str, Any]] = []
    for text_node in document.xpath("//w:t", namespaces=NS):
        match = TOKEN.fullmatch(text_node.text or "")
        if not match:
            continue
        run = text_node.getparent()
        tokens.append(
            {
                "node": text_node,
                "run": run,
                "kind": match.group(1),
                "key": int(match.group(2)),
                "toc": is_toc_run(run),
            }
        )
    if not tokens:
        return {"markdown": 0, "web": 0, "total": 0}

    note_texts: dict[int, str] = {}
    assigned: dict[tuple[str, int], int] = {}
    next_id = 1
    for token in tokens:
        if token["toc"]:
            continue
        key = (token["kind"], token["key"])
        if key in assigned:
            continue
        if token["kind"] == "MD":
            if token["key"] not in markdown_notes:
                raise ValueError(f"Нет текста Markdown-сноски №{token['key']}")
            text = markdown_notes[token["key"]]
        else:
            if not 1 <= token["key"] <= len(web_notes):
                raise ValueError(f"Нет URL для веб-сноски №{token['key']}")
            text = web_notes[token["key"] - 1]
        assigned[key] = next_id
        note_texts[next_id] = text
        next_id += 1

    for token in tokens:
        key = (token["kind"], token["key"])
        note_id = assigned.get(key)
        if note_id is None:
            raise ValueError(f"Сноска вне тела документа не имеет текста: {key}")
        if token["toc"]:
            # Footnote marks are omitted from the TOC. LibreOffice also omits them
            # from the PDF outline, so the heading text stays exactly matchable.
            token["node"].text = ""
            continue
        run = token["run"]
        run.remove(token["node"])
        set_font_and_reference_properties(run)
        reference = etree.SubElement(run, f"{{{W}}}footnoteReference")
        reference.set(f"{{{W}}}id", str(note_id))

    parts["word/document.xml"] = xml_bytes(document)
    parts["word/settings.xml"] = update_settings(parts["word/settings.xml"])
    parts["word/_rels/document.xml.rels"] = update_relationships(
        parts["word/_rels/document.xml.rels"]
    )
    parts["[Content_Types].xml"] = update_content_types(parts["[Content_Types].xml"])
    web_note_ids = {
        note_id for (kind, _), note_id in assigned.items() if kind == "URL"
    }
    parts["word/footnotes.xml"] = build_footnotes_xml(
        note_texts, web_note_ids, url_dot_after_number
    )

    with tempfile.NamedTemporaryFile(
        prefix=document_path.stem + "-", suffix=".docx", dir=document_path.parent, delete=False
    ) as temporary:
        temporary_path = Path(temporary.name)
    try:
        with zipfile.ZipFile(temporary_path, "w", zipfile.ZIP_DEFLATED) as output:
            written = set()
            for info in infos:
                output.writestr(info, parts[info.filename])
                written.add(info.filename)
            if "word/footnotes.xml" not in written:
                output.writestr("word/footnotes.xml", parts["word/footnotes.xml"])
        os.replace(temporary_path, document_path)
    finally:
        temporary_path.unlink(missing_ok=True)

    markdown_count = sum(1 for kind, _ in assigned if kind == "MD")
    web_count = sum(1 for kind, _ in assigned if kind == "URL")
    return {"markdown": markdown_count, "web": web_count, "total": len(note_texts)}
