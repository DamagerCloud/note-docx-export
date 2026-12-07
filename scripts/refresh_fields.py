#!/usr/bin/env python3
"""Populate cached TOC page numbers using a LibreOffice-rendered PDF."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path
from typing import Any

from docx import Document
from docx.oxml.ns import qn

SKILL_ROOT = Path(__file__).resolve().parent.parent
TMP_DIR = SKILL_ROOT / "tmp"
TMP_DIR.mkdir(parents=True, exist_ok=True)
tempfile.tempdir = str(TMP_DIR)

PdfReader = None  # Lazy import keeps --help usable until dependencies are installed.


def find_soffice() -> str | None:
    configured = os.environ.get("LIBREOFFICE_BIN")
    candidates = [
        configured,
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return str(Path(candidate).resolve())
    return None


def normalize_text(value: str) -> str:
    value = unicodedata.normalize("NFC", value).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", value).strip()


def compact_text(value: str) -> str:
    """Ignore layout whitespace, including a space inserted after a wrapped hyphen."""
    return re.sub(r"\s+", "", normalize_text(value))


def has_numbered_lists(document: Any) -> bool:
    return any(re.match(r"^\d+[.)]\t", paragraph.text) for paragraph in document.paragraphs)


def count_isolated_list_numbers(page_texts: list[str]) -> int:
    """Detect a list marker left alone on a rendered PDF line."""
    count = 0
    for text in page_texts:
        for line in text.splitlines():
            if re.fullmatch(r"\s*\d+[.)]\s*", line):
                count += 1
    return count


def read_toc_entries(document: Any) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    for paragraph in document.paragraphs:
        if paragraph.style.name not in {"TOC 1", "TOC 2"}:
            continue
        instructions = [
            element.text or "" for element in paragraph._p.xpath(".//w:instrText")
        ]
        pageref = next(
            (value for value in instructions if "PAGEREF _Toc" in value), None
        )
        if not pageref:
            continue
        match = re.search(r"PAGEREF\s+(_Toc\d+)", pageref)
        if not match:
            continue
        entries.append(
            {
                "bookmark": match.group(1),
                "text": normalize_text(paragraph.text.split("\t", 1)[0]),
                "paragraph": paragraph,
            }
        )
    return entries


def render_pdf(document_path: Path, soffice: str, workdir: Path) -> Path:
    profile = workdir / "profile"
    output = workdir / "pdf"
    output.mkdir(parents=True, exist_ok=True)
    completed = subprocess.run(
        [
            soffice,
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output),
            str(document_path.resolve()),
        ],
        capture_output=True,
        text=True,
        timeout=120,
    )
    pdf_path = output / f"{document_path.stem}.pdf"
    if completed.returncode != 0 or not pdf_path.is_file():
        message = completed.stderr.strip() or completed.stdout.strip()
        raise RuntimeError(f"LibreOffice не смог создать PDF: {message}")
    return pdf_path


def read_pdf_outline(reader: Any) -> list[dict[str, Any]]:
    """Read heading destinations generated from Word Heading styles."""
    result: list[dict[str, Any]] = []

    def walk(items: list[Any]) -> None:
        for item in items:
            if isinstance(item, list):
                walk(item)
                continue
            try:
                title = normalize_text(item.title)
                page = reader.get_destination_page_number(item) + 1
            except Exception:
                continue
            if title:
                result.append({"text": title, "page": page})

    try:
        walk(getattr(reader, "outline", []))
    except Exception:
        return []
    return result


def locate_headings(
    entries: list[dict[str, Any]],
    page_texts: list[str],
    outline_entries: list[dict[str, Any]] | None = None,
) -> tuple[dict[str, int], list[str]]:
    """Match PDF outline destinations; use ordered text only as an explicit fallback."""
    numbers: dict[str, int] = {}
    missing: list[str] = []
    if outline_entries:
        outline_position = 0
        for entry in entries:
            needle = compact_text(entry["text"])
            found_page = None
            for index in range(outline_position, len(outline_entries)):
                outline = outline_entries[index]
                if compact_text(outline["text"]) == needle:
                    found_page = outline["page"]
                    outline_position = index + 1
                    break
            if found_page is None:
                missing.append(entry["text"])
            else:
                numbers[entry["bookmark"]] = found_page
        return numbers, missing

    pages = [compact_text(text) for text in page_texts]
    current_page = 2 if len(pages) > 2 else 0  # title and first TOC page
    current_position = 0
    for entry in entries:
        needle = compact_text(entry["text"])
        found: tuple[int, int] | None = None
        for page_index in range(current_page, len(pages)):
            haystack = pages[page_index]
            start = current_position if page_index == current_page else 0
            search_from = start
            while True:
                position = haystack.find(needle, search_from)
                if position < 0:
                    break
                after = haystack[position + len(needle):position + len(needle) + 100]
                # Dotted leaders identify the cached TOC, not the body heading.
                if not re.match(r"^\s*\.{3,}", after):
                    found = (page_index, position)
                    break
                search_from = position + len(needle)
            if found:
                break
        if found is None:
            missing.append(entry["text"])
            continue
        current_page, current_position = found
        current_position += len(needle)
        numbers[entry["bookmark"]] = current_page + 1
    return numbers, missing


def write_cached_numbers(document: Any, numbers: dict[str, int]) -> int:
    updated = 0
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            instruction = run._r.find(qn("w:instrText"))
            if instruction is None or not instruction.text:
                continue
            match = re.search(r"PAGEREF\s+(_Toc\d+)", instruction.text)
            if not match or match.group(1) not in numbers:
                continue
            value = run._r.find(qn("w:t"))
            new_value = str(numbers[match.group(1)])
            if value is not None and value.text != new_value:
                value.text = new_value
                updated += 1
    return updated


def save_document(document: Any, document_path: Path) -> None:
    with tempfile.NamedTemporaryFile(
        prefix=document_path.stem + "-",
        suffix=".docx",
        dir=document_path.parent,
        delete=False,
    ) as temporary_file:
        temporary_path = Path(temporary_file.name)
    try:
        document.save(temporary_path)
        os.replace(temporary_path, document_path)
    finally:
        temporary_path.unlink(missing_ok=True)


def refresh(document_path: Path) -> dict[str, Any]:
    soffice = find_soffice()
    if not soffice:
        return {
            "status": "unavailable",
            "message": "LibreOffice не найден; обновите оглавление и поля в Word",
        }
    global PdfReader
    if PdfReader is None:
        try:
            from pypdf import PdfReader as reader_class
        except ImportError:
            return {
                "status": "unavailable",
                "message": "Не установлен pypdf; обновите оглавление и поля в Word",
            }
        PdfReader = reader_class

    document = Document(document_path)
    entries = read_toc_entries(document)
    if not entries and not has_numbered_lists(document):
        return {
            "status": "not_needed",
            "heading_source": "not_needed",
            "updated": 0,
            "pages": 0,
            "passes": 0,
            "pagination_stable": True,
            "isolated_list_numbers": 0,
            "missing": [],
        }

    try:
        previous_numbers: dict[str, int] | None = None
        numbers: dict[str, int] = {}
        missing: list[str] = []
        page_texts: list[str] = []
        outline_entries: list[dict[str, Any]] = []
        isolated_list_numbers = 0
        changed_values = 0
        passes = 0
        stable = False
        with tempfile.TemporaryDirectory(prefix="note-docx-export-fields-") as temporary:
            for pass_number in range(1, 5):
                passes = pass_number
                pdf_path = render_pdf(document_path, soffice, Path(temporary))
                reader = PdfReader(pdf_path)
                page_texts = [page.extract_text() or "" for page in reader.pages]
                isolated_list_numbers = count_isolated_list_numbers(page_texts)
                outline_entries = read_pdf_outline(reader)
                numbers, missing = locate_headings(entries, page_texts, outline_entries)
                if numbers == previous_numbers:
                    stable = True
                    break
                changed = write_cached_numbers(document, numbers)
                if changed:
                    save_document(document, document_path)
                    changed_values += changed
                previous_numbers = numbers
                if not changed:
                    stable = True
                    break
        reliable_outline = bool(outline_entries) or not entries
        result = {
            "status": (
                "updated"
                if not missing and stable and reliable_outline and not isolated_list_numbers
                else "partial"
            ),
            "engine": "LibreOffice PDF + pypdf",
            "heading_source": (
                "pdf_outline" if outline_entries else ("not_needed" if not entries else "text_fallback")
            ),
            "updated": len(numbers),
            "changed_values": changed_values,
            "pages": len(page_texts),
            "passes": passes,
            "pagination_stable": stable,
            "isolated_list_numbers": isolated_list_numbers,
            "missing": missing,
        }
        messages = []
        if not stable:
            messages.append("Пагинация не стабилизировалась за 4 прохода")
        if not reliable_outline:
            messages.append("PDF не содержит outline; текстовые номера требуют проверки")
        if isolated_list_numbers:
            messages.append(f"Одиночных номеров списков в PDF: {isolated_list_numbers}")
        if messages:
            result["message"] = "; ".join(messages)
        return result
    except (OSError, RuntimeError, subprocess.TimeoutExpired) as exc:
        return {"status": "error", "message": str(exc)}


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Заполнить номера страниц оглавления DOCX через LibreOffice и pypdf"
    )
    parser.add_argument("document", type=Path)
    args = parser.parse_args()
    result = refresh(args.document)
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result.get("status") in {"updated", "not_needed"} else 1


if __name__ == "__main__":
    raise SystemExit(main())
