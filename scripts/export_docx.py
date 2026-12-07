#!/usr/bin/env python3
"""Export an Obsidian/Markdown note to a DOCX with the vault's house style."""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import unquote, urlparse

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
    from docx.enum.text import (
        WD_ALIGN_PARAGRAPH,
        WD_COLOR_INDEX,
        WD_LINE_SPACING,
        WD_TAB_ALIGNMENT,
        WD_TAB_LEADER,
    )
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.shared import Cm, Mm, Pt
    from docx.text.run import Run
except ImportError as exc:  # pragma: no cover - exercised only without dependency
    print(
        "Требуется python-docx. Установите зависимости из requirements.txt в каталоге skill",
        file=sys.stderr,
    )
    raise SystemExit(2) from exc


SKILL_ROOT = Path(
    os.environ.get(
        "NOTE_DOCX_EXPORT_SKILL_ROOT",
        str(Path(__file__).resolve().parent.parent),
    )
).expanduser().resolve()
TMP_DIR = Path(
    os.environ.get("NOTE_DOCX_EXPORT_TMP_DIR", str(SKILL_ROOT / "tmp"))
).expanduser()
TMP_DIR.mkdir(parents=True, exist_ok=True)
tempfile.tempdir = str(TMP_DIR)
if str(SKILL_ROOT / "scripts") not in sys.path:
    sys.path.insert(0, str(SKILL_ROOT / "scripts"))
from docx_footnotes import add_footnotes_to_docx

DEFAULT_CONFIG = SKILL_ROOT / "config" / "format.json"
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
SPECIAL_START = ("\\", "`", "*", "_", "~", "=", "[", "!")


class ExportError(RuntimeError):
    """An expected export failure with a concise user-facing message."""


def load_config(path: Path) -> dict[str, Any]:
    try:
        config = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ExportError(f"Не удалось прочитать конфигурацию {path}: {exc}") from exc

    required = {
        "page": ("width_mm", "height_mm"),
        "margins_mm": ("left", "right", "top", "bottom"),
        "font": ("family", "body_size_pt", "title_size_pt", "page_number_size_pt"),
        "body": ("line_spacing_pt", "first_line_indent_cm", "alignment"),
        "page_numbers": ("first_numbered_page",),
        "toc": (
            "title",
            "title_size_pt",
            "entry_size_pt",
            "max_level",
            "level_1_bold",
            "field_shading",
        ),
        "headings": ("level_1_size_pt", "level_2_size_pt", "space_before_pt", "space_after_pt"),
        "lists": ("level_1", "level_2", "space_after_pt"),
        "footnotes": ("mode", "title", "size_pt", "line_spacing_pt", "url_dot_after_number"),
        "line_endings": ("auto_hyphenation", "protect_short_words_up_to"),
    }
    for section, keys in required.items():
        if section not in config or any(key not in config[section] for key in keys):
            raise ExportError(f"В конфигурации отсутствует секция/поле: {section}")
    if config["page_numbers"]["first_numbered_page"] != 2:
        raise ExportError("Экспортёр поддерживает нумерацию именно со второй страницы")
    if config["body"]["alignment"] != "justify":
        raise ExportError("По текущим требованиям основной текст должен быть по ширине")
    return config


def set_run_font(
    run: Run,
    config: dict[str, Any],
    size: float | None = None,
    *,
    bold: bool | None = None,
    italic: bool | None = None,
    strike: bool = False,
    highlight: bool = False,
) -> None:
    family = config["font"]["family"]
    run.font.name = family
    run.font.size = Pt(size if size is not None else config["font"]["body_size_pt"])
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if strike:
        run.font.strike = True
    if highlight:
        run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{attribute}"), family)


def set_style_font(
    style: Any,
    config: dict[str, Any],
    size: float,
    *,
    bold: bool | None = None,
) -> None:
    family = config["font"]["family"]
    style.font.name = family
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{attribute}"), family)


def suppress_auto_hyphens(paragraph: Any) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    element = p_pr.find(qn("w:suppressAutoHyphens"))
    if element is None:
        element = OxmlElement("w:suppressAutoHyphens")
        p_pr.append(element)
    element.set(qn("w:val"), "true")


def clear_shading(element: Any) -> None:
    for shading in list(element.xpath(".//w:shd")):
        shading.getparent().remove(shading)


def format_paragraph(
    paragraph: Any,
    config: dict[str, Any],
    kind: str = "body",
    *,
    depth: int = 0,
) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    suppress_auto_hyphens(paragraph)
    if kind.startswith("toc"):
        clear_shading(paragraph._p)

    if kind == "title":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
        fmt.space_after = Pt(config["body"]["line_spacing_pt"])
        fmt.keep_with_next = False
        return
    if kind == "header":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
        return
    if kind == "toc_title":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing = Pt(config["toc"]["line_spacing_pt"])
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        fmt.space_after = Pt(config["toc"]["title_space_after_pt"])
        fmt.page_break_before = True
        fmt.keep_with_next = True
        return

    fmt.line_spacing = Pt(config["body"]["line_spacing_pt"])
    fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    fmt.widow_control = True
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.first_line_indent = Cm(config["body"]["first_line_indent_cm"])

    if kind in {"heading_1", "heading_2"}:
        heading = config["headings"]
        fmt.left_indent = Cm(0)
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing = Pt(heading["line_spacing_pt"])
        fmt.space_before = Pt(heading["space_before_pt"])
        fmt.space_after = Pt(heading["space_after_pt"])
        fmt.keep_with_next = heading["keep_with_next"]
    elif kind in {"toc_1", "toc_2"}:
        level = 2 if kind == "toc_2" else 1
        fmt.left_indent = Cm(config["toc"]["level_2_indent_cm"] if level == 2 else 0)
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing = Pt(config["toc"]["line_spacing_pt"])
        fmt.space_after = Pt(config["toc"]["entry_space_after_pt"])
        usable_width_cm = (
            config["page"]["width_mm"]
            - config["margins_mm"]["left"]
            - config["margins_mm"]["right"]
        ) / 10
        fmt.tab_stops.add_tab_stop(
            Cm(usable_width_cm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
        )
    elif kind == "list":
        level_key = "level_2" if depth > 0 else "level_1"
        level = config["lists"][level_key]
        marker_position = level["marker_position_cm"]
        text_position = level["text_position_cm"]
        fmt.left_indent = Cm(text_position)
        fmt.first_line_indent = Cm(marker_position - text_position)
        fmt.space_after = Pt(config["lists"]["space_after_pt"])
        fmt.tab_stops.add_tab_stop(Cm(text_position), WD_TAB_ALIGNMENT.LEFT)
    elif kind in {"quote", "code", "table"}:
        fmt.left_indent = Cm(config["body"]["first_line_indent_cm"])
        fmt.first_line_indent = Cm(0)
        if kind == "code":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif kind == "endnote":
        fmt.left_indent = Cm(0)
        fmt.first_line_indent = Cm(0)
        fmt.line_spacing = Pt(config["footnotes"]["line_spacing_pt"])
    elif kind == "image":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Cm(0)


def add_hyperlink(
    paragraph: Any,
    text: str,
    url: str,
    config: dict[str, Any],
    *,
    bold: bool = False,
    italic: bool = False,
) -> None:
    relationship_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    run_element = OxmlElement("w:r")
    hyperlink.append(run_element)
    paragraph._p.append(hyperlink)
    run = Run(run_element, paragraph)
    run.text = text
    set_run_font(run, config, bold=bold, italic=italic)
    run.font.underline = True
    r_pr = run._element.get_or_add_rPr()
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)


def append_field_begin(
    paragraph: Any, instruction: str, config: dict[str, Any], size: float
) -> None:
    run = paragraph.add_run()
    set_run_font(run, config, size)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    instruction_element = OxmlElement("w:instrText")
    instruction_element.set(qn("xml:space"), "preserve")
    instruction_element.text = f" {instruction} "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    for element in (begin, instruction_element, separate):
        run._r.append(element)


def append_field_end(paragraph: Any, config: dict[str, Any], size: float) -> None:
    run = paragraph.add_run()
    set_run_font(run, config, size)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)


def append_cached_field(
    paragraph: Any,
    instruction: str,
    cached_text: str,
    config: dict[str, Any],
    size: float,
) -> None:
    run = paragraph.add_run()
    set_run_font(run, config, size)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    instruction_element = OxmlElement("w:instrText")
    instruction_element.set(qn("xml:space"), "preserve")
    instruction_element.text = f" {instruction} "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    value = OxmlElement("w:t")
    value.text = cached_text
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction_element, separate, value, end):
        run._r.append(element)


def add_bookmark(paragraph: Any, bookmark_id: int, name: str) -> None:
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    p_pr = paragraph._p.pPr
    insert_at = 1 if p_pr is not None else 0
    paragraph._p.insert(insert_at, start)
    paragraph._p.append(end)


def web_source_label(label: str, url: str) -> str:
    """Show a source name instead of a raw URL or a generic 'Источник' label."""
    cleaned = label.strip()
    generic = {"", "источник", "source", "ссылка", "link"}
    if cleaned.casefold() not in generic and not re.match(r"https?://", cleaned, re.IGNORECASE):
        return cleaned
    hostname = (urlparse(url).hostname or "").removeprefix("www.")
    return hostname or "Источник"


def plain_inline(text: str) -> str:
    """Return readable text for a title, without Markdown control characters."""
    text = re.sub(r"!\[\[([^\]]+)\]\]", lambda m: m.group(1).split("|")[0], text)
    text = re.sub(r"\[\[([^\]]+)\]\]", lambda m: m.group(1).split("|")[-1], text)
    text = re.sub(r"!\[([^\]]*)\]\([^)]+\)", r"\1", text)
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = re.sub(r"(\*\*|__|~~|==|`)", "", text)
    text = re.sub(r"(?<!\w)[*_]([^*_]+)[*_](?!\w)", r"\1", text)
    return re.sub(r"\\([\\`*{}\[\]()#+\-.!_>~|])", r"\1", text).strip()


def protect_short_words(text: str, limit: int) -> str:
    if limit <= 0:
        return text
    # A short word cannot be left at a line end: it moves with the following word.
    pattern = rf"(?<![\w\u00a0])([^\W_\u00a0]{{1,{limit}}})[ \t]+(?=\S)"
    return re.sub(pattern, lambda m: m.group(1) + "\u00a0", text, flags=re.UNICODE)


def protect_paragraph_short_words(paragraph: Any, limit: int) -> None:
    """Protect spaces even when inline markup splits a short word across runs."""
    if limit <= 0:
        return
    nodes = paragraph._p.xpath(".//w:t")
    combined = "".join(node.text or "" for node in nodes)
    if not combined:
        return
    pattern = rf"(?<![\w\u00a0])([^\W_\u00a0]{{1,{limit}}})([ \t]+)(?=\S)"
    replacements: set[int] = set()
    for match in re.finditer(pattern, combined, flags=re.UNICODE):
        replacements.update(range(*match.span(2)))
    if not replacements:
        return
    offset = 0
    for node in nodes:
        value = node.text or ""
        characters = list(value)
        for local_index, character in enumerate(characters):
            if offset + local_index in replacements and character in " \t":
                characters[local_index] = "\u00a0"
        node.text = "".join(characters)
        offset += len(value)


def add_inline(
    paragraph: Any,
    text: str,
    config: dict[str, Any],
    *,
    size: float | None = None,
    bold: bool = False,
    italic: bool = False,
    strike: bool = False,
    highlight: bool = False,
    footnotes: dict[str, int] | None = None,
    url_footnotes: list[str] | None = None,
) -> None:
    """Render common Markdown/Obsidian inline markup; unknown markup stays literal."""
    buffer: list[str] = []

    def emit(value: str) -> None:
        if not value:
            return
        run = paragraph.add_run(value)
        set_run_font(
            run,
            config,
            size,
            bold=bold,
            italic=italic,
            strike=strike,
            highlight=highlight,
        )

    def flush() -> None:
        if buffer:
            emit("".join(buffer))
            buffer.clear()

    def recurse(value: str, **changes: Any) -> None:
        flush()
        add_inline(
            paragraph,
            value,
            config,
            size=size,
            bold=changes.get("bold", bold),
            italic=changes.get("italic", italic),
            strike=changes.get("strike", strike),
            highlight=changes.get("highlight", highlight),
            footnotes=footnotes,
            url_footnotes=url_footnotes,
        )

    index = 0
    while index < len(text):
        if text[index] == "\\" and index + 1 < len(text) and text[index + 1] in SPECIAL_START + "}()#+-.>":
            buffer.append(text[index + 1])
            index += 2
            continue

        matched = False
        for marker, style in (("**", {"bold": True}), ("__", {"bold": True}), ("~~", {"strike": True}), ("==", {"highlight": True})):
            if text.startswith(marker, index):
                end = text.find(marker, index + len(marker))
                if end > index + len(marker):
                    recurse(text[index + len(marker):end], **style)
                    index = end + len(marker)
                    matched = True
                    break
        if matched:
            continue

        if text[index] == "`":
            end = text.find("`", index + 1)
            if end > index + 1:
                # The house style requires Times New Roman even for inline code.
                recurse(text[index + 1:end])
                index = end + 1
                continue

        footnote_match = re.match(r"\[\^([^\]]+)\]", text[index:])
        if footnote_match and footnotes and footnote_match.group(1) in footnotes:
            flush()
            emit(f"[[FNMD{footnotes[footnote_match.group(1)]}]]")
            index += footnote_match.end()
            continue

        if text.startswith("![[", index):
            end = text.find("]]", index + 3)
            if end != -1:
                target = text[index + 3:end].split("|")[0]
                emit(Path(target).stem or target)
                index = end + 2
                continue

        if text.startswith("[[", index):
            end = text.find("]]", index + 2)
            if end != -1:
                inner = text[index + 2:end]
                emit(inner.split("|")[-1])
                index = end + 2
                continue

        image_match = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", text[index:])
        if image_match:
            emit(image_match.group(1) or image_match.group(2))
            index += image_match.end()
            continue

        link_match = re.match(r"\[([^\]]+)\]\(([^)]+)\)", text[index:])
        if link_match:
            flush()
            label = plain_inline(link_match.group(1))
            target = link_match.group(2).strip().strip("<>")
            if re.match(r"https?://", target, flags=re.IGNORECASE):
                emit(web_source_label(label, target))
                if url_footnotes is not None:
                    url_footnotes.append(target)
                    emit(f"[[FNURL{len(url_footnotes)}]]")
            else:
                emit(label)
            index += link_match.end()
            continue

        if text[index] in "*_":
            marker = text[index]
            end = text.find(marker, index + 1)
            if end > index + 1 and not text[index + 1:end].isspace():
                recurse(text[index + 1:end], italic=True)
                index = end + 1
                continue

        buffer.append(text[index])
        index += 1

    flush()


def strip_block_id(text: str) -> str:
    return re.sub(r"\s+\^[A-Za-z0-9_-]+\s*$", "", text)


def clean_heading_text(text: str) -> str:
    return plain_inline(strip_block_id(text.strip()))


def fence_transition(line: str, current: str | None) -> tuple[str | None, bool]:
    """Return the new fence state and whether this line is a fence delimiter."""
    stripped = line.strip()
    if current:
        if stripped.startswith(current):
            return None, True
        return current, False
    match = re.match(r"^(```+|~~~+)", stripped)
    if match:
        return match.group(1), True
    return None, False


def split_frontmatter(lines: list[str]) -> tuple[list[str], str | None]:
    if not lines or lines[0].strip() != "---":
        return lines, None
    for index in range(1, len(lines)):
        if lines[index].strip() in {"---", "..."}:
            frontmatter = lines[1:index]
            title = None
            for line in frontmatter:
                match = re.match(r"^title\s*:\s*(.*?)\s*$", line, flags=re.IGNORECASE)
                if match:
                    title = match.group(1).strip().strip("\"'") or None
                    break
            return lines[index + 1:], title
    return lines, None


def remove_obsidian_comments(lines: list[str]) -> list[str]:
    result: list[str] = []
    in_comment = False
    fence: str | None = None
    for source_line in lines:
        stripped = source_line.strip()
        fence_match = re.match(r"^(```+|~~~+)", stripped)
        if fence:
            result.append(source_line)
            if stripped.startswith(fence):
                fence = None
            continue
        if fence_match:
            fence = fence_match.group(1)
            result.append(source_line)
            continue

        line = source_line
        while True:
            if in_comment:
                if "%%" not in line:
                    line = ""
                    break
                line = line.split("%%", 1)[1]
                in_comment = False
            if "%%" not in line:
                break
            before, after = line.split("%%", 1)
            if "%%" in after:
                line = before + after.split("%%", 1)[1]
                continue
            line = before
            in_comment = True
            break
        if line.strip() or not in_comment:
            result.append(line)
    return result


def extract_footnotes(lines: list[str]) -> tuple[list[str], dict[str, str]]:
    """Extract Markdown footnote definitions; they are emitted as endnotes."""
    content: list[str] = []
    definitions: dict[str, str] = {}
    index = 0
    fence: str | None = None
    while index < len(lines):
        fence, delimiter = fence_transition(lines[index], fence)
        if delimiter:
            content.append(lines[index])
            index += 1
            continue
        if fence:
            content.append(lines[index])
            index += 1
            continue
        match = re.match(r"^\[\^([^\]]+)\]:\s*(.*)$", lines[index])
        if not match:
            content.append(lines[index])
            index += 1
            continue
        identifier, first_line = match.groups()
        parts = [first_line.strip()]
        index += 1
        while index < len(lines):
            continuation = lines[index]
            if re.match(r"^\s{2,}\S", continuation):
                parts.append(continuation.strip())
                index += 1
                continue
            if (
                not continuation.strip()
                and index + 1 < len(lines)
                and re.match(r"^\s{2,}\S", lines[index + 1])
            ):
                index += 1
                continue
            break
        definitions[identifier] = " ".join(part for part in parts if part).strip()
    return content, definitions


def footnote_reference_order(lines: list[str], definitions: dict[str, str]) -> list[str]:
    """Number references by first use, ignoring fenced code; append unused definitions."""
    ordered: list[str] = []
    seen: set[str] = set()
    fence: str | None = None
    for line in lines:
        fence, delimiter = fence_transition(line, fence)
        if delimiter or fence:
            continue
        for match in re.finditer(r"\[\^([^\]]+)\]", line):
            identifier = match.group(1)
            if identifier in definitions and identifier not in seen:
                ordered.append(identifier)
                seen.add(identifier)
    ordered.extend(identifier for identifier in definitions if identifier not in seen)
    return ordered


def is_table_separator(line: str) -> bool:
    cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", cell) for cell in cells)


def split_table_row(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|") and not line.endswith("\\|"):
        line = line[:-1]
    return [cell.strip().replace("\\|", "|") for cell in re.split(r"(?<!\\)\|", line)]


def is_horizontal_rule(line: str) -> bool:
    return bool(re.fullmatch(r"\s{0,3}([-*_])(?:\s*\1){2,}\s*", line))


def standalone_image(line: str) -> tuple[str, str, str, int | None] | None:
    stripped = line.strip()
    obsidian = re.fullmatch(r"!\[\[([^\]]+)\]\]", stripped)
    if obsidian:
        inner = obsidian.group(1)
        parts = inner.split("|")
        target = parts[0].strip()
        width = int(parts[-1]) if len(parts) > 1 and parts[-1].strip().isdigit() else None
        return "obsidian", target, Path(target).name, width
    markdown = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", stripped)
    if markdown:
        return "markdown", markdown.group(2).strip().strip("<>"), markdown.group(1), None
    return None


def starts_block(lines: list[str], index: int) -> bool:
    line = lines[index]
    stripped = line.strip()
    if not stripped:
        return True
    if re.match(r"^\s*(```+|~~~+)", line):
        return True
    if re.match(r"^\s{0,3}#{1,6}\s+", line):
        return True
    if re.match(r"^\s*(?:[-+*]|\d+[.)])\s+", line):
        return True
    if re.match(r"^\s*>", line):
        return True
    if is_horizontal_rule(line):
        return True
    if standalone_image(line):
        return True
    return index + 1 < len(lines) and "|" in line and is_table_separator(lines[index + 1])


class NoteExporter:
    def __init__(
        self,
        note_path: Path,
        vault_root: Path,
        config: dict[str, Any],
        *,
        title: str | None = None,
    ) -> None:
        self.note_path = note_path
        self.vault_root = vault_root
        self.config = config
        self.requested_title = title
        self.document = Document()
        self.warnings: list[str] = []
        self.stats = {
            "body_paragraphs": 0,
            "headings": 0,
            "tables": 0,
            "images": 0,
            "toc_entries": 0,
            "footnotes": 0,
            "web_footnotes": 0,
            "numbered_list_items": 0,
        }
        self.title = ""
        self.content_started = False
        self.toc_entries: list[dict[str, Any]] = []
        self.heading_position = 0
        self.footnote_definitions: dict[str, str] = {}
        self.footnote_numbers: dict[str, int] = {}
        self.web_footnotes: list[str] = []

    def warn(self, message: str) -> None:
        if message not in self.warnings:
            self.warnings.append(message)

    def add_paragraph(self, text: str = "", kind: str = "body", *, depth: int = 0, bold: bool = False) -> Any:
        style_map = {
            "title": "Title",
            "heading_1": "Heading 1",
            "heading_2": "Heading 2",
            "toc_1": "TOC 1",
            "toc_2": "TOC 2",
        }
        paragraph = self.document.add_paragraph(style=style_map.get(kind))
        format_paragraph(paragraph, self.config, kind, depth=depth)
        protected = protect_short_words(
            strip_block_id(text), self.config["line_endings"]["protect_short_words_up_to"]
        )
        size = None
        if kind == "heading_1":
            size = self.config["headings"]["level_1_size_pt"]
            bold = True
        elif kind == "heading_2":
            size = self.config["headings"]["level_2_size_pt"]
            bold = True
        elif kind in {"toc_1", "toc_2"}:
            size = self.config["toc"]["entry_size_pt"]
            bold = kind == "toc_1" and self.config["toc"]["level_1_bold"]
        elif kind == "toc_title":
            size = self.config["toc"]["title_size_pt"]
            bold = True
        elif kind == "endnote":
            size = self.config["footnotes"]["size_pt"]
        add_inline(
            paragraph,
            protected,
            self.config,
            size=size,
            bold=bold,
            footnotes=self.footnote_numbers,
            url_footnotes=(
                None
                if kind in {"title", "toc_title", "toc_1", "toc_2"}
                else self.web_footnotes
            ),
        )
        if kind == "body":
            self.stats["body_paragraphs"] += 1
        elif kind in {"heading_1", "heading_2"}:
            self.stats["headings"] += 1
        if kind not in {"image", "toc_title", "toc_1", "toc_2"}:
            self.content_started = True
        return paragraph

    def configure_document(self) -> None:
        section = self.document.sections[0]
        page = self.config["page"]
        margins = self.config["margins_mm"]
        section.page_width = Mm(page["width_mm"])
        section.page_height = Mm(page["height_mm"])
        section.left_margin = Mm(margins["left"])
        section.right_margin = Mm(margins["right"])
        section.top_margin = Mm(margins["top"])
        section.bottom_margin = Mm(margins["bottom"])
        section.header_distance = Mm(10)
        section.different_first_page_header_footer = True

        set_style_font(
            self.document.styles["Normal"], self.config, self.config["font"]["body_size_pt"]
        )
        set_style_font(
            self.document.styles["Title"],
            self.config,
            self.config["font"]["title_size_pt"],
            bold=self.config["title"]["bold"],
        )
        set_style_font(
            self.document.styles["Heading 1"],
            self.config,
            self.config["headings"]["level_1_size_pt"],
            bold=True,
        )
        set_style_font(
            self.document.styles["Heading 2"],
            self.config,
            self.config["headings"]["level_2_size_pt"],
            bold=True,
        )
        for style_name in ("TOC 1", "TOC 2"):
            try:
                style = self.document.styles[style_name]
            except KeyError:
                style = self.document.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
                style.base_style = self.document.styles["Normal"]
            set_style_font(
                style,
                self.config,
                self.config["toc"]["entry_size_pt"],
                bold=style_name == "TOC 1" and self.config["toc"]["level_1_bold"],
            )
            clear_shading(style.element)

        settings = self.document.settings.element
        auto_hyphenation = settings.find(qn("w:autoHyphenation"))
        if auto_hyphenation is None:
            auto_hyphenation = OxmlElement("w:autoHyphenation")
            settings.append(auto_hyphenation)
        auto_hyphenation.set(
            qn("w:val"), "true" if self.config["line_endings"]["auto_hyphenation"] else "false"
        )
        update_fields = settings.find(qn("w:updateFields"))
        if update_fields is None:
            update_fields = OxmlElement("w:updateFields")
            settings.append(update_fields)
        update_fields.set(qn("w:val"), "true")
        field_shading = settings.find(qn("w:fieldShading"))
        if field_shading is None:
            field_shading = OxmlElement("w:fieldShading")
            settings.append(field_shading)
        field_shading.set(qn("w:val"), self.config["toc"]["field_shading"])

        first_header = section.first_page_header
        first_header.is_linked_to_previous = False
        first_header.paragraphs[0].clear()
        header = section.header
        header.is_linked_to_previous = False
        paragraph = header.paragraphs[0]
        paragraph.clear()
        format_paragraph(paragraph, self.config, "header")
        run = paragraph.add_run()
        set_run_font(run, self.config, self.config["font"]["page_number_size_pt"])
        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")
        instruction = OxmlElement("w:instrText")
        instruction.set(qn("xml:space"), "preserve")
        instruction.text = " PAGE "
        separate = OxmlElement("w:fldChar")
        separate.set(qn("w:fldCharType"), "separate")
        value = OxmlElement("w:t")
        value.text = "2"
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        for element in (begin, instruction, separate, value, end):
            run._r.append(element)

        sect_pr = section._sectPr
        page_number_type = sect_pr.find(qn("w:pgNumType"))
        if page_number_type is None:
            page_number_type = OxmlElement("w:pgNumType")
            sect_pr.append(page_number_type)
        page_number_type.set(qn("w:start"), "1")

    def collect_toc_entries(self, lines: list[str]) -> None:
        entries: list[dict[str, Any]] = []
        content_started = False
        fence: str | None = None
        for line in lines:
            fence, delimiter = fence_transition(line, fence)
            if delimiter or fence:
                continue
            heading = re.match(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$", line)
            if heading:
                markdown_level = len(heading.group(1))
                text = heading.group(2).strip()
                cleaned = clean_heading_text(text)
                if (
                    markdown_level == 1
                    and not content_started
                    and cleaned == clean_heading_text(self.title)
                ):
                    content_started = True
                    continue
                level = 1 if markdown_level <= 2 else 2
                entries.append({"level": level, "text": cleaned})
                content_started = True
            elif line.strip() and not is_horizontal_rule(line):
                content_started = True
        for index, entry in enumerate(entries, start=1):
            entry["bookmark"] = f"_Toc{index:06d}"
            entry["bookmark_id"] = index
        self.toc_entries = entries

    def add_toc(self) -> None:
        self.add_paragraph(self.config["toc"]["title"], "toc_title")
        entry_size = self.config["toc"]["entry_size_pt"]
        instruction = 'TOC \\o "1-2" \\h \\z \\u'
        if not self.toc_entries:
            paragraph = self.add_paragraph("", "toc_1")
            append_field_begin(paragraph, instruction, self.config, entry_size)
            append_field_end(paragraph, self.config, entry_size)
        else:
            for position, entry in enumerate(self.toc_entries):
                kind = f"toc_{entry['level']}"
                paragraph = self.add_paragraph("", kind)
                if position == 0:
                    append_field_begin(paragraph, instruction, self.config, entry_size)
                add_inline(
                    paragraph,
                    entry["text"],
                    self.config,
                    size=entry_size,
                    bold=entry["level"] == 1 and self.config["toc"]["level_1_bold"],
                    footnotes=self.footnote_numbers,
                )
                tab = paragraph.add_run("\t")
                set_run_font(tab, self.config, entry_size)
                append_cached_field(
                    paragraph,
                    f"PAGEREF {entry['bookmark']} \\h",
                    "3",
                    self.config,
                    entry_size,
                )
                if position == len(self.toc_entries) - 1:
                    append_field_end(paragraph, self.config, entry_size)
        self.stats["toc_entries"] = len(self.toc_entries)
        # The actual note starts on a fresh page after the table of contents.
        self.document.add_page_break()

    def add_body_heading(self, text: str, level: int, *, page_break_before: bool = False) -> Any:
        paragraph = self.add_paragraph(text, f"heading_{level}", bold=True)
        if page_break_before:
            paragraph.paragraph_format.page_break_before = True
        if self.heading_position < len(self.toc_entries):
            entry = self.toc_entries[self.heading_position]
            add_bookmark(paragraph, entry["bookmark_id"], entry["bookmark"])
        self.heading_position += 1
        return paragraph

    def resolve_asset(self, target: str) -> Path | None:
        target = unquote(target.strip().strip("<>"))
        if target.startswith("file://"):
            target = unquote(urlparse(target).path)
        raw = Path(target).expanduser()
        candidates: list[Path] = []
        if raw.is_absolute():
            candidates.append(raw)
            candidates.append(self.vault_root / str(raw).lstrip("/"))
        else:
            candidates.extend((self.note_path.parent / raw, self.vault_root / raw))
        for candidate in candidates:
            if candidate.is_file():
                return candidate.resolve()

        # Obsidian permits links by basename regardless of the attachment folder.
        basename = raw.name
        if basename:
            matches: list[Path] = []
            for root, directories, files in os.walk(self.vault_root):
                directories[:] = [d for d in directories if not d.startswith(".") and d != "outputs"]
                if basename in files:
                    matches.append(Path(root) / basename)
            if matches:
                if len(matches) > 1:
                    self.warn(f"Для {basename} найдено несколько файлов; использован {matches[0]}")
                return matches[0].resolve()
        return None

    def add_image(self, target: str, alt: str, width: int | None) -> None:
        if re.match(r"https?://", target, flags=re.IGNORECASE):
            self.warn(f"Внешнее изображение не скачивалось: {target}")
            paragraph = self.document.add_paragraph()
            format_paragraph(paragraph, self.config, "image")
            add_hyperlink(paragraph, alt or target, target, self.config)
            return
        path = self.resolve_asset(target)
        if path is None:
            self.warn(f"Изображение не найдено: {target}")
            self.add_paragraph(alt or Path(target).name, "body")
            return
        if path.suffix.lower() not in IMAGE_EXTENSIONS:
            self.warn(f"Формат изображения не поддерживается python-docx: {path.name}")
            self.add_paragraph(alt or path.name, "body")
            return
        paragraph = self.document.add_paragraph()
        format_paragraph(paragraph, self.config, "image")
        run = paragraph.add_run()
        try:
            shape = run.add_picture(str(path), width=Pt(width * 0.75) if width else None)
            section = self.document.sections[0]
            maximum = section.page_width - section.left_margin - section.right_margin
            if shape.width > maximum:
                ratio = maximum / shape.width
                shape.width = int(shape.width * ratio)
                shape.height = int(shape.height * ratio)
            self.stats["images"] += 1
        except Exception as exc:
            self.warn(f"Не удалось встроить изображение {path}: {exc}")
            add_inline(paragraph, alt or path.name, self.config)

    def add_table(self, rows: list[list[str]]) -> None:
        columns = max(len(row) for row in rows)
        table = self.document.add_table(rows=0, cols=columns)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        for row_index, values in enumerate(rows):
            cells = table.add_row().cells
            for column in range(columns):
                cell = cells[column]
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                paragraph = cell.paragraphs[0]
                format_paragraph(paragraph, self.config, "table")
                value = values[column] if column < len(values) else ""
                add_inline(
                    paragraph,
                    protect_short_words(value, self.config["line_endings"]["protect_short_words_up_to"]),
                    self.config,
                    bold=row_index == 0,
                    footnotes=self.footnote_numbers,
                    url_footnotes=self.web_footnotes,
                )
        # Repeat the header row when a table crosses a page boundary.
        tr_pr = table.rows[0]._tr.get_or_add_trPr()
        repeat = OxmlElement("w:tblHeader")
        repeat.set(qn("w:val"), "true")
        tr_pr.append(repeat)
        self.stats["tables"] += 1
        self.content_started = True

    def build(self, source_lines: list[str], frontmatter_title: str | None) -> None:
        lines = remove_obsidian_comments(source_lines)
        lines, self.footnote_definitions = extract_footnotes(lines)
        reference_order = footnote_reference_order(lines, self.footnote_definitions)
        self.footnote_numbers = {
            identifier: number for number, identifier in enumerate(reference_order, start=1)
        }
        first_h1 = None
        fence: str | None = None
        for line in lines:
            fence, delimiter = fence_transition(line, fence)
            if delimiter or fence:
                continue
            match = re.match(r"^\s{0,3}#\s+(.+?)\s*#*\s*$", line)
            if match:
                first_h1 = clean_heading_text(match.group(1))
                break
        self.title = self.requested_title or frontmatter_title or first_h1 or self.note_path.stem
        self.document.core_properties.title = self.title
        self.configure_document()
        title_paragraph = self.document.add_paragraph(style="Title")
        format_paragraph(title_paragraph, self.config, "title")
        add_inline(
            title_paragraph,
            protect_short_words(self.title, self.config["line_endings"]["protect_short_words_up_to"]),
            self.config,
            size=self.config["font"]["title_size_pt"],
            bold=self.config["title"]["bold"],
        )
        self.collect_toc_entries(lines)
        self.add_toc()

        index = 0
        while index < len(lines):
            line = lines[index]
            stripped = line.strip()
            if not stripped:
                index += 1
                continue

            fence_match = re.match(r"^\s*(```+|~~~+)(.*)$", line)
            if fence_match:
                marker = fence_match.group(1)
                code_lines: list[str] = []
                index += 1
                while index < len(lines) and not lines[index].strip().startswith(marker):
                    code_lines.append(lines[index])
                    index += 1
                if index < len(lines):
                    index += 1
                paragraph = self.add_paragraph("", "code")
                run = paragraph.add_run("\n".join(code_lines))
                set_run_font(run, self.config)
                continue

            heading = re.match(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$", line)
            if heading:
                level = len(heading.group(1))
                text = heading.group(2).strip()
                if (
                    level == 1
                    and not self.content_started
                    and clean_heading_text(text) == clean_heading_text(self.title)
                ):
                    self.content_started = True
                    index += 1
                    continue
                outline_level = 1 if level <= 2 else 2
                self.add_body_heading(text, outline_level)
                index += 1
                continue

            if index + 1 < len(lines) and "|" in line and is_table_separator(lines[index + 1]):
                rows = [split_table_row(line)]
                index += 2
                while index < len(lines) and lines[index].strip() and "|" in lines[index]:
                    rows.append(split_table_row(lines[index]))
                    index += 1
                self.add_table(rows)
                continue

            image = standalone_image(line)
            if image:
                _, target, alt, width = image
                suffix = Path(urlparse(target).path).suffix.lower()
                if suffix in IMAGE_EXTENSIONS:
                    self.add_image(target, alt, width)
                else:
                    self.warn(f"Вложение заметки/файла не раскрыто: {target}")
                    self.add_paragraph(alt or target, "body")
                index += 1
                continue

            list_match = re.match(r"^(\s*)([-+*]|\d+[.)])\s+(.*)$", line)
            if list_match:
                indent = len(list_match.group(1).expandtabs(4))
                depth = min(indent // 2, 1)
                marker = list_match.group(2)
                text = list_match.group(3)
                task = re.match(r"^\[([ xX])\]\s+(.*)$", text)
                if task:
                    text = ("☒ " if task.group(1).lower() == "x" else "☐ ") + task.group(2)
                if marker in {"-", "+", "*"}:
                    level_key = "level_2" if depth else "level_1"
                    prefix = self.config["lists"][level_key]["bullet"] + "\t"
                else:
                    prefix = marker + "\t"
                    self.stats["numbered_list_items"] += 1
                self.add_paragraph(prefix + text, "list", depth=depth)
                index += 1
                continue

            if re.match(r"^\s*>", line):
                quote_lines: list[str] = []
                while index < len(lines) and re.match(r"^\s*>", lines[index]):
                    quote_lines.append(re.sub(r"^\s*>\s?", "", lines[index]))
                    index += 1
                callout = re.match(r"^\[!([\w-]+)\]\s*(.*)$", quote_lines[0]) if quote_lines else None
                if callout:
                    label = callout.group(2) or callout.group(1).capitalize()
                    content = " ".join(quote_lines[1:]).strip()
                    paragraph = self.add_paragraph("", "quote")
                    add_inline(
                        paragraph,
                        label,
                        self.config,
                        bold=True,
                        footnotes=self.footnote_numbers,
                        url_footnotes=self.web_footnotes,
                    )
                    if content:
                        paragraph.add_run().add_break()
                        add_inline(
                            paragraph,
                            protect_short_words(
                                content, self.config["line_endings"]["protect_short_words_up_to"]
                            ),
                            self.config,
                            footnotes=self.footnote_numbers,
                            url_footnotes=self.web_footnotes,
                        )
                else:
                    self.add_paragraph(" ".join(quote_lines).strip(), "quote")
                continue

            if is_horizontal_rule(line) or re.fullmatch(r"\s*<!--.*-->\s*", line):
                index += 1
                continue

            paragraph_lines = [line]
            index += 1
            while index < len(lines) and not starts_block(lines, index):
                paragraph_lines.append(lines[index])
                index += 1
            text = ""
            for part in paragraph_lines:
                if part.endswith("  "):
                    text += part.rstrip() + "\n"
                else:
                    text += part.strip() + " "
            self.add_paragraph(text.rstrip(), "body")

    def export(self, output: Path, *, force: bool = False) -> dict[str, Any]:
        try:
            raw = self.note_path.read_text(encoding="utf-8-sig")
        except OSError as exc:
            raise ExportError(f"Не удалось прочитать заметку {self.note_path}: {exc}") from exc
        source_lines, frontmatter_title = split_frontmatter(raw.splitlines())
        self.build(source_lines, frontmatter_title)
        short_word_limit = self.config["line_endings"]["protect_short_words_up_to"]
        for paragraph in self.document.paragraphs:
            protect_paragraph_short_words(paragraph, short_word_limit)
        for table in self.document.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        protect_paragraph_short_words(paragraph, short_word_limit)

        if output.exists() and not force:
            raise ExportError(f"Файл уже существует: {output}. Используйте --force для замены")
        output.parent.mkdir(parents=True, exist_ok=True)
        temporary_name = None
        try:
            with tempfile.NamedTemporaryFile(
                prefix=output.stem + "-", suffix=".docx", dir=output.parent, delete=False
            ) as temporary:
                temporary_name = temporary.name
            self.document.save(temporary_name)
            markdown_notes = {
                self.footnote_numbers[identifier]: plain_inline(text)
                for identifier, text in self.footnote_definitions.items()
            }
            footnote_stats = add_footnotes_to_docx(
                Path(temporary_name),
                markdown_notes,
                self.web_footnotes,
                self.config["footnotes"]["url_dot_after_number"],
            )
            self.stats["footnotes"] = footnote_stats["markdown"]
            self.stats["web_footnotes"] = footnote_stats["web"]
            os.replace(temporary_name, output)
        except (OSError, ValueError) as exc:
            if temporary_name:
                Path(temporary_name).unlink(missing_ok=True)
            raise ExportError(f"Не удалось сохранить DOCX {output}: {exc}") from exc
        return verify_document(output, self.config)


def verify_document(path: Path, config: dict[str, Any]) -> dict[str, bool]:
    document = Document(path)
    section = document.sections[0]
    margins = config["margins_mm"]
    margin_checks = {
        "left": abs(section.left_margin.mm - margins["left"]) < 0.1,
        "right": abs(section.right_margin.mm - margins["right"]) < 0.1,
        "top": abs(section.top_margin.mm - margins["top"]) < 0.1,
        "bottom": abs(section.bottom_margin.mm - margins["bottom"]) < 0.1,
    }
    title = document.paragraphs[0]
    title_sizes = {
        round(run.font.size.pt, 2)
        for run in title.runs
        if run.text and run.font.size is not None
    }
    header_xml = section.header._element.xml
    first_header_xml = section.first_page_header._element.xml
    settings = document.settings.element
    auto_hyphenation = settings.find(qn("w:autoHyphenation"))
    update_fields = settings.find(qn("w:updateFields"))
    field_shading = settings.find(qn("w:fieldShading"))
    toc_title = next(
        (paragraph for paragraph in document.paragraphs if paragraph.text == config["toc"]["title"]),
        None,
    )
    document_xml = document._element.xml
    page_breaks = document._element.xpath('.//w:br[@w:type="page"]')
    toc_one_paragraphs = [p for p in document.paragraphs if p.style.name == "TOC 1"]
    toc_one_style = document.styles["TOC 1"]
    checks = {
        "margins": all(margin_checks.values()),
        "title_centered": title.alignment == WD_ALIGN_PARAGRAPH.CENTER,
        "title_font_size": title_sizes == {float(config["font"]["title_size_pt"])},
        "title_bold": all(run.bold for run in title.runs if run.text),
        "page_field_in_default_header": "PAGE" in header_xml,
        "no_page_field_on_first_page": "PAGE" not in first_header_xml,
        "different_first_page": bool(section.different_first_page_header_footer),
        "auto_hyphenation_disabled": auto_hyphenation is not None
        and auto_hyphenation.get(qn("w:val")) == "false",
        "toc_field": "TOC \\o" in document_xml,
        "toc_starts_new_page": toc_title is not None
        and bool(toc_title.paragraph_format.page_break_before),
        "body_starts_after_page_break": len(page_breaks) >= 1,
        "fields_update_on_open": update_fields is not None
        and update_fields.get(qn("w:val")) == "true",
        "toc_field_shading_never": field_shading is not None
        and field_shading.get(qn("w:val")) == "never",
        "toc_has_no_explicit_shading": not toc_one_style.element.xpath(".//w:shd")
        and all(not paragraph._p.xpath(".//w:shd") for paragraph in toc_one_paragraphs),
        "toc_level_1_bold": bool(toc_one_style.font.bold)
        and all(
            run.bold is not False
            for paragraph in toc_one_paragraphs
            for run in paragraph.runs
            if run.text
        ),
    }
    failed = [name for name, passed in checks.items() if not passed]
    if failed:
        raise ExportError("Созданный DOCX не прошёл проверку: " + ", ".join(failed))
    return checks


def relative_or_absolute(path: Path, root: Path) -> str:
    try:
        return str(path.resolve().relative_to(root.resolve()))
    except ValueError:
        return str(path.resolve())


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Экспорт заметки Obsidian/Markdown в DOCX по требованиям оформления"
    )
    parser.add_argument("note", type=Path, help="Путь к исходной .md заметке")
    parser.add_argument("--output", "-o", type=Path, help="Путь к результату .docx")
    parser.add_argument("--title", help="Явный заголовок документа")
    parser.add_argument("--vault-root", type=Path, default=Path.cwd(), help="Корень vault")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="JSON с параметрами")
    parser.add_argument("--force", action="store_true", help="Перезаписать существующий DOCX")
    parser.add_argument(
        "--no-field-refresh",
        action="store_true",
        help="Не рассчитывать номера страниц оглавления через LibreOffice",
    )
    return parser.parse_args(argv)


def refresh_toc_fields(output: Path) -> dict[str, Any]:
    script = SKILL_ROOT / "scripts" / "refresh_fields.py"
    try:
        completed = subprocess.run(
            [sys.executable, str(script), str(output)],
            capture_output=True,
            text=True,
            timeout=600,
        )
        lines = completed.stdout.strip().splitlines()
        if not lines:
            return {
                "status": "error",
                "message": completed.stderr.strip() or "Постпроцессор оглавления не вернул результат",
            }
        return json.loads(lines[-1])
    except (OSError, subprocess.TimeoutExpired, json.JSONDecodeError) as exc:
        return {"status": "error", "message": str(exc)}


def main(argv: Iterable[str] | None = None) -> int:
    args = parse_args(argv)
    vault_root = args.vault_root.expanduser().resolve()
    note = args.note.expanduser()
    if not note.is_absolute():
        note = vault_root / note
    note = note.resolve()
    if not note.is_file():
        print(f"Ошибка: заметка не найдена: {note}", file=sys.stderr)
        return 2
    if note.suffix.lower() != ".md":
        print(f"Ошибка: ожидается Markdown-файл .md: {note}", file=sys.stderr)
        return 2

    if args.output:
        output = args.output.expanduser()
        if not output.is_absolute():
            output = Path.cwd() / output
    elif os.environ.get("NOTE_DOCX_EXPORT_OUTPUT_IN_VAULT") == "1":
        output = vault_root / "outputs" / "note-docx-export" / f"{note.stem}.docx"
    else:
        output = SKILL_ROOT / "outputs" / f"{note.stem}.docx"
    output = output.resolve()
    if output.suffix.lower() != ".docx":
        print(f"Ошибка: результат должен иметь расширение .docx: {output}", file=sys.stderr)
        return 2

    try:
        config_path = args.config.expanduser()
        if not config_path.is_absolute():
            config_path = SKILL_ROOT / config_path
        config = load_config(config_path.resolve())
        exporter = NoteExporter(note, vault_root, config, title=args.title)
        checks = exporter.export(output, force=args.force)
    except ExportError as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 1

    field_refresh: dict[str, Any] = {"status": "not_needed"}
    if (
        exporter.stats["toc_entries"] or exporter.stats["numbered_list_items"]
    ) and not args.no_field_refresh:
        field_refresh = refresh_toc_fields(output)
        if field_refresh.get("status") not in {"updated", "not_needed"}:
            message = field_refresh.get("message") or "Не найдены все заголовки при расчёте страниц"
            exporter.warnings.append(f"Оглавление требует обновления в Word: {message}")

    result = {
        "source": relative_or_absolute(note, vault_root),
        "output": relative_or_absolute(output, SKILL_ROOT),
        "title": exporter.title,
        "statistics": exporter.stats,
        "warnings": exporter.warnings,
        "verification": checks,
        "field_refresh": field_refresh,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if field_refresh.get("status") in {"partial", "error"}:
        return 3
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
