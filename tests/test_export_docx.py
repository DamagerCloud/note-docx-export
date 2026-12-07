from __future__ import annotations

import base64
import importlib.util
import io
import json
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "export_docx.py"
SPEC = importlib.util.spec_from_file_location("export_docx", SCRIPT)
MODULE = importlib.util.module_from_spec(SPEC)
assert SPEC.loader is not None
SPEC.loader.exec_module(MODULE)

REFRESH_SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "refresh_fields.py"
REFRESH_SPEC = importlib.util.spec_from_file_location("refresh_fields", REFRESH_SCRIPT)
REFRESH = importlib.util.module_from_spec(REFRESH_SPEC)
assert REFRESH_SPEC.loader is not None
REFRESH_SPEC.loader.exec_module(REFRESH)

# A valid tiny PNG, sufficient for testing that Obsidian image embeds reach DOCX.
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk"
    "/A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def footnotes_xml(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("word/footnotes.xml").decode("utf-8")


class NoteDocxExportTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory(prefix="note-docx-export-test-")
        self.root = Path(self.temporary.name)
        self.config = MODULE.load_config(MODULE.DEFAULT_CONFIG)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def make_note(self, text: str, name: str = "Заметка.md") -> Path:
        note = self.root / name
        note.parent.mkdir(parents=True, exist_ok=True)
        note.write_text(text, encoding="utf-8")
        return note

    def export(self, note: Path, **kwargs):
        output = self.root / "result.docx"
        exporter = MODULE.NoteExporter(note, self.root, self.config, **kwargs)
        checks = exporter.export(output)
        return output, exporter, checks

    def test_full_export_and_house_style(self) -> None:
        assets = self.root / "assets"
        assets.mkdir()
        (assets / "pixel.png").write_bytes(PNG)
        source = """---
title: Тестовый документ
tags: [test]
---
# Тестовый документ

Это основной текст, и текст должен быть оформлен правильно. **Важно**, **из** примера и [сайт](https://example.com).

## Раздел

### Подраздел

- пункт списка
  - второй уровень
1. нумерованный пункт

| Колонка | Вторая |
|---|---|
| текст | значение |

> [!note] Пояснение
> Текст цитаты.

```text
код и текст
```

![[pixel.png]]

Текст со сноской[^1].

[^1]: Пояснение к тексту сноски.

%%
Скрытый комментарий не должен попасть в документ.
%%
"""
        note = self.make_note(source)
        original = note.read_bytes()
        output, exporter, checks = self.export(note)
        self.assertTrue(output.is_file())
        self.assertTrue(all(checks.values()))
        self.assertEqual(note.read_bytes(), original)
        self.assertEqual(exporter.title, "Тестовый документ")
        self.assertEqual(exporter.stats["images"], 1)
        self.assertEqual(exporter.stats["tables"], 1)
        self.assertEqual(exporter.stats["toc_entries"], 2)
        self.assertEqual(exporter.stats["footnotes"], 1)
        self.assertEqual(exporter.stats["web_footnotes"], 1)

        document = Document(output)
        section = document.sections[0]
        self.assertAlmostEqual(section.left_margin.mm, 20, places=1)
        self.assertAlmostEqual(section.right_margin.mm, 20, places=1)
        self.assertAlmostEqual(section.top_margin.mm, 20, places=1)
        self.assertAlmostEqual(section.bottom_margin.mm, 30, places=1)
        self.assertTrue(section.different_first_page_header_footer)
        self.assertIn("PAGE", section.header._element.xml)
        self.assertNotIn("PAGE", section.first_page_header._element.xml)
        self.assertIn("Times New Roman", section.header._element.xml)
        self.assertIn('w:val="30"', section.header._element.xml)  # 15 pt in half-points

        title = document.paragraphs[0]
        self.assertEqual(title.text.replace("\u00a0", " "), "Тестовый документ")
        self.assertEqual(title.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertTrue(all(run.font.size.pt == 20 for run in title.runs if run.text))
        self.assertTrue(all(run.font.name == "Times New Roman" for run in title.runs if run.text))
        self.assertTrue(all(run.bold for run in title.runs if run.text))

        toc_title = next(p for p in document.paragraphs if p.text == "Оглавление")
        self.assertTrue(toc_title.paragraph_format.page_break_before)
        self.assertTrue(all(run.bold for run in toc_title.runs if run.text))
        self.assertTrue(all(run.font.size.pt == 18 for run in toc_title.runs if run.text))
        self.assertIn("TOC \\o", document._element.xml)
        self.assertIn("PAGEREF _Toc000001", document._element.xml)
        self.assertTrue(document.styles["TOC 1"].font.bold)
        self.assertFalse(document.styles["TOC 2"].font.bold)
        self.assertIn('w:fieldShading w:val="never"', document.settings.element.xml)
        self.assertFalse(document.styles["TOC 1"].element.xpath(".//w:shd"))

        body = next(
            p for p in document.paragraphs
            if p.text.replace("\u00a0", " ").startswith("Это основной текст")
        )
        self.assertEqual(body.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertAlmostEqual(body.paragraph_format.first_line_indent.cm, 1.25, places=2)
        self.assertEqual(body.paragraph_format.line_spacing_rule, WD_LINE_SPACING.EXACTLY)
        self.assertAlmostEqual(body.paragraph_format.line_spacing.pt, 18, places=2)
        self.assertIn("Это\u00a0основной", body.text)
        self.assertIn("и\u00a0текст", body.text)
        self.assertIn("из\u00a0примера", body.text)
        self.assertTrue(all(run.font.size.pt == 15 for run in body.runs if run.text))
        self.assertTrue(all(run.font.name == "Times New Roman" for run in body.runs if run.text))

        heading = next(p for p in document.paragraphs if p.text == "Раздел")
        self.assertEqual(heading.style.name, "Heading 1")
        self.assertTrue(heading.paragraph_format.keep_with_next)
        self.assertAlmostEqual(heading.paragraph_format.space_before.pt, 12)
        self.assertAlmostEqual(heading.paragraph_format.space_after.pt, 12)
        self.assertTrue(all(run.bold for run in heading.runs if run.text))
        self.assertTrue(all(run.font.size.pt == 18 for run in heading.runs if run.text))
        subheading = next(p for p in document.paragraphs if p.text == "Подраздел")
        self.assertEqual(subheading.style.name, "Heading 2")
        self.assertTrue(all(run.font.size.pt == 15 for run in subheading.runs if run.text))

        bullet = next(p for p in document.paragraphs if p.text.startswith("–\tпункт"))
        self.assertAlmostEqual(bullet.paragraph_format.left_indent.cm, 2.52, places=2)
        self.assertAlmostEqual(bullet.paragraph_format.first_line_indent.cm, -0.63, places=2)
        self.assertAlmostEqual(bullet.paragraph_format.space_after.pt, 6)
        nested = next(p for p in document.paragraphs if p.text.startswith("-\tвторой"))
        self.assertAlmostEqual(nested.paragraph_format.left_indent.cm, 3.79, places=2)
        numbered = next(p for p in document.paragraphs if p.text.startswith("1.\tнумерованный"))
        self.assertAlmostEqual(numbered.paragraph_format.left_indent.cm, 2.52, places=2)

        footnote_reference = next(
            p for p in document.paragraphs
            if p.text.replace("\u00a0", " ").startswith("Текст со сноской")
        )
        self.assertTrue(any(run.font.superscript for run in footnote_reference.runs))
        notes_xml = footnotes_xml(output)
        self.assertIn("Пояснение к тексту сноски", notes_xml)
        self.assertIn("https://example.com", notes_xml)
        self.assertIn('w:line="360"', notes_xml)
        self.assertNotIn("Скрытый комментарий", "\n".join(p.text for p in document.paragraphs))
        self.assertIn("suppressAutoHyphens", body._p.xml)
        settings = document.settings.element
        auto = settings.find(qn("w:autoHyphenation"))
        self.assertEqual(auto.get(qn("w:val")), "false")

        with self.assertRaises(MODULE.ExportError):
            MODULE.NoteExporter(note, self.root, self.config).export(output)
        MODULE.NoteExporter(note, self.root, self.config).export(output, force=True)

    def test_title_from_h1_and_unsupported_embed(self) -> None:
        note = self.make_note("# Название из заметки\n\nТекст.\n\n![[Другая заметка]]\n")
        output, exporter, _ = self.export(note)
        self.assertEqual(exporter.title, "Название из заметки")
        document = Document(output)
        self.assertEqual(
            sum(
                p.text.replace("\u00a0", " ") == "Название из заметки"
                for p in document.paragraphs
            ),
            1,
        )
        self.assertTrue(any("не раскрыто" in warning for warning in exporter.warnings))

    def test_toc_page_lookup_skips_later_toc_pages(self) -> None:
        entries = [
            {"bookmark": "_Toc000001", "text": "Первый раздел"},
            {"bookmark": "_Toc000002", "text": "Россия–Армения"},
        ]
        pages = [
            "Название",
            "Оглавление Первый раздел....3",
            "Россия–Армения....3",
            "Первый раздел\nОсновной текст",
            "Россия–\nАрмения\nОсновной текст",
        ]
        numbers, missing = REFRESH.locate_headings(entries, pages)
        self.assertEqual(numbers, {"_Toc000001": 4, "_Toc000002": 5})
        self.assertEqual(missing, [])

    def test_toc_page_lookup_handles_real_wrapped_headings(self) -> None:
        headings = [
            "2. Восстановление прямого железнодорожного сообщения Россия–Армения через Абхазию",
            "1. Правовой статус, управление и научное развитие Российско-Армянского университета",
            "1. Государственная регистрация и правовой статус Ереванско-Армянской епархии РПЦ",
            "4. Устойчивая региональная научно-образовательная и культурно-гуманитарная инфраструктура",
        ]
        entries = [
            {"bookmark": f"_Toc{index:06d}", "text": text}
            for index, text in enumerate(headings, start=1)
        ]
        pages = [
            "Название",
            "Оглавление " + " ".join(f"{text}....3" for text in headings),
            "2. Восстановление прямого железнодорожного сообщения Россия–\nАрмения через Абхазию",
            "1. Правовой статус, управление и научное развитие Российско-\nАрмянского университета",
            "1. Государственная регистрация и правовой статус Ереванско-\nАрмянской епархии РПЦ",
            "4. Устойчивая региональная научно-образовательная и культурно-\nгуманитарная инфраструктура",
        ]
        numbers, missing = REFRESH.locate_headings(entries, pages)
        self.assertEqual(
            numbers,
            {
                "_Toc000001": 3,
                "_Toc000002": 4,
                "_Toc000003": 5,
                "_Toc000004": 6,
            },
        )
        self.assertEqual(missing, [])

    def test_refresh_repeats_until_pagination_stabilizes(self) -> None:
        note = self.make_note("# Название\n\n## Раздел\n\nТекст.\n")
        output, _, _ = self.export(note)
        document = Document(output)
        self.assertEqual(REFRESH.write_cached_numbers(document, {"_Toc000001": 9}), 1)
        REFRESH.save_document(document, output)

        class FakePage:
            def __init__(self, text):
                self.text = text

            def extract_text(self):
                return self.text

        class FakeDestination:
            def __init__(self, title, page):
                self.title = title
                self.page = page

        class FakeReader:
            def __init__(self, texts, outline_page):
                self.pages = [FakePage(text) for text in texts]
                self.outline = [FakeDestination("Раздел", outline_page)]

            def get_destination_page_number(self, destination):
                return destination.page - 1

        readers = [
            FakeReader(["Название", "Оглавление", "Раздел\nТекст"], 3),
            FakeReader(["Название", "Оглавление", "Продолжение", "Раздел\nТекст"], 4),
            FakeReader(["Название", "Оглавление", "Продолжение", "Раздел\nТекст"], 4),
        ]
        with mock.patch.object(REFRESH, "find_soffice", return_value="/fake/soffice"), \
                mock.patch.object(REFRESH, "render_pdf", return_value=Path("fake.pdf")), \
                mock.patch.object(REFRESH, "PdfReader", side_effect=readers):
            result = REFRESH.refresh(output)

        self.assertEqual(result["status"], "updated")
        self.assertEqual(result["passes"], 3)
        self.assertEqual(result["changed_values"], 2)
        self.assertTrue(result["pagination_stable"])
        self.assertEqual(result["missing"], [])
        document = Document(output)
        toc = next(p for p in document.paragraphs if p.style.name == "TOC 1")
        self.assertEqual(toc.text, "Раздел\t4")

    def test_pdf_outline_ignores_body_mentions(self) -> None:
        entries = [{"bookmark": "_Toc000001", "text": "Правовой статус университета"}]
        pages = [
            "Название",
            "Оглавление",
            "Правовой статус университета будет рассмотрен ниже.",
            "Правовой статус университета\nОсновной текст",
        ]
        outline = [{"text": "Правовой статус университета", "page": 4}]
        numbers, missing = REFRESH.locate_headings(entries, pages, outline)
        self.assertEqual(numbers, {"_Toc000001": 4})
        self.assertEqual(missing, [])

    def test_block_id_and_mixed_fences_do_not_corrupt_toc(self) -> None:
        source = """# Название

```text
## Ложный заголовок
~~~
```

## Настоящий раздел ^sec

Текст.
"""
        note = self.make_note(source)
        output, exporter, _ = self.export(note)
        self.assertEqual([entry["text"] for entry in exporter.toc_entries], ["Настоящий раздел"])
        document = Document(output)
        headings = [p for p in document.paragraphs if p.style.name == "Heading 1"]
        self.assertEqual([p.text for p in headings], ["Настоящий раздел"])
        self.assertTrue(any("Ложный заголовок" in p.text for p in document.paragraphs))

    def test_footnotes_are_fence_aware_and_follow_reference_order(self) -> None:
        source = """# Название

```text
[^code]: это не сноска
```

Сначала первая ссылка[^b], затем вторая[^a].

## Раздел[^a]

| Таблица |
|---|
| Ячейка[^b] |

> [!note] Цитата
> Сноска в цитате[^a]

[^a]: Определение второй ссылки.
[^b]: Определение первой ссылки.
"""
        note = self.make_note(source)
        output, exporter, _ = self.export(note)
        self.assertEqual(exporter.stats["footnotes"], 2)
        self.assertEqual(exporter.footnote_numbers, {"b": 1, "a": 2})
        self.assertEqual(exporter.toc_entries[0]["text"], "Раздел[^a]")
        document = Document(output)
        body = next(p for p in document.paragraphs if p.text.startswith("Сначала"))
        self.assertEqual(body.text, "Сначала первая ссылка, затем вторая.")
        self.assertIn('w:footnoteReference w:id="1"', body._p.xml)
        self.assertIn('w:footnoteReference w:id="2"', body._p.xml)
        self.assertTrue(
            any(
                "[^code]: это не сноска" in p.text.replace("\u00a0", " ")
                for p in document.paragraphs
            )
        )
        table_cell = document.tables[0].cell(1, 0).paragraphs[0]
        self.assertEqual(table_cell.text, "Ячейка")
        self.assertIn("footnoteReference", table_cell._p.xml)
        self.assertTrue(any(run.font.superscript for run in table_cell.runs))
        quote = next(p for p in document.paragraphs if "Сноска в" in p.text)
        self.assertIn("Сноска в\u00a0цитате", quote.text)
        self.assertIn("footnoteReference", quote._p.xml)
        self.assertTrue(any(run.font.superscript for run in quote.runs))
        toc = next(p for p in document.paragraphs if p.style.name == "TOC 1")
        self.assertTrue(toc.text.startswith("Раздел\t"))
        notes_xml = footnotes_xml(output)
        self.assertIn("Определение первой ссылки", notes_xml)
        self.assertIn("Определение второй ссылки", notes_xml)
        self.assertNotIn("[^code]", notes_xml)

    def test_web_sources_move_to_page_footnotes(self) -> None:
        source = """# Название

1. [https://example.com/very/long/article](https://example.com/very/long/article) — Название статьи.

Абзац с [Источник](https://example.org/reference).
"""
        note = self.make_note(source)
        output, exporter, _ = self.export(note)
        self.assertEqual(exporter.stats["web_footnotes"], 2)
        self.assertEqual(exporter.stats["numbered_list_items"], 1)
        self.assertEqual(REFRESH.count_isolated_list_numbers(["1.\n2. Текст", "1 https://example.com"]), 1)
        document = Document(output)
        list_item = next(p for p in document.paragraphs if p.text.startswith("1.\t"))
        self.assertTrue(list_item.text.startswith("1.\texample.com — Название статьи."))
        self.assertNotIn("https://", list_item.text)
        self.assertIn("footnoteReference", list_item._p.xml)
        body = next(p for p in document.paragraphs if p.text.startswith("Абзац"))
        self.assertIn("example.org", body.text)
        self.assertNotIn("https://", body.text)
        notes_xml = footnotes_xml(output)
        self.assertIn(".\u00a0https://example.com/very/long/article", notes_xml)
        self.assertIn(".\u00a0https://example.org/reference", notes_xml)

    def test_markdown_hard_break_is_preserved(self) -> None:
        note = self.make_note("Первая строка  \nВторая строка\n")
        output, _, _ = self.export(note)
        document = Document(output)
        body = next(p for p in document.paragraphs if p.text.startswith("Первая"))
        self.assertEqual(body.text, "Первая строка\nВторая строка")

    def test_partial_toc_returns_nonzero_exit_code(self) -> None:
        self.make_note("# Название\n\n## Раздел\n\nТекст.\n", "partial.md")
        stdout = io.StringIO()
        with mock.patch.object(MODULE, "SKILL_ROOT", self.root):
            with mock.patch.object(
                MODULE,
                "refresh_toc_fields",
                return_value={"status": "partial", "missing": ["Раздел"]},
            ):
                with redirect_stdout(stdout):
                    exit_code = MODULE.main(["partial.md", "--vault-root", str(self.root)])
        self.assertEqual(exit_code, 3)
        self.assertIn("partial", stdout.getvalue())

    def test_cli_json_and_default_output(self) -> None:
        note = self.make_note("Простой текст.", "CLI.md")
        stdout = io.StringIO()
        with mock.patch.object(MODULE, "SKILL_ROOT", self.root):
            with redirect_stdout(stdout):
                exit_code = MODULE.main(["CLI.md", "--vault-root", str(self.root)])
        self.assertEqual(exit_code, 0)
        result = json.loads(stdout.getvalue())
        self.assertEqual(result["output"], "outputs/CLI.docx")
        output = self.root / "outputs" / "CLI.docx"
        self.assertTrue(output.is_file())
        checks = MODULE.verify_document(output, self.config)
        self.assertTrue(all(checks.values()))


if __name__ == "__main__":
    unittest.main()
