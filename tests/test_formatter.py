from pathlib import Path
import json
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Inches

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from gost import FONT, text, xml
from inspect_document import inspect
from validate_document import validate

PNG = bytes.fromhex("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
                    "0000000d49444154789c6360606060000000050001a5f645400000000049454e44ae426082")


class FormatterTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.temp = Path(tmp.name)
        self.output = self.temp / "result.docx"

    def format(self, *args, ok=True):
        result = subprocess.run([sys.executable, str(ROOT / "scripts/format_document.py"),
                                 str(self.output), *map(str, args)], capture_output=True)
        self.assertEqual(result.returncode == 0, ok, result.stderr)

    def test_template_sections_toc_cover_and_fonts(self):
        self.format("--year", "2026")
        self.assertEqual(validate(self.output, template=True)["errors"], [])
        doc = Document(self.output)
        self.assertEqual(len(doc.sections), 3)
        self.assertTrue(doc.settings.element.xpath("./w:autoHyphenation[@w:val='1']"))
        self.assertEqual(doc.styles["GostCover"].font.name, FONT)
        self.assertEqual(doc.styles["GostCover"].font.size.pt, 14)
        self.assertTrue(any(p.style.name == "GostCoverBottom" and not p.text for p in doc.paragraphs))
        self.assertFalse(doc.element.xpath(".//w:pPr/w:framePr"))
        self.assertTrue(doc.tables[0].cell(1, 2).paragraphs[0]._p.xpath("./w:pPr/w:pBdr/w:bottom"))
        for t in ("ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"):
            p = next(p for p in doc.paragraphs if p.text == t)
            self.assertTrue(p.paragraph_format.page_break_before)
            self.assertTrue(p._p.getprevious().xpath(".//w:t[normalize-space()]"))
        self.assertEqual(sum("Благовещенск 2026" in p.text for p in doc.paragraphs), 1)
        self.assertFalse(doc.sections[0].header._element.xpath(".//w:instrText"))
        self.assertFalse(doc.sections[1].header._element.xpath(".//w:instrText"))
        self.assertEqual(doc.sections[2].header._element.xpath(".//w:instrText/text()"), [" PAGE "])
        self.assertEqual(inspect(self.output)["toc_instructions"], [' TOC \\o "1-3" \\h \\z '])

    def test_existing_body_figure_tables_bibliography_and_single_gaps(self):
        source = self.temp / "source.docx"
        d = Document()
        d.add_paragraph("Старый титул")
        d.add_paragraph("Старое содержание")
        d.add_paragraph("Введение")
        body = d.add_paragraph("Обычный текст — пример.")
        body.add_run().add_break(WD_BREAK.PAGE)
        d.add_paragraph("1 Пример главы")
        sub = d.add_paragraph("1.1 Пример подглавы")
        sub.paragraph_format.page_break_before = True
        pic = self.temp / "pixel.png"
        pic.write_bytes(PNG)
        d.add_picture(str(pic), width=Inches(.5))
        d.add_paragraph("Рисунок 1 — Пример")
        d.add_paragraph("Таблица 1 – Пример")
        table = d.add_table(2, 1)
        table.cell(0, 0).text = "Шапка"
        table.cell(1, 0).text = "Строка"
        d.add_paragraph("Продолжение таблицы 1")
        d.add_table(2, 1).cell(0, 0).text = "Шапка"
        d.add_paragraph("Список использованных источников")
        good = "Документация организации. – URL: https://example.org/a (дата обращения: 29.02.2024)."
        bad = "Сайт организации. – URL: https://example.org/b (дата обращения: 29.02.2025)."
        d.add_paragraph(good)
        d.add_paragraph(bad)
        d.save(source)
        original = source.read_bytes()
        cover = self.temp / "cover.json"
        cover.write_text(json.dumps({"student": "Тестовое имя", "course": "3"}), encoding="utf-8")
        headings = self.temp / "headings.json"
        headings.write_text('{"5": 1, "6": 2}', encoding="utf-8")
        table_headers = self.temp / "table_headers.json"
        table_headers.write_text('{"1": 1, "2": 1}', encoding="utf-8")
        self.format("--source", source, "--body-start", "3", "--cover", cover,
                    "--headings", headings, "--table-headers", table_headers, "--gap", "two-single")
        self.assertEqual(original, source.read_bytes())
        result = Document(self.output)
        values = [text(p) for p in result.paragraphs]
        self.assertNotIn("Старое содержание", values)
        self.assertEqual(result.tables[0].cell(0, 0).text, "Исполнитель:")
        self.assertEqual(result.tables[0].cell(1, 3).text, "Тестовое имя")
        self.assertEqual(result.tables[0].cell(1, 3).paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertIn("Обычный текст – пример.", values)
        self.assertFalse(result.element.xpath(".//w:br[@w:type='page']"))
        chapter = next(p for p in result.paragraphs if p.text == "1 ПРИМЕР ГЛАВЫ")
        sub = next(p for p in result.paragraphs if p.text == "1.1 Пример подглавы")
        self.assertEqual(chapter.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertTrue(chapter.paragraph_format.page_break_before)
        self.assertFalse(sub.paragraph_format.page_break_before)
        self.assertTrue(sub.paragraph_format.keep_with_next)
        self.assertIn("Рисунок 1 – Пример", values)
        self.assertIn("1 ПРИМЕР ГЛАВЫ", values)
        self.assertIn("1.1 Пример подглавы", values)
        self.assertIn(good, values)
        self.assertIn(bad, values)
        self.assertEqual(len(result.inline_shapes), 1)
        self.assertEqual(result.tables[1].cell(1, 0).text, "Строка")
        self.assertTrue(result.tables[2].rows[0]._tr.xpath(".//w:tblHeader"))
        report = validate(self.output, "two-single")
        self.assertEqual(report["errors"], [])
        self.assertEqual(sum("корректная дата" in x for x in report["review"]), 1)

    def test_fails_for_existing_toc_in_body_and_unrelated_header(self):
        self.format()
        source = self.temp / "source.docx"
        self.output.replace(source)
        self.format("--source", source, ok=False)
        d = Document()
        d.sections[0].header.paragraphs[0].text = "Служебный заголовок"
        d.add_paragraph("Введение")
        d.save(source)
        self.format("--source", source, ok=False)

    def test_detects_hidden_page_field_and_bad_spacing(self):
        self.format()
        d = Document(self.output)
        d.sections[0].header.paragraphs[0]._p.append(xml("fldSimple", instr="PAGE"))
        p = next(x for x in d.paragraphs if text(x) == "[[основной текст]]")
        p._p.get_or_add_pPr().find(qn("w:spacing")).set(qn("w:line"), "240")
        d.save(self.output)
        report = validate(self.output, template=True)
        self.assertTrue(any("видимость поля PAGE" in s for s in report["errors"]))
        self.assertTrue(any("0/0 и 1,5" in s for s in report["errors"]))


if __name__ == "__main__":
    unittest.main()

