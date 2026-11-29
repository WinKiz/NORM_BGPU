import argparse
from datetime import date
import json
from pathlib import Path
import re
from tempfile import NamedTemporaryFile

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph

FONT = "Times New Roman"
TITLE = {
    "university": "«Благовещенский государственный педагогический университет»",
    "ministry": "МИНИСТЕРСТВО ПРОСВЕЩЕНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ",
    "institution": "Федеральное государственное бюджетное образовательное учреждение высшего образования",
}
FIELDS = ("faculty", "department", "topic", "discipline", "course", "program", "student", "supervisor")
LABELS = ("название факультета", "название кафедры", "тема", "дисциплина",
          "номер курса", "направление подготовки", "ФИО исполнителя", "ФИО руководителя")
MAIN = re.compile(r"^(ВВЕДЕНИЕ|ЗАКЛЮЧЕНИЕ|ВЫВОДЫ|БИБЛИОГРАФИЯ|СПИСОК (?:ИСПОЛЬЗОВАНН[А-ЯЁ]+ )?(?:ИСПОЛЬЗУЕМЫХ )?(?:ИСТОЧНИКОВ|ЛИТЕРАТУРЫ)|ПРИЛОЖЕНИЕ(?:\s+.*)?)$", re.I)
CHAPTER = re.compile(r"^(?:глава\s+)?\d+[.)]?\s+\S", re.I)
BIB = re.compile(r"^(?:БИБЛИОГРАФИЯ|СПИСОК .*?(?:ИСТОЧНИКОВ|ЛИТЕРАТУРЫ))$", re.I)
CAPTIONS = {
    "GostFigure": re.compile(r"^(?:Рисунок|Рис\.)\s+[А-ЯA-Z]?\d+(?:\.\d+)*\s*[-–—]\s*\S", re.I),
    "GostTable": re.compile(r"^Таблица\s+[А-ЯA-Z]?\d+(?:\.\d+)*\s*[-–—]\s*\S", re.I),
    "GostContinuation": re.compile(r"^Продолжение таблицы\s+[А-ЯA-Z]?\d+(?:\.\d+)*\s*$", re.I),
}
WEB = re.compile(r"https?://|\bwww\.|\bURL\b|режим доступа|электронный ресурс|\[сайт\]", re.I)


def xml(tag, **attrs):
    element = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        element.set(qn("w:" + k), str(v))
    return element


def replace(parent, name, **attrs):
    for old in parent.findall(qn("w:" + name)):
        parent.remove(old)
    element = xml(name, **attrs)
    parent.append(element)
    return element


def text(p):
    return "".join(p._p.xpath('.//w:t/text()')).strip()


def save(doc, path):
    path = Path(path)
    if path.suffix.lower() != ".docx":
        raise ValueError("Выходной файл должен иметь расширение .docx")
    with NamedTemporaryFile(dir=path.parent, delete=False) as tmp:
        temp = Path(tmp.name)
    try:
        doc.save(temp)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def face(run):
    run.font.name = FONT
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(0, 0, 0)
    props = run._element.get_or_add_rPr()
    fonts = props.rFonts
    for key in list(fonts.attrib):
        if "theme" in key.lower():
            del fonts.attrib[key]
    for key in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn("w:" + key), FONT)
    replace(props, "szCs", val=28)
    replace(props, "lang", val="ru-RU", eastAsia="ru-RU", bidi="ru-RU")


def geometry(target, align=Align.JUSTIFY, first=1.25, line=1.5):
    f = target.paragraph_format
    f.alignment = align
    f.space_before = f.space_after = Pt(0)
    f.line_spacing = line
    f.left_indent = f.right_indent = Pt(0)
    f.first_line_indent = Cm(first)
    props = target._element.get_or_add_pPr()
    spacing = props.find(qn("w:spacing"))
    for name in ("beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"):
        spacing.attrib.pop(qn("w:" + name), None)
    indent = props.find(qn("w:ind"))
    for name in ("start", "end", "startChars", "endChars", "leftChars", "rightChars",
                 "firstLineChars", "hangingChars"):
        indent.attrib.pop(qn("w:" + name), None)
    replace(props, "contextualSpacing", val=0)
    replace(props, "suppressAutoHyphens", val=0)


def style(doc, name):
    if name.startswith("TOC "):
        found = next((s for s in doc.styles if s.name.casefold() == name.casefold()), None)
        item = found if found is not None else doc.styles.add_style(name.lower(), WD_STYLE_TYPE.PARAGRAPH)
        item._element.attrib.pop(qn("w:customStyle"), None)
        return item
    if name not in doc.styles:
        doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    return doc.styles[name]


def configure(doc, gap):
    for name in ("Normal", "Default Paragraph Font", "Hyperlink", "FollowedHyperlink",
                 "Header", "Footer", "GostCover", "GostCoverBottom", "GostCoverCity",
                 "GostContents", "GostSeparator",
                 "GostBody", "GostFigure", "GostTable", "GostContinuation", "GostImage",
                 *(f"Heading {i}" for i in range(1, 10)),
                 *(f"TOC {i}" for i in range(1, 10))):
        if name in ("Hyperlink", "FollowedHyperlink") and name not in doc.styles:
            doc.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
        item = style(doc, name)
        face(item)
        if item.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        item.font.bold = item.font.italic = item.font.all_caps = item.font.small_caps = False
        align, first = Align.JUSTIFY, 0
        if name in ("GostCover", "GostCoverBottom", "GostCoverCity", "GostContents", "Heading 1", "GostFigure", "GostImage"):
            align = Align.CENTER
        if name == "GostBody" or name == "Normal":
            first = 1.25
        if name.startswith("Heading ") and name != "Heading 1":
            align, first = Align.LEFT, 1.25
        if name in ("GostTable", "GostContinuation"):
            align = Align.LEFT
        line = (2.0 if gap == "double" else 1.0) if name == "GostSeparator" else 1.5
        geometry(item, align, first, line)
        fmt = item.paragraph_format
        fmt.page_break_before = False
        fmt.keep_with_next = name.startswith("Heading ") or name in (
            "GostContents", "GostImage", "GostTable", "GostContinuation", "GostSeparator")
        fmt.keep_together = name.startswith("Heading ")
        if name.startswith("TOC "):
            fmt.left_indent = Cm(0.5 * (int(name[-1]) - 1))
            fmt.tab_stops.clear_all()
            fmt.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    settings = doc.settings.element
    hyphenation = settings.xpath("./w:autoHyphenation")
    if hyphenation:
        hyphenation[0].set(qn("w:val"), "1")
    else:
        settings.insert_element_before(xml("autoHyphenation", val=1),
                                       "w:consecutiveHyphenLimit", "w:hyphenationZone",
                                       "w:doNotHyphenateCaps", "w:compat")
    doc.settings.odd_and_even_pages_header_footer = False
    update = settings.xpath("./w:updateFields")
    if update:
        update[0].set(qn("w:val"), "1")
    else:
        settings.insert_element_before(xml("updateFields", val=1), "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat")


def field(p, instruction, result):
    begin = p.add_run()
    face(begin)
    begin._r.append(xml("fldChar", fldCharType="begin", dirty="true"))
    code = xml("instrText")
    code.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    code.text = " " + instruction + " "
    begin._r.append(code)
    begin._r.append(xml("fldChar", fldCharType="separate"))
    face(p.add_run(result))
    p.add_run()._r.append(xml("fldChar", fldCharType="end"))


def page(section, left=3):
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.orientation = 0
    section.left_margin, section.right_margin = Cm(left), Cm(1.5)
    section.top_margin = section.bottom_margin = Cm(2)
    section.header_distance = section.footer_distance = Cm(1.25)
    section.gutter = Cm(0)


def cover_data(path=None, year=None):
    data = json.loads(Path(path).read_text(encoding="utf-8-sig")) if path else {}
    if not isinstance(data, dict) or set(data) - set(FIELDS + ("group", "supervisor_position")):
        raise ValueError("Проверьте ключи JSON титульного листа")
    if any(not isinstance(v, str) or not v.strip() or "\n" in v or "\r" in v for v in data.values()):
        raise ValueError("Поля титула должны быть непустыми однострочными строками")
    return {**{k: f"[[{label}]]" for k, label in zip(FIELDS, LABELS)}, **data,
            "year": year or date.today().year}


def front(doc, data, levels, gap):
    # Build on a scratch document. Only content with no relationships is transplanted.
    title = Document()
    page(title.sections[0], 2)
    def line(value, role="GostCover", align=None):
        p = title.add_paragraph(value)
        p._p.get_or_add_pPr().append(xml("pStyle", val=role))
        if align is not None:
            p.alignment = align
        return p

    def spacer():
        for _ in range(1 if gap == "double" else 2):
            line("", "GostSeparator")

    for label in ("ministry", "institution", "university"):
        line(TITLE[label])
    for value in ("", "Факультет " + data["faculty"], "Кафедра " + data["department"]):
        line(value)
    spacer()
    line("КУРСОВАЯ РАБОТА")
    spacer()
    line("на тему: " + data["topic"], "GostBody")
    line("по дисциплине: " + data["discipline"], "GostBody")
    line("")
    line("")
    signatures = title.add_table(rows=0, cols=4)
    signatures.autofit = False
    widths = (6.2, 2.8, 2.8, 5.2)
    for col, width in zip(signatures.columns, widths):
        col.width = Cm(width)
    borders = replace(signatures._tbl.tblPr, "tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(xml(edge, val="nil"))

    def signature_row(values, keep, signature=False):
        row = signatures.add_row()
        replace(row._tr.get_or_add_trPr(), "cantSplit")
        for i, (cell, width, value) in enumerate(zip(row.cells, widths, values)):
            cell.width = Cm(width)
            p = cell.paragraphs[0]
            p._p.get_or_add_pPr().append(xml("pStyle", val="GostCover"))
            p.alignment = (Align.LEFT, Align.CENTER, Align.CENTER, Align.RIGHT)[i]
            p.paragraph_format.keep_with_next = keep
            p.add_run(value)
            if signature and i in (1, 2):
                p.add_run("\u00a0")
                p.paragraph_format.left_indent = p.paragraph_format.right_indent = Cm(.18)
                borders = p._p.pPr.insert_element_before(xml("pBdr"), "w:spacing", "w:ind", "w:jc")
                borders.append(xml("bottom", val="single", sz=4, space=0, color="000000"))

    group = " – группа " + data["group"] if data.get("group") else ""
    signature_row(("Исполнитель:", "", "", ""), True)
    signature_row((data["course"] + " курс" + group, "", "", data["student"]), True, signature=True)
    signature_row((data["program"], "дата", "подпись", ""), False)
    signature_row(("Руководитель:", "", "", ""), True)
    signature_row((data.get("supervisor_position", ""), "", "", data["supervisor"]), True, signature=True)
    signature_row(("", "дата", "подпись", ""), False)
    for _ in range(5):
        line("", "GostCoverBottom")
    line(f'г. Благовещенск {data["year"]}', "GostCoverCity")
    title.add_section(WD_SECTION.NEW_PAGE)
    page(title.sections[-1])
    line("СОДЕРЖАНИЕ", "GostContents")
    spacer()
    field(line("", style(doc, "TOC 1").style_id), rf'TOC \o "1-{levels}" \h \z', "Обновите оглавление в Word")
    title.add_section(WD_SECTION.NEW_PAGE)
    for block in reversed(list(title._body._element)[:-1]):
        doc._body._element.insert(0, block)


def flags(p, role, align, first, line=1.5):
    was_page_break = p.paragraph_format.page_break_before
    p.style = role
    geometry(p, align, first, line)
    p.paragraph_format.page_break_before = bool(was_page_break)
    for r in p.iter_inner_content():
        for run in (r.runs if hasattr(r, "runs") else [r]):
            face(run)


def blank(p):
    return not p.xpath('./*[not(self::w:pPr or self::w:r)] | '
                       './w:r/*[not(self::w:rPr or self::w:tab or (self::w:t and not(normalize-space())))] | '
                       './w:pPr/w:sectPr | ./w:pPr/w:pageBreakBefore[not(@w:val="0")]')


def heading_level(p, overrides, idx):
    if idx in overrides:
        return overrides[idx]
    if MAIN.fullmatch(text(p)):
        return 1
    m = re.fullmatch(r"Heading ([1-9])", p.style.name, re.I)
    if m:
        return int(m[1])
    levels = p._p.xpath("./w:pPr/w:outlineLvl/@w:val")
    return int(levels[0]) + 1 if levels and levels[0] in "012345678" else 0


def chapter(p):
    if MAIN.fullmatch(text(p)):
        return False
    if CHAPTER.match(text(p)):
        return True
    own = p._p.xpath("./w:pPr/w:numPr/w:numId/@w:val")
    inherited = p.style._element.xpath("./w:pPr/w:numPr/w:numId/@w:val")
    return (own or inherited or ["0"])[0] != "0"


def starts_page(p):
    return chapter(p) or bool(MAIN.fullmatch(text(p)))


def normalize_dash(p):
    for node in p._p.xpath(".//w:t[not(ancestor::w:hyperlink or ancestor::w:ins or ancestor::w:del)]"):
        runs = re.split(r"(\S*https?://\S+|\S*www\.\S+)", node.text or "")
        for i in range(0, len(runs), 2):
            runs[i] = runs[i].replace("—", "–")
        node.text = "".join(runs)


def normalize(doc, body, overrides, table_headers, gap):
    separated = []
    first_content = next((p._p for p in body if text(p) or not blank(p._p)), None)
    for idx, p in enumerate(body, 1):
        normalize_dash(p)
        for page_break in p._p.xpath("./w:r/w:br[@w:type='page']"):
            page_break.getparent().remove(page_break)
        p.paragraph_format.page_break_before = False
        t = text(p)
        level = heading_level(p, overrides, idx) if t else 0
        if level:
            numbered = level == 1 and chapter(p)
            centered = level == 1 and not numbered
            flags(p, f"Heading {level}", Align.CENTER if centered else Align.LEFT,
                  0 if centered else 1.25)
            p.paragraph_format.page_break_before = level == 1 and starts_page(p) and p._p is not first_content
            p.paragraph_format.keep_with_next = p.paragraph_format.keep_together = True
            replace(p._p.get_or_add_pPr(), "outlineLvl", val=level-1)
            if level == 1 and not p._p.xpath(".//w:instrText | .//w:fldSimple"):
                for node in p._p.xpath(".//w:t"):
                    node.text = (node.text or "").upper()
            for r in p._p.xpath(".//w:r[w:t]/w:rPr"):
                replace(r, "caps", val=int(level == 1))
                replace(r, "smallCaps", val=0)
            separated.append(p)
            continue
        role = next((k for k, regex in CAPTIONS.items() if regex.match(t)), None)
        if role or (not t and p._p.xpath(".//w:drawing | .//w:pict")):
            role = role or "GostImage"
            flags(p, role, Align.CENTER if role in ("GostFigure", "GostImage") else Align.LEFT, 0)
            p.paragraph_format.keep_with_next = role != "GostFigure"
            if role in CAPTIONS:
                separated.append(p)
            if role == "GostFigure":
                neighbor = p._p.getprevious()
                gaps = []
                while neighbor is not None and neighbor.tag == qn("w:p") and blank(neighbor):
                    gaps.append(neighbor)
                    neighbor = neighbor.getprevious()
                if neighbor is not None and neighbor.xpath(".//w:drawing | .//w:pict"):
                    for node in [neighbor, *gaps]:
                        Paragraph(node, doc._body).paragraph_format.keep_with_next = True
        elif t and not p._p.xpath(".//m:oMath | .//w:drawing | .//w:pict | .//w:object"):
            # Preserve the original paragraph style and underlying list numbering.
            geometry(p, first=0 if p._p.xpath("./w:pPr/w:numPr") else 1.25)
            for r in p.runs + [r for h in p.hyperlinks for r in h.runs]:
                face(r)
    for p in separated:
        for left in (True, False):
            neighbor = p._p.getprevious() if left else p._p.getnext()
            while neighbor is not None and neighbor.tag == qn("w:p") and blank(neighbor):
                discarded = neighbor
                neighbor = neighbor.getprevious() if left else neighbor.getnext()
                discarded.getparent().remove(discarded)
            if neighbor is None or neighbor.tag == qn("w:sectPr"):
                continue
            if left and (p.paragraph_format.page_break_before or neighbor.xpath("./w:pPr/w:sectPr")):
                continue
            if not left and neighbor.xpath("./w:pPr/w:sectPr | ./w:pPr/w:pageBreakBefore[not(@w:val='0')]"):
                continue
            if neighbor.tag == qn("w:p") and Paragraph(neighbor, doc._body).style.name == "GostSeparator":
                continue
            for _ in range(1 if gap == "double" else 2):
                sep = xml("p")
                if left:
                    p._p.addprevious(sep)
                else:
                    p._p.addnext(sep)
                pp = Paragraph(sep, doc._body)
                flags(pp, "GostSeparator", Align.LEFT, 0, 2.0 if gap == "double" else 1.0)
                pp.paragraph_format.keep_with_next = left or p.style.name != "GostFigure"
    def cells(table):
        for cell in {c._tc: c for row in table.rows for c in row.cells}.values():
            for p in cell.paragraphs:
                normalize_dash(p)
                geometry(p, Align.LEFT, 0)
                for r in p.runs + [r for h in p.hyperlinks for r in h.runs]:
                    face(r)
            for inner in cell.tables:
                cells(inner)
    for idx, table in enumerate(doc.tables, 1):
        cells(table)
        if idx in table_headers:
            for i, row in enumerate(table.rows):
                for old in row._tr.xpath("./w:trPr/w:tblHeader"):
                    old.getparent().remove(old)
                if i < table_headers[idx]:
                    replace(row._tr.get_or_add_trPr(), "tblHeader", val=1)


def benign_headers(doc):
    for section in doc.sections:
        for part in (section.header, section.footer, section.first_page_header, section.first_page_footer,
                     section.even_page_header, section.even_page_footer):
            if part.is_linked_to_previous:
                continue
            root = part._element
            codes = root.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
            visible = "".join(root.xpath(".//w:t/text()")).strip()
            if root.xpath(".//w:tbl | .//w:drawing | .//w:pict | .//w:object") or any(
                    not re.match(r"^\s*PAGE\b", code) for code in codes) or (
                        visible and not (codes and visible.isdecimal())):
                raise ValueError("В колонтитулах есть содержимое помимо номера страницы. Обработайте их вручную.")


def numbering(doc):
    for idx, section in enumerate(doc.sections):
        # The two front sections have explicitly empty independent headers and footers.
        section.different_first_page_header_footer = False
        sect = section._sectPr
        for node in sect.xpath("./w:pgNumType | ./w:vAlign | ./w:cols"):
            sect.remove(node)
        for part in (section.header, section.footer, section.first_page_header, section.first_page_footer,
                     section.even_page_header, section.even_page_footer):
            if not part.is_linked_to_previous:
                part.is_linked_to_previous = True
        for part in (section.header, section.footer):
            part.is_linked_to_previous = False
        if idx >= 2:
            p = section.header.paragraphs[0]
            geometry(p, Align.RIGHT, 0)
            field(p, "PAGE", "")


def mapping(path, size, label, max_value):
    data = json.loads(Path(path).read_text(encoding="utf-8-sig")) if path else {}
    if not isinstance(data, dict):
        raise ValueError(f"{label}: ожидается объект JSON")
    result = {}
    for k, v in data.items():
        if not k.isdecimal() or not 1 <= int(k) <= size or type(v) is not int or not 0 <= v <= max_value:
            raise ValueError(f"{label}: некорректная пара {k} → {v}")
        result[int(k)] = v
    return result


def build(args):
    if args.source and Path(args.source).suffix.lower() != ".docx":
        raise ValueError("Сначала сохраните исходный файл в Word как отдельную копию .docx")
    doc = Document(args.source) if args.source else Document()
    if args.source:
        benign_headers(doc)
        blocks = list(doc._body._element)[:-1]
        if not 1 <= args.body_start <= len(blocks):
            raise ValueError("Укажите номер блока начала основного текста из отчёта inspect")
        for block in blocks[:args.body_start-1]:
            block.getparent().remove(block)
        if any(re.match(r"^\s*TOC\b", x) for x in
               doc.element.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")):
            raise ValueError("В сохраняемой части найдено поле TOC. Уточните номер начала основного текста.")
        if not doc.paragraphs:
            raise ValueError("Основной текст должен содержать абзацы")
        # Preserve and separately review nonstandard page layouts instead of flattening them.
        if any(s.orientation != 0 or s._sectPr.xpath('./w:cols[@w:num > 1]') for s in doc.sections):
            raise ValueError("Альбомные или многоколоночные разделы требуют ручной обработки")
    else:
        doc.add_paragraph("ВВЕДЕНИЕ", "Heading 1")
        doc.add_paragraph("[[основной текст]]")
        doc.add_paragraph("1 НАЗВАНИЕ ГЛАВЫ", "Heading 1")
        doc.add_paragraph("1.1 Название подглавы", "Heading 2")
        doc.add_paragraph("[[текст подглавы]]")
        doc.add_paragraph("ЗАКЛЮЧЕНИЕ", "Heading 1")
        doc.add_paragraph("[[текст заключения]]")
        doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "Heading 1")
        doc.add_paragraph("[[подтверждённые библиографические записи]]")
    configure(doc, args.gap)
    paras = doc.paragraphs
    # Overrides use original body block numbers, including tables, just like inspect.
    blocks = list(doc._body._element)[:-1]
    explicit = mapping(args.headings, len(blocks) + args.body_start - 1, "Заголовки", 9)
    valid = {block: idx for idx, block in enumerate(blocks, args.body_start) if block.tag == qn("w:p")}
    if set(explicit) - set(valid.values()):
        raise ValueError("Карта заголовков должна ссылаться на абзацы основной части")
    levels = {idx: explicit[valid[p._p]] for idx, p in enumerate(paras, 1) if valid[p._p] in explicit}
    table_headers = mapping(args.table_headers, len(doc.tables), "Шапки таблиц",
                            max((len(t.rows) for t in doc.tables), default=0))
    if any(not 1 <= rows <= len(doc.tables[i-1].rows) for i, rows in table_headers.items()):
        raise ValueError("Количество строк шапки выходит за границы таблицы")
    normalize(doc, paras, levels, table_headers, args.gap)
    front(doc, cover_data(args.cover, args.year), args.toc_levels, args.gap)
    for idx, section in enumerate(doc.sections):
        page(section, 2 if idx == 0 else 3)
        if idx in (1, 2):
            section.start_type = WD_SECTION.NEW_PAGE
        elif idx > 2:
            section.start_type = WD_SECTION.CONTINUOUS
    numbering(doc)
    save(doc, args.output)


def cli(mode):
    parser = argparse.ArgumentParser(description="Профиль курсовой работы БГПУ")
    if mode == "format":
        parser.add_argument("output")
        parser.add_argument("--source")
        parser.add_argument("--body-start", type=int, default=1, help="Номер первого сохраняемого блока")
        parser.add_argument("--cover", help="JSON с данными титула")
        parser.add_argument("--year", type=int)
        parser.add_argument("--headings", help="JSON с уровнями заголовков по номеру блока, 0 — обычный текст")
        parser.add_argument("--table-headers", help="JSON: номер таблицы → количество повторяемых строк")
        parser.add_argument("--toc-levels", type=int, choices=range(1, 10), default=3)
        parser.add_argument("--gap", choices=("double", "two-single"), default="double")
        args = parser.parse_args()
        try:
            if args.source and Path(args.source).resolve() == Path(args.output).resolve():
                raise ValueError("Укажите отдельный выходной файл")
            build(args)
        except (ValueError, OSError) as exc:
            parser.exit(2, f"{exc}\n")

