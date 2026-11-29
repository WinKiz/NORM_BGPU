import argparse
from datetime import date
import json
import re

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

from gost import BIB, CAPTIONS, FONT, WEB, chapter, starts_page, text

DATE = re.compile(r"дата обращения\s*:\s*(\d{1,2})\.(\d{1,2})\.(\d{4})", re.I)
ADDRESS = re.compile(r"(?:https?://|www\.)[^\s<>()]+", re.I)
OFF = {"0", "false", "off"}


def value(p, key, attr="val"):
    result = p._p.xpath(f"./w:pPr/w:{key}/@w:{attr}")
    item = p.style
    while not result and item is not None:
        result = item._element.xpath(f"./w:pPr/w:{key}/@w:{attr}")
        item = item.base_style
    return result[0] if result else None


def inherited_style(item, property_path):
    while item is not None:
        value = item._element.xpath(property_path)
        if value:
            return value[0]
        item = item.base_style
    return None


def reference_note(p):
    t = text(p)
    links = [h.url for h in p.hyperlinks if h.url]
    if not (WEB.search(t) or links):
        return []
    messages = []
    if not ADDRESS.search(t) and not any(ADDRESS.search(url) for url in links):
        messages.append("нет URL или адреса гиперссылки")
    if not re.sub(r"^[\d.\s]+", "", t.split("http", 1)[0]).strip(" –—:-"):
        messages.append("нет названия или пояснения ресурса")
    match = DATE.search(t)
    try:
        if not match:
            raise ValueError
        day, month, year = map(int, match.groups())
        date(year, month, day)
    except ValueError:
        messages.append("отсутствует корректная дата обращения")
    return messages


def validate(filename, gap="double", template=False):
    doc = Document(filename)
    errors, review = [], []
    hyph = doc.settings.element.xpath("./w:autoHyphenation")
    if not hyph or hyph[0].get(qn("w:val")) in OFF:
        errors.append("Автоматическая расстановка переносов выключена")
    if len(doc.sections) < 3:
        errors.append("Ожидаются отдельные разделы титула, содержания и основного текста")
    for i, s in enumerate(doc.sections):
        expected = ((21, s.page_width), (29.7, s.page_height), (2 if i == 0 else 3, s.left_margin),
                    (1.5, s.right_margin), (2, s.top_margin), (2, s.bottom_margin))
        if any(actual is None or abs(expected_cm - actual.cm) > .02 for expected_cm, actual in expected):
            errors.append(f"Раздел {i+1}: неверный формат бумаги или поля")
        if i in (1, 2) and s.start_type != 2:
            errors.append(f"Раздел {i+1}: нужен разрыв со следующей страницы")
        if s._sectPr.xpath("./w:pgNumType/@w:start"):
            errors.append(f"Раздел {i+1}: задан перезапуск нумерации")
        if s.different_first_page_header_footer:
            errors.append(f"Раздел {i+1}: включён особый колонтитул первой страницы")
        codes = []
        for part in (s.header, s.footer):
            if part.is_linked_to_previous:
                if i >= 2:
                    errors.append(f"Раздел {i+1}: проверьте связь колонтитула с предыдущим разделом")
                continue
            codes.extend(part._element.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr"))
            if i < 2 and part._element.xpath(".//w:t[normalize-space()]"):
                errors.append(f"Раздел {i+1}: в колонтитуле есть видимый текст")
        has_page = any(re.match(r"^\s*PAGE\b", x) for x in codes)
        if has_page != (i >= 2):
            errors.append(f"Раздел {i+1}: неверная видимость поля PAGE")
    if doc.settings.odd_and_even_pages_header_footer:
        errors.append("Включены разные колонтитулы чётных и нечётных страниц")
    groups = [[]]
    for node in list(doc._body._element)[:-1]:
        groups[-1].append(node)
        if node.xpath("./w:pPr/w:sectPr"):
            groups.append([])
    cover = "\n".join(text(Paragraph(n, doc._body)) for n in groups[0] if n.tag == qn("w:p"))
    if not re.search(r"г\. Благовещенск\s+\d{4}\s*$", cover):
        errors.append("В конце титульного листа нет строки с городом и годом")
    title_paras = [Paragraph(n, doc._body) for n in groups[0] if n.tag == qn("w:p")]
    bottom = [p for p in title_paras if p.style.name == "GostCoverBottom"]
    cities = [p for p in title_paras if p.style.name == "GostCoverCity"]
    if (not bottom or any(text(p) for p in bottom) or len(cities) != 1
            or cities[0]._p.xpath("./w:pPr/w:framePr")):
        errors.append("Город должен быть обычным абзацем после пустых строк титула")
    if not template and re.search(r"\[\[.+?\]\]", "".join(doc.element.xpath(".//w:t/text()"))):
        review.append("Остались незаполненные поля [[…]]")
    toc_nodes = groups[1] if len(groups) > 1 else []
    toc = [x for n in toc_nodes for x in n.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
           if x.strip().startswith("TOC ")]
    if len(toc) != 1:
        errors.append("В разделе содержания требуется одно поле TOC")
    if doc.element.xpath('.//w:t[contains(., "Обновите оглавление в Word")]'):
        review.append("Поле TOC ещё нужно пересчитать в Word")
    for item in toc:
        match = re.search(r'\\o\s+"1-([1-9])"', item)
        if not match:
            errors.append("В поле TOC отсутствует диапазон уровней заголовков")
    used_toc_levels = {
        int(m[1]) for n in toc_nodes for p in ([n] if n.tag == qn("w:p") else n.xpath(".//w:p"))
        if (m := re.fullmatch(r"toc ([1-9])", Paragraph(p, doc._body).style.name, re.I))
    }
    for level in used_toc_levels:
        name = f"TOC {level}"
        s = next(s for s in doc.styles if s.name.casefold() == name.casefold())
        checks = {"./w:rPr/w:rFonts/@w:ascii": FONT, "./w:rPr/w:sz/@w:val": "28",
                  "./w:pPr/w:spacing/@w:line": "360", "./w:pPr/w:jc/@w:val": "both"}
        if any(inherited_style(s, key) != expected for key, expected in checks.items()) or any(
                inherited_style(s, f"./w:pPr/w:spacing/@w:{key}") not in (None, "0")
                for key in ("before", "after")):
            errors.append(f"Стиль {name}: проверьте Times New Roman 14, интервалы 0/0 и 1,5, выравнивание по ширине")

    title_tables = [n for n in groups[0] if n.tag == qn("w:tbl")]
    if len(title_tables) != 1:
        errors.append("На титуле требуется таблица блока подписей")
    else:
        from docx.table import Table
        previous = title_tables[0].getprevious()
        count = 0
        while previous is not None and previous.tag == qn("w:p") and not text(Paragraph(previous, doc._body)):
            count += 1
            previous = previous.getprevious()
        if count != 2:
            errors.append("Перед блоком подписей титула требуется ровно две пустые строки")
        rows = Table(title_tables[0], doc._body).rows
        if len(rows) != 6 or any(len(row.cells) != 4 for row in rows):
            errors.append("На титуле ожидаются два блока по три строки и четыре колонки")
        else:
            for i, label in ((0, "Исполнитель:"), (3, "Руководитель:")):
                if (rows[i].cells[0].text != label or value(rows[i].cells[0].paragraphs[0], "jc") not in (None, "left")
                        or value(rows[i+1].cells[3].paragraphs[0], "jc") != "right"
                        or not rows[i+1].cells[3].text.strip()
                        or [c.text for c in rows[i+2].cells[1:3]] != ["дата", "подпись"]):
                    errors.append(f"Титул: проверьте выравнивание и данные блока «{label}»")
                if any(not c.paragraphs[0]._p.xpath("./w:pPr/w:pBdr/w:bottom")
                       for c in rows[i+1].cells[1:3]):
                    errors.append(f"Титул: проверьте линии для даты и подписи блока «{label}»")

    bibliography = False
    found_refs = False
    current_table = None
    blocks = list(doc._body._element)[:-1]
    start = sum(map(len, groups[:2]))
    first_body = next((i for i in range(start, len(blocks))
                       if blocks[i].xpath(".//w:t[normalize-space()] | .//w:drawing | .//w:tbl")), start)
    for idx, node in enumerate(blocks[start:], start):
        if node.tag != qn("w:p"):
            if node.tag != qn("w:tbl"):
                review.append(f"Блок {idx+1}: нестандартный контейнер; нужна ручная проверка")
            continue
        p = Paragraph(node, doc._body)
        t = text(p)
        role = p.style.name
        heading = role.startswith("Heading ")
        numbered = role == "Heading 1" and chapter(p)
        page_before = value(p, "pageBreakBefore")
        has_break = page_before is not None and page_before not in OFF
        if not has_break and p.paragraph_format.page_break_before:
            has_break = True
        if has_break != (role == "Heading 1" and starts_page(p) and idx != first_body) or node.xpath("./w:r/w:br[@w:type='page']"):
            errors.append(f"Блок {idx+1}: проверьте начало раздела первого уровня на новой странице")
        prose = node.xpath(".//w:t[not(ancestor::w:hyperlink or ancestor::w:ins or ancestor::w:del)]/text()")
        if any("—" in re.sub(r"\x5cS*https?://\x5cS+|\x5cS*www\x5c.\x5cS+", "", run) for run in prose):
            errors.append(f"Блок {idx+1}: для тире нужен символ «–»")
        if heading:
            level = int(role.rsplit(" ", 1)[-1])
            bibliography = bool(BIB.fullmatch(t))
            found_refs |= bibliography
            if level == 1 and t != t.upper():
                errors.append(f"Блок {idx+1}: ключевой заголовок должен быть прописными")
            expected_align = "center" if level == 1 and not numbered else "left"
            if (value(p, "jc") or "left") != expected_align:
                errors.append(f"Блок {idx+1}: неверное выравнивание заголовка")
        elif bibliography and t:
            review.extend(f"Блок {idx+1}, источник: {note}" for note in reference_note(p))
        if heading or role in CAPTIONS:
            for step in (-1, 1):
                cursor = idx + step
                if step == -1 and has_break:
                    continue
                separators = []
                while start <= cursor < len(blocks) and blocks[cursor].tag == qn("w:p"):
                    neighbor = Paragraph(blocks[cursor], doc._body)
                    if neighbor.style.name != "GostSeparator":
                        break
                    separators.append(neighbor)
                    cursor += step
                if (not start <= cursor < len(blocks) or blocks[cursor].xpath("./w:pPr/w:sectPr")
                        or (step == 1 and blocks[cursor].xpath("./w:pPr/w:pageBreakBefore[not(@w:val='0')]"))):
                    continue
                anchor = node if step == -1 else blocks[cursor]
                if not separators and anchor.xpath("./w:bookmarkStart[starts-with(@w:name, 'GostTopGap')]"):
                    continue
                expected_count, expected_line = (1, "480") if gap == "double" else (2, "240")
                if len(separators) != expected_count or any(
                        text(s) or value(s, "spacing", "line") != expected_line for s in separators):
                    errors.append(f"Блок {idx+1}: неверный разделитель заголовка или подписи")
        if role in CAPTIONS:
            step = -1 if role == "GostFigure" else 1
            cursor = idx + step
            while start <= cursor < len(blocks) and blocks[cursor].tag == qn("w:p"):
                if blocks[cursor].xpath('.//w:t[normalize-space()] | .//w:drawing | .//w:pict | ./w:pPr/w:sectPr'):
                    break
                cursor += step
            if role == "GostFigure":
                if not (start <= cursor < len(blocks) and blocks[cursor].xpath(".//w:drawing | .//w:pict")):
                    review.append(f"Блок {idx+1}: проверьте связь подписи с рисунком выше")
                if value(p, "jc") != "center":
                    errors.append(f"Блок {idx+1}: подпись рисунка должна быть по центру")
            else:
                table_id = t.split()[1 if role == "GostTable" else 2].rstrip("–—-")
                if role == "GostTable":
                    current_table = table_id
                elif current_table != table_id:
                    review.append(f"Блок {idx+1}: сверьте номер продолжения с исходной таблицей")
                if not (cursor < len(blocks) and blocks[cursor].tag == qn("w:tbl")):
                    review.append(f"Блок {idx+1}: проверьте связь подписи с таблицей ниже")
        if not t or node.xpath(".//w:drawing | .//w:pict | .//m:oMath | .//w:object"):
            continue
        if (any(value(p, "spacing", key) not in (None, "0") for key in ("before", "after")) or
                value(p, "spacing", "line") != "360" or
                value(p, "spacing", "lineRule") not in (None, "auto")):
            errors.append(f"Блок {idx+1}: ожидаются интервалы 0/0 и 1,5")
        if not role.startswith("Heading ") and role not in CAPTIONS and value(p, "jc") != "both":
            errors.append(f"Блок {idx+1}: ожидается выравнивание по ширине")
        if not node.xpath("./w:pPr/w:numPr"):
            first = "0" if (role == "Heading 1" and not numbered) or role in CAPTIONS else "709"
            if (value(p, "ind", "firstLine") or "0") != first:
                errors.append(f"Блок {idx+1}: проверьте отступ первой строки")
        for r in p.runs + [r for h in p.hyperlinks for r in h.runs]:
            font_name = (r.font.name or inherited_style(r.style, "./w:rPr/w:rFonts/@w:ascii") or
                         inherited_style(p.style, "./w:rPr/w:rFonts/@w:ascii"))
            size = (r.font.size or inherited_style(r.style, "./w:rPr/w:sz/@w:val") or
                    inherited_style(p.style, "./w:rPr/w:sz/@w:val"))
            if r.text.strip() and (font_name != FONT or size not in ("28", Pt(14))):
                errors.append(f"Блок {idx+1}: обнаружен текст с отличающимся шрифтом или размером")
                break
    if not found_refs:
        review.append("Проверьте наличие и разметку списка использованных источников")
    for idx, t in enumerate(doc.tables, 1):
        repeated = [i for i, r in enumerate(t.rows) if r._tr.xpath("./w:trPr/w:tblHeader[not(@w:val='0')]")]
        if repeated and repeated != list(range(len(repeated))):
            errors.append(f"Таблица {idx}: повторяемые строки должны идти подряд с первой строки")
    return {"errors": errors, "review": review,
            "word_review": "Проверьте PDF из Word: титул и содержание без номера, основной текст с непрерывными номерами, "
                           "положение города, оглавление, переносы, рисунки, продолжения таблиц и ссылки."}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Проверка профиля БГПУ")
    parser.add_argument("docx")
    parser.add_argument("--gap", choices=("double", "two-single"), default="double")
    parser.add_argument("--template", action="store_true")
    args = parser.parse_args()
    report = validate(args.docx, args.gap, args.template)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(1 if report["errors"] else 0)

