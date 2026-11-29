import argparse
import json

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from gost import text


def inspect(filename):
    doc = Document(filename)
    sections = []
    for s in doc.sections:
        info = {k: round(getattr(s, k).cm, 2) if getattr(s, k) is not None else None
                for k in ("page_width", "page_height", "left_margin", "right_margin",
                          "top_margin", "bottom_margin")}
        info["different_first_page"] = s.different_first_page_header_footer
        for key in ("header", "first_page_header", "even_page_header",
                    "footer", "first_page_footer", "even_page_footer"):
            part = getattr(s, key)
            info[key] = ("linked" if part.is_linked_to_previous else
                         part._element.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr"))
        sections.append(info)
    blocks = []
    for i, node in enumerate(list(doc._body._element)[:-1], 1):
        local = node.tag.split("}")[-1]
        if local == "p":
            p = Paragraph(node, doc._body)
            align, line = p.alignment, p.paragraph_format.line_spacing
            first = p.paragraph_format.first_line_indent
            blocks.append({"block": i, "text": text(p), "style": p.style.name,
                           "direct_alignment": align.name if align is not None else None,
                           "direct_line": line if isinstance(line, float) else None,
                           "direct_first_cm": round(first.cm, 2) if first is not None else None,
                           "section_break": bool(node.xpath("./w:pPr/w:sectPr")),
                           "fields": node.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")})
        else:
            blocks.append({"block": i, "type": local})
    return {
        "sections": sections,
        "hyphenation": doc.settings.element.xpath("./w:autoHyphenation/@w:val"),
        "toc_instructions": [x for x in doc.element.xpath(".//w:instrText/text() | .//w:fldSimple/@w:instr")
                             if x.strip().startswith("TOC ")],
        "tables": [{"table": i, "rows": len(t.rows), "repeat_rows": [
            j for j, row in enumerate(t.rows, 1)
            if row._tr.xpath("./w:trPr/w:tblHeader[not(@w:val='0')]")]}
            for i, t in enumerate(doc.tables, 1)],
        "blocks": blocks,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Отчёт о структуре DOCX с номерами блоков")
    parser.add_argument("docx")
    args = parser.parse_args()
    print(json.dumps(inspect(args.docx), ensure_ascii=False, indent=2))

