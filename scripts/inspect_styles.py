#!/usr/bin/env python3
"""Inspect styles, page setup, headers/footers, paragraphs, tables, and media
of 00_raw/templates/Шаблон курсовой работы.docx.

00_raw/ is strictly READ-ONLY.
"""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = ROOT / "00_raw" / "templates" / "Шаблон курсовой работы.docx"
OUT_JSON = ROOT / "01_context" / "template_inspection.json"


def emu_to_mm(val: Any) -> float | None:
    if val is None:
        return None
    return round(val.mm, 2)


def pt_val(val: Any) -> float | None:
    if val is None:
        return None
    return round(val.pt, 2)


def inspect_paragraph(p: Any) -> dict[str, Any]:
    from docx.oxml.ns import qn

    pf = p.paragraph_format
    runs_info = []
    has_drawing = False
    for r in p.runs:
        if r._element.findall(".//" + qn("w:drawing")) or r._element.findall(".//" + qn("w:pict")):
            has_drawing = True
        if r.text or has_drawing:
            runs_info.append(
                {
                    "text": r.text,
                    "font": r.font.name,
                    "size_pt": pt_val(r.font.size),
                    "bold": r.bold,
                    "italic": r.italic,
                    "underline": r.underline,
                    "all_caps": r.font.all_caps,
                }
            )
    # Check raw XML for letter spacing (w:spacing w:val) or fields
    spacings = [
        el.get(qn("w:val"))
        for el in p._element.findall(".//" + qn("w:rPr") + "/" + qn("w:spacing"))
    ]
    instr_texts = [el.text for el in p._element.findall(".//" + qn("w:instrText")) if el.text]
    return {
        "text": p.text,
        "style": p.style.name if p.style else None,
        "alignment": str(p.alignment) if p.alignment is not None else None,
        "first_line_indent_mm": emu_to_mm(pf.first_line_indent),
        "left_indent_mm": emu_to_mm(pf.left_indent),
        "right_indent_mm": emu_to_mm(pf.right_indent),
        "space_before_pt": pt_val(pf.space_before),
        "space_after_pt": pt_val(pf.space_after),
        "line_spacing": pf.line_spacing if isinstance(pf.line_spacing, (int, float)) else pt_val(pf.line_spacing),
        "line_spacing_rule": str(pf.line_spacing_rule) if pf.line_spacing_rule is not None else None,
        "keep_with_next": pf.keep_with_next,
        "has_drawing": has_drawing,
        "char_spacings_twips": spacings,
        "field_instrs": instr_texts,
        "runs": runs_info[:12],
    }


def inspect_header_footer(hf: Any) -> dict[str, Any]:
    return {
        "is_linked_to_previous": hf.is_linked_to_previous,
        "paragraphs": [inspect_paragraph(p) for p in hf.paragraphs if p.text.strip() or p._element.findall(".//{*}drawing") or p._element.findall(".//{*}instrText")],
        "tables_count": len(hf.tables),
        "tables": [
            [[c.text.strip() for c in row.cells] for row in t.rows]
            for t in hf.tables
        ],
    }


def main() -> int:
    import docx
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    if not TEMPLATE_PATH.exists():
        print(f"ERROR: Template not found at {TEMPLATE_PATH}", file=sys.stderr)
        return 1

    doc = docx.Document(str(TEMPLATE_PATH))

    # Media files inside zip
    with zipfile.ZipFile(TEMPLATE_PATH, "r") as zf:
        media = [n for n in zf.namelist() if n.startswith("word/media/")]

    sections_info = []
    for i, sec in enumerate(doc.sections):
        sectPr = sec._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        pg_num_info = None
        if pgNumType is not None:
            pg_num_info = {
                "fmt": pgNumType.get(qn("w:fmt")),
                "start": pgNumType.get(qn("w:start")),
            }
        sections_info.append(
            {
                "index": i,
                "start_type": str(sec.start_type),
                "page_width_mm": emu_to_mm(sec.page_width),
                "page_height_mm": emu_to_mm(sec.page_height),
                "top_margin_mm": emu_to_mm(sec.top_margin),
                "bottom_margin_mm": emu_to_mm(sec.bottom_margin),
                "left_margin_mm": emu_to_mm(sec.left_margin),
                "right_margin_mm": emu_to_mm(sec.right_margin),
                "header_distance_mm": emu_to_mm(sec.header_distance),
                "footer_distance_mm": emu_to_mm(sec.footer_distance),
                "different_first_page": sec.different_first_page_header_footer,
                "pgNumType": pg_num_info,
                "header": inspect_header_footer(sec.header),
                "first_page_header": inspect_header_footer(sec.first_page_header),
                "footer": inspect_header_footer(sec.footer),
                "first_page_footer": inspect_header_footer(sec.first_page_footer),
            }
        )

    # Document styles (only paragraph/character/table styles that are used or custom/builtin key ones)
    used_styles: set[str] = set()
    body_items = []
    p_idx = 0
    t_idx = 0
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p = Paragraph(child, doc)
            if p.style:
                used_styles.add(p.style.name)
            info = inspect_paragraph(p)
            # Check section break in paragraph
            pPr = child.find(qn("w:pPr"))
            has_sectPr = pPr is not None and pPr.find(qn("w:sectPr")) is not None
            has_page_break = any(
                el.get(qn("w:type")) == "page" for el in child.findall(".//" + qn("w:br"))
            )
            info["body_type"] = "paragraph"
            info["p_index"] = p_idx
            info["has_sectPr"] = has_sectPr
            info["has_page_break"] = has_page_break
            body_items.append(info)
            p_idx += 1
        elif child.tag == qn("w:tbl"):
            tbl = Table(child, doc)
            if tbl.style:
                used_styles.add(tbl.style.name)
            rows = []
            for row in tbl.rows:
                rows.append([c.text.strip().replace("\n", " / ") for c in row.cells])
            # Capture table borders XML snippet
            tblBorders = child.find(qn("w:tblPr") + "/" + qn("w:tblBorders"))
            borders_info = {}
            if tblBorders is not None:
                for b in tblBorders:
                    bname = b.tag.split("}")[-1]
                    borders_info[bname] = dict(b.attrib)
            body_items.append(
                {
                    "body_type": "table",
                    "t_index": t_idx,
                    "style": tbl.style.name if tbl.style else None,
                    "rows_count": len(tbl.rows),
                    "cols_count": len(tbl.columns),
                    "borders": borders_info,
                    "rows": rows,
                }
            )
            t_idx += 1

    styles_info = {}
    for st in doc.styles:
        if st.name in used_styles or st.name.startswith(("Normal", "Heading", "Заголовок", "Обычный", "List", "TOC")):
            sdata: dict[str, Any] = {
                "type": str(st.type),
                "builtin": st.builtin,
                "base_style": st.base_style.name if st.base_style else None,
            }
            if hasattr(st, "font") and st.font is not None:
                sdata["font"] = {
                    "name": st.font.name,
                    "size_pt": pt_val(st.font.size),
                    "bold": st.font.bold,
                    "italic": st.font.italic,
                    "all_caps": st.font.all_caps,
                }
            if hasattr(st, "paragraph_format") and st.paragraph_format is not None:
                pf = st.paragraph_format
                sdata["paragraph_format"] = {
                    "alignment": str(pf.alignment) if pf.alignment is not None else None,
                    "first_line_indent_mm": emu_to_mm(pf.first_line_indent),
                    "left_indent_mm": emu_to_mm(pf.left_indent),
                    "space_before_pt": pt_val(pf.space_before),
                    "space_after_pt": pt_val(pf.space_after),
                    "line_spacing": pf.line_spacing if isinstance(pf.line_spacing, (int, float)) else pt_val(pf.line_spacing),
                    "keep_with_next": pf.keep_with_next,
                }
            styles_info[st.name] = sdata

    report = {
        "template": TEMPLATE_PATH.relative_to(ROOT).as_posix(),
        "media": media,
        "sections_count": len(sections_info),
        "sections": sections_info,
        "used_styles": sorted(used_styles),
        "styles": styles_info,
        "body_summary": {
            "total_paragraphs": p_idx,
            "total_tables": t_idx,
        },
        "body": body_items,
    }

    OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Template: {TEMPLATE_PATH.name}")
    print(f"Media files: {media}")
    print(f"Sections: {len(sections_info)} | Paragraphs: {p_idx} | Tables: {t_idx}")
    print(f"Used styles: {sorted(used_styles)}")
    print("\n--- SECTIONS ---")
    for s in sections_info:
        print(
            f"Section {s['index']}: {s['page_width_mm']}x{s['page_height_mm']}mm, "
            f"margins L={s['left_margin_mm']} R={s['right_margin_mm']} T={s['top_margin_mm']} B={s['bottom_margin_mm']}, "
            f"diff_first={s['different_first_page']}, pgNum={s['pgNumType']}"
        )
        if s["header"]["paragraphs"]:
            print("  Header:", [p["text"] for p in s["header"]["paragraphs"]])
        if s["footer"]["paragraphs"]:
            print("  Footer:", [(p["text"], p["field_instrs"]) for p in s["footer"]["paragraphs"]])
        if s["first_page_header"]["paragraphs"]:
            print("  FirstPageHeader:", [p["text"] for p in s["first_page_header"]["paragraphs"]])
        if s["first_page_footer"]["paragraphs"]:
            print("  FirstPageFooter:", [(p["text"], p["field_instrs"]) for p in s["first_page_footer"]["paragraphs"]])

    print("\n--- BODY OUTLINE (non-empty / structural) ---")
    for item in body_items:
        if item["body_type"] == "paragraph":
            if item["text"].strip() or item["has_drawing"] or item["has_sectPr"] or item["has_page_break"]:
                flags = []
                if item["has_drawing"]:
                    flags.append("DRAWING")
                if item["has_sectPr"]:
                    flags.append("SECT_BREAK")
                if item["has_page_break"]:
                    flags.append("PAGE_BREAK")
                fstr = f" [{' '.join(flags)}]" if flags else ""
                preview = item["text"].strip()[:100]
                print(f"P{item['p_index']:03d} ({item['style']}){fstr}: {preview}")
        else:
            print(f"T{item['t_index']:02d} ({item['rows_count']}x{item['cols_count']}): {item['rows'][:2]}")

    print(f"\nFull inspection JSON written to {OUT_JSON.relative_to(ROOT).as_posix()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
