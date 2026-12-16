#!/usr/bin/env python3
"""Build dist/coursework_final.docx from 03_draft/*.md on top of
04_templates/base_template.docx (copied from 00_raw/templates/Шаблон курсовой работы.docx),
preserving the RST logo and Rosstandart title header while strictly enforcing
01_context/style_rules.json and ГОСТ Р 1.5-2012.
"""

from __future__ import annotations

import copy
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any

import docx
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
RAW_TEMPLATE = ROOT / "00_raw" / "templates" / "Шаблон курсовой работы.docx"
BASE_TEMPLATE = ROOT / "04_templates" / "base_template.docx"
STYLE_RULES_PATH = ROOT / "01_context" / "style_rules.json"
DRAFT_DIR = ROOT / "03_draft"
OUT_DOCX = ROOT / "dist" / "coursework_final.docx"

FONT_NAME = "Times New Roman"


def add_nbsp(text: str) -> str:
    """Insert non-breaking spaces in standard Russian typography positions."""
    # Between ГОСТ and Р / number
    text = re.sub(r"\bГОСТ Р (\d)", "ГОСТ\u00A0Р\u00A0\\1", text)
    text = re.sub(r"\bГОСТ (\d)", "ГОСТ\u00A0\\1", text)
    # Between number and unit/word like пт, мм, г., №
    text = re.sub(r"(\d)\s+(пт|мм|см|г\.|рабочих)", "\\1\u00A0\\2", text)
    text = re.sub(r"\b(таблице|приложении|раздел|разделе|подраздел|подразделе|пункта|пункте|форма|форме|п\.)\s+([А-ЯA-Z0-9])", "\\1\u00A0\\2", text)
    # Between initials: А. С. -> А.\u00A0С.
    text = re.sub(r"\b([А-ЯЁ]\.)\s+([А-ЯЁ]\.)", "\\1\u00A0\\2", text)
    # Keep short prepositions/conjunctions? Light touch: keep before № and en-dash
    text = text.replace(" – ", "\u00A0– ")
    return text


def set_run_font(
    run: Any,
    size_pt: float = 14.0,
    bold: bool | None = None,
    italic: bool | None = None,
    font_name: str = FONT_NAME,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), font_name)


def set_para_no_hyphen(paragraph: Any) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    el = OxmlElement("w:suppressAutoHyphens")
    pPr.append(el)


def set_para_borders(paragraph: Any, top: bool = False, bottom: bool = False, sz: str = "6") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    if top:
        b = OxmlElement("w:top")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "4")
        b.set(qn("w:color"), "000000")
        pBdr.append(b)
    if bottom:
        b = OxmlElement("w:bottom")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), sz)
        b.set(qn("w:space"), "4")
        b.set(qn("w:color"), "000000")
        pBdr.append(b)
    pPr.append(pBdr)


def set_cell_margins(cell: Any, top: int = 60, bottom: int = 60, left: int = 100, right: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table: Any, style: str = "gost_data") -> None:
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    if style == "none":
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    elif style == "box":
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    else:  # gost_data
        xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            "</w:tblBorders>"
        )
    tblPr.append(parse_xml(xml))


def set_cell_bottom_double(cell: Any) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    old = tcBorders.find(qn("w:bottom"))
    if old is not None:
        tcBorders.remove(old)
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "double")
    b.set(qn("w:sz"), "6")
    b.set(qn("w:space"), "0")
    b.set(qn("w:color"), "000000")
    tcBorders.append(b)


def add_inline_formatted_runs(
    paragraph: Any,
    text: str,
    size_pt: float = 14.0,
    base_bold: bool = False,
    base_italic: bool = False,
) -> None:
    """Parse minimal inline markdown (**bold**, *italic*) into runs."""
    text = add_nbsp(text)
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos : m.start()])
            set_run_font(r, size_pt=size_pt, bold=base_bold, italic=base_italic)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            set_run_font(r, size_pt=size_pt, bold=True, italic=base_italic)
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, size_pt=size_pt, bold=base_bold, italic=True)
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(r, size_pt=size_pt, bold=base_bold, italic=base_italic)


def add_page_number_field(paragraph: Any, size_pt: float = 12.0) -> None:
    run1 = paragraph.add_run()
    set_run_font(run1, size_pt=size_pt)
    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    run1._r.append(fldBegin)

    run2 = paragraph.add_run()
    set_run_font(run2, size_pt=size_pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run2._r.append(instr)

    run3 = paragraph.add_run()
    set_run_font(run3, size_pt=size_pt)
    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")
    run3._r.append(fldSep)

    run4 = paragraph.add_run()
    set_run_font(run4, size_pt=size_pt)
    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")
    run4._r.append(fldEnd)


def clear_hf(hf: Any) -> None:
    hf.is_linked_to_previous = False
    for p in list(hf.paragraphs):
        p._element.getparent().remove(p._element)
    for t in list(hf.tables):
        t._element.getparent().remove(t._element)
    # Word requires at least one paragraph in header/footer
    p = hf.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)


def configure_section_margins(sec: Any, rules: dict[str, Any]) -> None:
    ps = rules["page_setup"]
    mg = ps["margins_mm"]
    sec.page_width = Mm(ps["width_mm"])
    sec.page_height = Mm(ps["height_mm"])
    sec.left_margin = Mm(mg["left"])
    sec.right_margin = Mm(mg["right"])
    sec.top_margin = Mm(mg["top"])
    sec.bottom_margin = Mm(mg["bottom"])
    sec.header_distance = Mm(ps["header_distance_mm"])
    sec.footer_distance = Mm(ps["footer_distance_mm"])


def set_section_page_num(sec: Any, fmt: str | None, start: int | None) -> None:
    sectPr = sec._sectPr
    old = sectPr.find(qn("w:pgNumType"))
    if old is not None:
        sectPr.remove(old)
    if fmt is not None or start is not None:
        el = OxmlElement("w:pgNumType")
        if fmt is not None:
            el.set(qn("w:fmt"), fmt)
        if start is not None:
            el.set(qn("w:start"), str(start))
        sectPr.append(el)


def populate_draft_header(hdr: Any) -> None:
    clear_hf(hdr)
    p1 = hdr.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.0
    r1 = p1.add_run("ГОСТ\u00A0Р")
    set_run_font(r1, size_pt=12.0, bold=True, italic=False)

    p2 = hdr.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.0
    r2 = p2.add_run("(проект, первая редакция)")
    set_run_font(r2, size_pt=12.0, bold=False, italic=True)


def populate_page_footer(ftr: Any, prefix_italic: str | None = None) -> None:
    clear_hf(ftr)
    if prefix_italic:
        p0 = ftr.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(2)
        p0.paragraph_format.line_spacing = 1.0
        r0 = p0.add_run(prefix_italic)
        set_run_font(r0, size_pt=12.0, bold=False, italic=True)
        p_num = ftr.add_paragraph()
    else:
        p_num = ftr.paragraphs[0]
    p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_num.paragraph_format.space_before = Pt(0)
    p_num.paragraph_format.space_after = Pt(0)
    p_num.paragraph_format.line_spacing = 1.0
    add_page_number_field(p_num, size_pt=12.0)


def normalize_preserved_title_table(tbl_elem: Any) -> None:
    """Normalize fonts inside preserved template Table 0 to Times New Roman and set draft subtitle."""
    # Update all existing runs to Times New Roman
    for r in tbl_elem.findall(".//" + qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r.insert(0, rPr)
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rFonts.set(qn(f"w:{attr}"), FONT_NAME)

    # Locate Row 1, Cell 2 (containing 'ГОСТ Р') and set clean 'ГОСТ Р' + '(проект, первая редакция)'
    rows = tbl_elem.findall(qn("w:tr"))
    if len(rows) >= 2:
        tcs = rows[1].findall(qn("w:tc"))
        if len(tcs) >= 3:
            target_tc = tcs[2]
            for p in list(target_tc.findall(qn("w:p"))):
                target_tc.remove(p)
            # Paragraph 1: ГОСТ Р
            p1 = parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>'
                '<w:r><w:rPr>'
                f'<w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
                '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/>'
                '</w:rPr><w:t>ГОСТ\u00A0Р</w:t></w:r>'
                "</w:p>"
            )
            # Paragraph 2: (проект, первая редакция)
            p2 = parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>'
                '<w:r><w:rPr>'
                f'<w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
                '<w:i/><w:sz w:val="20"/><w:szCs w:val="20"/>'
                '</w:rPr><w:t>(проект, первая редакция)</w:t></w:r>'
                "</w:p>"
            )
            target_tc.append(p1)
            target_tc.append(p2)


def add_body_para(
    doc: Any,
    text: str,
    size_pt: float = 14.0,
    line_spacing: float = 1.5,
    indent_cm: float = 1.25,
    align: Any = WD_ALIGN_PARAGRAPH.JUSTIFY,
    bold: bool = False,
    italic: bool = False,
    space_before: float = 0.0,
    space_after: float = 0.0,
    keep_with_next: bool = False,
    no_hyphen: bool = False,
) -> Any:
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(indent_cm) if indent_cm else Cm(0)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.keep_with_next = keep_with_next
    if no_hyphen:
        set_para_no_hyphen(p)
    if text:
        add_inline_formatted_runs(p, text, size_pt=size_pt, base_bold=bold, base_italic=italic)
    return p


def add_gost_table(doc: Any, md_rows: list[list[str]], size_pt: float = 12.0) -> None:
    if not md_rows:
        return
    num_cols = max(len(r) for r in md_rows)
    tbl = doc.add_table(rows=len(md_rows), cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl, style="gost_data")

    for r_idx, row_vals in enumerate(md_rows):
        row = tbl.rows[r_idx]
        # Repeat header row on page breaks
        if r_idx == 0:
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:tblHeader"))
        # Prevent row split across pages
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))

        for c_idx in range(num_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            add_inline_formatted_runs(p, val, size_pt=size_pt, base_bold=(r_idx == 0))
            if r_idx == 0:
                set_cell_bottom_double(cell)


def add_framed_term_box(doc: Any, box_lines: list[str]) -> None:
    """Render repeated standardized term article inside thin single-line box (МУ стр. 33)."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, style="box")
    cell = tbl.rows[0].cells[0]
    set_cell_margins(cell, top=80, bottom=80, left=140, right=140)
    first = True
    for line in box_lines:
        s = line.strip()
        if not s:
            continue
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        is_ref = s.startswith("[") and s.endswith("]")
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_ref else WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15
        add_inline_formatted_runs(p, s, size_pt=12.0)
    # Small spacer after box
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = 1.0


def add_appendix_form_box(doc: Any, raw_lines: list[str]) -> None:
    """Render a framed GOST form (Форма А.1 / А.2 / А.3) inside a 1x1 thin-bordered table."""
    outer = doc.add_table(rows=1, cols=1)
    outer.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(outer, style="box")
    trPr = outer.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    cell = outer.rows[0].cells[0]
    set_cell_margins(cell, top=120, bottom=120, left=160, right=160)

    first_para_used = False

    def new_cell_p() -> Any:
        nonlocal first_para_used
        if not first_para_used:
            first_para_used = True
            return cell.paragraphs[0]
        return cell.add_paragraph()

    i = 0
    while i < len(raw_lines):
        line = raw_lines[i].strip()
        if not line:
            i += 1
            continue

        # 2-column approval block (| СОГЛАСОВАНО... | УТВЕРЖДАЮ... |)
        if line.startswith("|") and line.endswith("|"):
            cells_raw = [c.strip() for c in line.strip("|").split("|")]
            # Skip markdown separator line if next
            if i + 1 < len(raw_lines) and re.match(r"^\|\s*-+\s*\|", raw_lines[i + 1].strip()):
                i += 2
            else:
                i += 1
            # Put approval block in nested borderless 1x2 table
            if not first_para_used:
                # remove empty initial space later; Word needs a paragraph after table anyway
                p0 = cell.paragraphs[0]
                p0.paragraph_format.space_before = Pt(0)
                p0.paragraph_format.space_after = Pt(0)
                p0.paragraph_format.line_spacing = 1.0
                first_para_used = True
            inner = cell.add_table(rows=1, cols=len(cells_raw))
            inner.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_borders(inner, style="none")
            for c_idx, c_html in enumerate(cells_raw):
                ic = inner.rows[0].cells[c_idx]
                set_cell_margins(ic, top=20, bottom=60, left=40, right=40)
                sub_lines = c_html.split("<br>")
                for s_idx, sl in enumerate(sub_lines):
                    ip = ic.paragraphs[0] if s_idx == 0 else ic.add_paragraph()
                    ip.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    ip.paragraph_format.first_line_indent = Cm(0)
                    ip.paragraph_format.space_before = Pt(0)
                    ip.paragraph_format.space_after = Pt(2)
                    ip.paragraph_format.line_spacing = 1.0
                    is_sub = sl.strip().startswith("*(") and sl.strip().endswith(")*")
                    is_bold_hdr = sl.strip() in ("СОГЛАСОВАНО", "УТВЕРЖДАЮ")
                    sz = 9.5 if is_sub else 11.0
                    add_inline_formatted_runs(ip, sl.strip(), size_pt=sz, base_bold=is_bold_hdr)
            # Spacer after approval header
            sp = new_cell_p()
            sp.paragraph_format.space_before = Pt(8)
            sp.paragraph_format.space_after = Pt(0)
            continue

        # Directive comments inside form box
        m_dir = re.match(r"^<!--\s*(form_[a-z_]+):\s*(.*?)\s*-->$", line)
        if m_dir:
            kind, val = m_dir.group(1), m_dir.group(2)
            p = new_cell_p()
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.05
            if kind == "form_center_bold":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(2)
                add_inline_formatted_runs(p, val, size_pt=12.0, base_bold=True)
            elif kind == "form_center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(1)
                add_inline_formatted_runs(p, val, size_pt=11.0)
            elif kind == "form_sub":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(4)
                add_inline_formatted_runs(p, val, size_pt=9.5, base_italic=True)
            elif kind == "form_left_bold":
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(2)
                add_inline_formatted_runs(p, val, size_pt=11.0, base_bold=True)
            elif kind == "form_left":
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(1)
                add_inline_formatted_runs(p, val, size_pt=11.0)
            elif kind == "form_footnote":
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(1)
                add_inline_formatted_runs(p, val, size_pt=9.5)
            i += 1
            continue

        i += 1

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sp.paragraph_format.line_spacing = 1.0


def render_markdown_body(
    doc: Any,
    text: str,
    small_mode: bool = False,
    coursework_mode: bool = False,
) -> None:
    lines = text.splitlines()
    i = 0
    in_toc = False
    in_box = False
    box_buf: list[str] = []

    base_size = 12.0 if small_mode else 14.0
    base_ls = 1.15 if small_mode else 1.5

    while i < len(lines):
        raw_line = lines[i]
        stripped = raw_line.strip()

        # Directive handling
        if stripped == "<!-- page_break -->":
            doc.add_page_break()
            i += 1
            continue
        if stripped == "<!-- toc_block_start -->":
            in_toc = True
            i += 1
            continue
        if stripped == "<!-- toc_block_end -->":
            in_toc = False
            i += 1
            continue
        if stripped == "<!-- box_start -->":
            in_box = True
            box_buf = []
            i += 1
            continue
        if stripped == "<!-- box_end -->":
            in_box = False
            add_framed_term_box(doc, box_buf)
            box_buf = []
            i += 1
            continue
        if in_box:
            box_buf.append(raw_line)
            i += 1
            continue

        if stripped == "<!-- form_box_start -->":
            form_lines: list[str] = []
            i += 1
            while i < len(lines) and lines[i].strip() != "<!-- form_box_end -->":
                form_lines.append(lines[i])
                i += 1
            add_appendix_form_box(doc, form_lines)
            i += 1
            continue

        # Appendix header directives
        if stripped.startswith("<!-- appendix_label:"):
            label = re.match(r"^<!--\s*appendix_label:\s*(.*?)\s*-->$", stripped).group(1)
            add_body_para(
                doc, label, size_pt=14.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=2, keep_with_next=True,
            )
            i += 1
            continue
        if stripped.startswith("<!-- appendix_status:"):
            status = re.match(r"^<!--\s*appendix_status:\s*(.*?)\s*-->$", stripped).group(1)
            add_body_para(
                doc, status, size_pt=14.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.CENTER, bold=False, space_before=0, space_after=4, keep_with_next=True,
            )
            i += 1
            continue
        if stripped.startswith("<!-- appendix_title:"):
            atitle = re.match(r"^<!--\s*appendix_title:\s*(.*?)\s*-->$", stripped).group(1)
            add_body_para(
                doc, atitle, size_pt=14.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=10, keep_with_next=True,
                no_hyphen=True,
            )
            i += 1
            continue

        # Bibliographic data block on last page (no signature block!)
        if stripped == "<!-- biblio_data_start -->":
            udc = ""
            oks = ""
            kw = ""
            i += 1
            while i < len(lines) and lines[i].strip() != "<!-- biblio_data_end -->":
                s = lines[i].strip()
                if s.startswith("<!-- udc:"):
                    udc = re.match(r"^<!--\s*udc:\s*(.*?)\s*-->$", s).group(1)
                elif s.startswith("<!-- oks:"):
                    oks = re.match(r"^<!--\s*oks:\s*(.*?)\s*-->$", s).group(1)
                elif s.startswith("<!-- keywords:"):
                    kw = re.match(r"^<!--\s*keywords:\s*(.*?)\s*-->$", s).group(1)
                i += 1
            # Render top border, UDC/OKS row, keywords, bottom border
            p_top = add_body_para(doc, "", size_pt=12.0, line_spacing=1.0, indent_cm=0, space_before=12, space_after=4)
            set_para_borders(p_top, bottom=True, sz="6")

            t_codes = doc.add_table(rows=1, cols=2)
            t_codes.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_borders(t_codes, style="none")
            c0, c1 = t_codes.rows[0].cells[0], t_codes.rows[0].cells[1]
            set_cell_margins(c0, top=40, bottom=40, left=0, right=40)
            set_cell_margins(c1, top=40, bottom=40, left=40, right=0)
            p_c0 = c0.paragraphs[0]
            p_c0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_inline_formatted_runs(p_c0, udc, size_pt=12.0)
            p_c1 = c1.paragraphs[0]
            p_c1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            add_inline_formatted_runs(p_c1, oks, size_pt=12.0)

            p_kw = add_body_para(
                doc, kw, size_pt=12.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=6, space_after=6,
            )
            set_para_borders(p_kw, bottom=True, sz="6")
            i += 1
            continue

        # Skip other HTML comments (src traces, section markers, metadata already handled)
        if stripped.startswith("<!--") and stripped.endswith("-->"):
            i += 1
            continue

        if not stripped:
            i += 1
            continue

        # TOC block lines (no page numbers!)
        if in_toc:
            is_sub = raw_line.startswith("  ")
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.left_indent = Cm(0.6 if is_sub else 0.0)
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            add_inline_formatted_runs(p, stripped, size_pt=14.0)
            i += 1
            continue

        # Markdown table
        if stripped.startswith("|") and stripped.endswith("|"):
            tbl_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                rline = lines[i].strip()
                # Skip separator row |---|---|
                if re.match(r"^\|[\s\-:|]+\|$", rline):
                    i += 1
                    continue
                cells = [c.strip() for c in rline.strip("|").split("|")]
                tbl_rows.append(cells)
                i += 1
            add_gost_table(doc, tbl_rows, size_pt=12.0)
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(4)
            sp.paragraph_format.line_spacing = 1.0
            continue

        # Headings
        if stripped.startswith("# "):
            title = stripped[2:].strip()
            add_body_para(
                doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=(12 if coursework_mode and title != "Введение" and title != "Заключение" else 0),
                space_after=12, keep_with_next=True, no_hyphen=True,
            )
            i += 1
            continue
        if stripped.startswith("## "):
            title = stripped[3:].strip()
            add_body_para(
                doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.LEFT, bold=True, space_before=14, space_after=6,
                keep_with_next=True, no_hyphen=True,
            )
            i += 1
            continue
        if stripped.startswith("### "):
            title = stripped[4:].strip()
            add_body_para(
                doc, title, size_pt=(12.0 if small_mode else 14.0), line_spacing=1.15,
                indent_cm=(0 if small_mode else 1.25),
                align=(WD_ALIGN_PARAGRAPH.CENTER if small_mode else WD_ALIGN_PARAGRAPH.LEFT),
                bold=True, space_before=10, space_after=4,
                keep_with_next=True, no_hyphen=True,
            )
            i += 1
            continue

        # Table caption
        if stripped.startswith("Т а б л и ц а "):
            add_body_para(
                doc, stripped, size_pt=12.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.LEFT, bold=False, space_before=8, space_after=4,
                keep_with_next=True,
            )
            i += 1
            continue

        # Note (Примечание)
        if stripped.startswith("П р и м е ч а н и е"):
            add_body_para(
                doc, stripped, size_pt=12.0, line_spacing=1.15, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=4, space_after=4,
            )
            i += 1
            continue

        # Classic GOST bullet item (- ...)
        if stripped.startswith("- "):
            item_txt = "–\u00A0" + stripped[2:].strip()
            add_body_para(
                doc, item_txt, size_pt=base_size, line_spacing=base_ls, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=0,
            )
            i += 1
            continue

        # Regular paragraph
        add_body_para(
            doc, stripped, size_pt=base_size, line_spacing=base_ls, indent_cm=1.25,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=0,
        )
        i += 1


def scrub_app_xml_metadata(docx_path: Path) -> None:
    """Ensure docProps/app.xml and docProps/core.xml contain zero python-docx references."""
    tmp_path = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/app.xml":
                xml_str = data.decode("utf-8", errors="ignore")
                xml_str = re.sub(
                    r"<Application>.*?</Application>",
                    "<Application>Microsoft Office Word</Application>",
                    xml_str,
                    flags=re.DOTALL,
                )
                xml_str = re.sub(
                    r"<Company>.*?</Company>",
                    "<Company>РТУ МИРЭА</Company>",
                    xml_str,
                    flags=re.DOTALL,
                )
                xml_str = xml_str.replace("python-docx", "Microsoft Office Word")
                data = xml_str.encode("utf-8")
            elif item.filename == "docProps/core.xml":
                xml_str = data.decode("utf-8", errors="ignore")
                xml_str = xml_str.replace("python-docx", "")
                data = xml_str.encode("utf-8")
            zout.writestr(item, data)
    tmp_path.replace(docx_path)


def main() -> int:
    rules = json.loads(STYLE_RULES_PATH.read_text(encoding="utf-8"))

    # Step 1: Prepare 04_templates/base_template.docx from read-only raw template
    BASE_TEMPLATE.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(RAW_TEMPLATE, BASE_TEMPLATE)

    doc = docx.Document(str(BASE_TEMPLATE))

    # Preserve original Table 0 (Rosstandart header + RST logo image relationship)
    if not doc.tables:
        raise RuntimeError("Template does not contain Table 0 with RST logo.")
    title_tbl_xml = copy.deepcopy(doc.tables[0]._tbl)
    normalize_preserved_title_table(title_tbl_xml)

    # Clear body elements while retaining final sectPr
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)

    # Normalize Normal style to Times New Roman 14pt
    normal_style = doc.styles["Normal"]
    normal_style.font.name = FONT_NAME
    normal_style.font.size = Pt(14)
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(0)
    normal_style.paragraph_format.line_spacing = 1.5
    rPr = normal_style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), FONT_NAME)

    # =========================================================================
    # SECTION 0: Coursework Introduction (00_cw_intro.md) - no GOST header
    # =========================================================================
    sec0 = doc.sections[0]
    configure_section_margins(sec0, rules)
    sec0.different_first_page_header_footer = False
    clear_hf(sec0.header)
    clear_hf(sec0.footer)
    set_section_page_num(sec0, None, None)

    cw_intro_md = (DRAFT_DIR / "00_cw_intro.md").read_text(encoding="utf-8")
    render_markdown_body(doc, cw_intro_md, small_mode=False, coursework_mode=True)

    # =========================================================================
    # SECTION 1: Standard Title Page (no header, no page number, RST logo)
    # =========================================================================
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec1, rules)
    sec1.different_first_page_header_footer = False
    clear_hf(sec1.header)
    clear_hf(sec1.footer)
    set_section_page_num(sec1, None, None)

    # Insert preserved Rosstandart + RST logo table before Section 1's sectPr
    # Note: in python-docx, doc.element.body.append appends after last element, before body sectPr
    sectPr_end = body.find(qn("w:sectPr"))
    sectPr_end.addprevious(title_tbl_xml)

    # Title page vertical layout
    for _ in range(5):
        add_body_para(doc, "", size_pt=14.0, line_spacing=1.5, indent_cm=0)

    add_body_para(
        doc, "ТЕХНИЧЕСКОЕ ЗАДАНИЕ", size_pt=18.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=8, no_hyphen=True,
    )
    add_body_para(
        doc, "Требования к содержанию и оформлению", size_pt=14.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=0, no_hyphen=True,
    )

    for _ in range(9):
        add_body_para(doc, "", size_pt=14.0, line_spacing=1.5, indent_cm=0)

    add_body_para(
        doc, "Настоящий проект стандарта не подлежит применению до его утверждения",
        size_pt=12.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.RIGHT, bold=False, italic=True,
    )

    # =========================================================================
    # SECTION 2: Standard Frontmatter (Предисловие, Содержание, Введение)
    # Roman numbering starting at II + GOST Р / (проект, первая редакция) header
    # =========================================================================
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec2, rules)
    sec2.different_first_page_header_footer = False
    populate_draft_header(sec2.header)
    populate_page_footer(sec2.footer)
    set_section_page_num(sec2, fmt="upperRoman", start=2)

    front_md = (DRAFT_DIR / "01_std_frontmatter.md").read_text(encoding="utf-8")
    # Start rendering from "# Предисловие"
    idx_pred = front_md.find("# Предисловие")
    render_markdown_body(doc, front_md[idx_pred:], small_mode=False)

    # =========================================================================
    # SECTION 3: Standard Body (Page 1..N, Arabic starting at 1)
    # First page footer carries italic "Проект, первая редакция" above page 1
    # =========================================================================
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec3, rules)
    sec3.different_first_page_header_footer = True
    populate_draft_header(sec3.first_page_header)
    populate_draft_header(sec3.header)
    populate_page_footer(sec3.first_page_footer, prefix_italic="Проект, первая редакция")
    populate_page_footer(sec3.footer)
    set_section_page_num(sec3, fmt="decimal", start=1)

    # First page banner (Appendix В ГОСТ Р 1.5-2012)
    p_status = add_body_para(
        doc,
        "Н А Ц И О Н А Л Ь Н Ы Й   С Т А Н Д А Р Т   Р О С С И Й С К О Й   Ф Е Д Е Р А Ц И И",
        size_pt=11.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=10,
    )
    set_para_borders(p_status, top=True, bottom=True, sz="6")

    add_body_para(
        doc, "ТЕХНИЧЕСКОЕ ЗАДАНИЕ", size_pt=16.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=6, space_after=4, no_hyphen=True,
    )
    add_body_para(
        doc, "Требования к содержанию и оформлению", size_pt=14.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=6, no_hyphen=True,
    )
    p_en = add_body_para(
        doc, "Technical assignment. Requirements to contents and form of presentation",
        size_pt=12.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=False, space_before=0, space_after=8,
    )
    set_para_borders(p_en, bottom=True, sz="6")

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_date.paragraph_format.first_line_indent = Cm(0)
    p_date.paragraph_format.space_before = Pt(4)
    p_date.paragraph_format.space_after = Pt(12)
    p_date.paragraph_format.line_spacing = 1.15
    r_d1 = p_date.add_run("Дата введения")
    set_run_font(r_d1, size_pt=14.0, bold=True)
    r_d2 = p_date.add_run(" –     –   –  ")
    set_run_font(r_d2, size_pt=14.0, bold=False)

    # Render Sections 1-8
    for fname in (
        "02_std_scope_refs_terms.md",
        "03_std_main_general.md",
        "03_std_main_content.md",
        "03_std_main_formatting.md",
        "03_std_main_lifecycle.md",
    ):
        md = (DRAFT_DIR / fname).read_text(encoding="utf-8")
        render_markdown_body(doc, md, small_mode=False)

    # Render Appendix A (12 pt per ГОСТ Р 1.5-2012 п. 5.2)
    app_md = (DRAFT_DIR / "04_std_appendices.md").read_text(encoding="utf-8")
    render_markdown_body(doc, app_md, small_mode=True)

    # Render Bibliography and Bibliographic data (no signature block!)
    bib_md = (DRAFT_DIR / "05_std_biblio_data.md").read_text(encoding="utf-8")
    render_markdown_body(doc, bib_md, small_mode=True)

    # =========================================================================
    # SECTION 4: Coursework Conclusion & References (no GOST header)
    # =========================================================================
    sec4 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec4, rules)
    sec4.different_first_page_header_footer = False
    clear_hf(sec4.header)
    clear_hf(sec4.footer)
    clear_hf(sec4.first_page_header)
    clear_hf(sec4.first_page_footer)
    set_section_page_num(sec4, None, None)

    cw_outro_md = (DRAFT_DIR / "06_cw_outro.md").read_text(encoding="utf-8")
    render_markdown_body(doc, cw_outro_md, small_mode=False, coursework_mode=True)

    # =========================================================================
    # Set Word Core Properties (Author = Таланов А. С., no python-docx traces)
    # =========================================================================
    cp_cfg = rules["meta"]["core_properties"]
    cp = doc.core_properties
    cp.author = cp_cfg["author"]
    cp.last_modified_by = cp_cfg["last_modified_by"]
    cp.comments = cp_cfg["comments"]
    cp.title = cp_cfg["title"]
    cp.subject = cp_cfg["subject"]
    cp.keywords = "техническое задание, национальный стандарт, ГОСТ Р"

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    scrub_app_xml_metadata(OUT_DOCX)

    print(f"Built {OUT_DOCX.relative_to(ROOT).as_posix()} successfully.")
    print(f"Sections: {len(doc.sections)} | Paragraphs: {len(doc.paragraphs)} | Tables: {len(doc.tables)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
