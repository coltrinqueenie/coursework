#!/usr/bin/env python3
"""Build dist/coursework_final.docx from 03_draft/*.md on top of
04_templates/base_template.docx (copied from 00_raw/templates/Шаблон курсовой работы.docx).

Key OOXML features:
- Native Word character spacing (<w:spacing w:val="..."/>) on whole words
  ('Примечание', 'Примечания', 'Таблица', 'НАЦИОНАЛЬНЫЙ СТАНДАРТ РОССИЙСКОЙ ФЕДЕРАЦИИ')
  without artificial spaces inside words.
- True Word TOC field (TOC \\o "1-2" \\n 1-2 \\h \\z \\u) pre-populated with hyperlinked
  cached entries + <w:updateFields w:val="true"/> in word/settings.xml.
- Built-in Heading 1 / Heading 2 styles used exclusively for standard sections, subsections,
  Appendix A, and Bibliography; separate non-outline styles for coursework headings.
- Table-based Appendix A forms (Форма А.1, А.2, А.3) with bottom cell borders instead of '____'.
- Strict 5-section architecture isolating headers/footers and Roman/Arabic page numbering.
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
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor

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
    text = re.sub(r"\bГОСТ Р (\d)", "ГОСТ\u00A0Р\u00A0\\1", text)
    text = re.sub(r"\bГОСТ (\d)", "ГОСТ\u00A0\\1", text)
    text = re.sub(r"(\d)\s+(пт|мм|см|г\.|рабочих)", "\\1\u00A0\\2", text)
    text = re.sub(
        r"\b(таблице|приложении|раздел|разделе|подраздел|подразделе|пункта|пункте|форма|форме|п\.)\s+([А-ЯA-Z0-9])",
        "\\1\u00A0\\2",
        text,
    )
    text = re.sub(r"\b([А-ЯЁ]\.)\s+([А-ЯЁ]\.)", "\\1\u00A0\\2", text)
    text = text.replace(" – ", "\u00A0– ")
    return text


def set_run_font(
    run: Any,
    size_pt: float = 14.0,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    char_spacing_twips: int | None = None,
    font_name: str = FONT_NAME,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if underline is not None:
        run.underline = underline
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), font_name)
    if char_spacing_twips is not None:
        old_sp = rPr.find(qn("w:spacing"))
        if old_sp is not None:
            rPr.remove(old_sp)
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(char_spacing_twips))
        rPr.append(sp)


def set_style_font(style: Any, size_pt: float, bold: bool = False, italic: bool = False) -> None:
    style.font.name = FONT_NAME
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.italic = italic
    style.font.color.rgb = RGBColor(0, 0, 0)
    rPr = style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rFonts.set(qn(f"w:{attr}"), FONT_NAME)


def set_style_outline_level(style: Any, level: int | None) -> None:
    pPr = style._element.get_or_add_pPr()
    old = pPr.find(qn("w:outlineLvl"))
    if old is not None:
        pPr.remove(old)
    if level is not None:
        el = OxmlElement("w:outlineLvl")
        el.set(qn("w:val"), str(level))
        pPr.append(el)


def init_document_styles(doc: Any) -> dict[str, Any]:
    """Configure Normal, built-in Heading 1/2, TOC 1/2, and dedicated non-outline styles."""
    existing = {s.name: s for s in doc.styles}

    def get_or_create(name: str, builtin: bool = False) -> Any:
        if name in existing:
            return existing[name]
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=builtin)
        existing[name] = st
        return st

    normal = existing["Normal"]
    set_style_font(normal, 14.0, bold=False)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.5

    # Heading 1: Standard sections 1-8, Appendix A, Bibliography (included in Word TOC level 1)
    h1 = get_or_create("Heading 1", builtin=True)
    h1.base_style = normal
    set_style_font(h1, 16.0, bold=True)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.first_line_indent = Cm(1.25)
    h1.paragraph_format.left_indent = Cm(0)
    h1.paragraph_format.space_before = Pt(24)
    h1.paragraph_format.space_after = Pt(12)
    h1.paragraph_format.line_spacing = 1.15
    h1.paragraph_format.keep_with_next = True
    h1._element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))
    set_style_outline_level(h1, 0)

    # Heading 2: Standard subsections X.Y (included in Word TOC level 2)
    h2 = get_or_create("Heading 2", builtin=True)
    h2.base_style = normal
    set_style_font(h2, 14.0, bold=True)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.first_line_indent = Cm(1.25)
    h2.paragraph_format.left_indent = Cm(0)
    h2.paragraph_format.space_before = Pt(18)
    h2.paragraph_format.space_after = Pt(8)
    h2.paragraph_format.line_spacing = 1.15
    h2.paragraph_format.keep_with_next = True
    h2._element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))
    set_style_outline_level(h2, 1)

    # TOC 1 & TOC 2: used by Word when rendering / regenerating TOC
    toc1 = get_or_create("TOC 1", builtin=True)
    toc1.base_style = normal
    set_style_font(toc1, 14.0, bold=False)
    toc1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    toc1.paragraph_format.first_line_indent = Cm(0)
    toc1.paragraph_format.left_indent = Cm(0)
    toc1.paragraph_format.space_before = Pt(2)
    toc1.paragraph_format.space_after = Pt(2)
    toc1.paragraph_format.line_spacing = 1.25
    set_style_outline_level(toc1, None)

    toc2 = get_or_create("TOC 2", builtin=True)
    toc2.base_style = normal
    set_style_font(toc2, 14.0, bold=False)
    toc2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    toc2.paragraph_format.first_line_indent = Cm(0)
    toc2.paragraph_format.left_indent = Cm(0.6)
    toc2.paragraph_format.space_before = Pt(0)
    toc2.paragraph_format.space_after = Pt(2)
    toc2.paragraph_format.line_spacing = 1.25
    set_style_outline_level(toc2, None)

    # Coursework headings (Введение, Заключение, Список использованных источников) - NOT in TOC
    cw_h = get_or_create("CWHeading", builtin=False)
    cw_h.base_style = normal
    set_style_font(cw_h, 16.0, bold=True)
    cw_h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cw_h.paragraph_format.first_line_indent = Cm(0)
    cw_h.paragraph_format.space_before = Pt(0)
    cw_h.paragraph_format.space_after = Pt(12)
    cw_h.paragraph_format.line_spacing = 1.15
    cw_h.paragraph_format.keep_with_next = True
    cw_h._element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))
    set_style_outline_level(cw_h, None)

    # Standard Frontmatter headings (Предисловие, Содержание, Введение стандарта) - NOT in TOC
    sf_h = get_or_create("StdFrontHeading", builtin=False)
    sf_h.base_style = normal
    set_style_font(sf_h, 16.0, bold=True)
    sf_h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sf_h.paragraph_format.first_line_indent = Cm(0)
    sf_h.paragraph_format.space_before = Pt(0)
    sf_h.paragraph_format.space_after = Pt(12)
    sf_h.paragraph_format.line_spacing = 1.15
    sf_h.paragraph_format.keep_with_next = True
    sf_h._element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))
    set_style_outline_level(sf_h, None)

    # Appendix form headings (Форма А.1, Форма А.2, Форма А.3) - NOT in TOC
    af_h = get_or_create("AppendixSubheading", builtin=False)
    af_h.base_style = normal
    set_style_font(af_h, 12.0, bold=True)
    af_h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    af_h.paragraph_format.first_line_indent = Cm(0)
    af_h.paragraph_format.space_before = Pt(12)
    af_h.paragraph_format.space_after = Pt(6)
    af_h.paragraph_format.line_spacing = 1.15
    af_h.paragraph_format.keep_with_next = True
    af_h._element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))
    set_style_outline_level(af_h, None)

    return {
        "Heading 1": h1,
        "Heading 2": h2,
        "TOC 1": toc1,
        "TOC 2": toc2,
        "CWHeading": cw_h,
        "StdFrontHeading": sf_h,
        "AppendixSubheading": af_h,
    }


def set_para_no_hyphen(paragraph: Any) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:suppressAutoHyphens")) is None:
        pPr.append(OxmlElement("w:suppressAutoHyphens"))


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
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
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
    else:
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


def set_cell_bottom_border(cell: Any, val: str = "single", sz: str = "4") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    old = tcBorders.find(qn("w:bottom"))
    if old is not None:
        tcBorders.remove(old)
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), val)
    b.set(qn("w:sz"), sz)
    b.set(qn("w:space"), "0")
    b.set(qn("w:color"), "000000")
    tcBorders.append(b)


def set_cell_width_pct(cell: Any, pct_50ths: int) -> None:
    """Set table cell width in fiftieths of a percent (5000 = 100%)."""
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcW"))
    if old is not None:
        tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(pct_50ths))
    tcW.set(qn("w:type"), "pct")
    tcPr.append(tcW)


def set_table_full_width(table: Any) -> None:
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblW"))
    if old is not None:
        tblPr.remove(old)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    tblPr.append(tblW)


def add_inline_formatted_runs(
    paragraph: Any,
    text: str,
    size_pt: float = 14.0,
    base_bold: bool = False,
    base_italic: bool = False,
    char_spacing_twips: int | None = None,
) -> None:
    text = add_nbsp(text)
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos : m.start()])
            set_run_font(
                r, size_pt=size_pt, bold=base_bold, italic=base_italic,
                char_spacing_twips=char_spacing_twips,
            )
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            set_run_font(
                r, size_pt=size_pt, bold=True, italic=base_italic,
                char_spacing_twips=char_spacing_twips,
            )
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1])
            set_run_font(
                r, size_pt=size_pt, bold=base_bold, italic=True,
                char_spacing_twips=char_spacing_twips,
            )
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        set_run_font(
            r, size_pt=size_pt, bold=base_bold, italic=base_italic,
            char_spacing_twips=char_spacing_twips,
        )


def add_bookmark_to_paragraph(paragraph: Any, bm_id: int, bm_name: str) -> None:
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bm_id))
    bm_start.set(qn("w:name"), bm_name)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bm_id))
    p_el = paragraph._p
    # Insert bookmarkStart right after pPr (or at index 0)
    pPr = p_el.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(bm_start)
    else:
        p_el.insert(0, bm_start)
    p_el.append(bm_end)


def populate_word_toc_field(
    placeholder_para: Any,
    toc_entries: list[tuple[int, str, str]],
    styles: dict[str, Any],
) -> None:
    """Replace placeholder_para with a genuine multi-paragraph Word TOC field:
    TOC \\o "1-2" \\n 1-2 \\h \\z \\u
    pre-populated with hyperlinked cached entries so it displays immediately
    and updates cleanly on open (<w:updateFields w:val="true"/>).
    """
    if not toc_entries:
        return

    parent = placeholder_para._p.getparent()

    def make_toc_hyperlink(anchor: str, text: str) -> Any:
        hl = OxmlElement("w:hyperlink")
        hl.set(qn("w:anchor"), anchor)
        hl.set(qn("w:history"), "1")
        r = OxmlElement("w:r")
        rPr = parse_xml(
            f'<w:rPr {nsdecls("w")}>'
            f'<w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
            '<w:color w:val="000000"/>'
            '<w:sz w:val="28"/><w:szCs w:val="28"/>'
            '<w:u w:val="none"/>'
            "</w:rPr>"
        )
        t = OxmlElement("w:t")
        t.text = add_nbsp(text)
        r.append(rPr)
        r.append(t)
        hl.append(r)
        return hl

    created_paras: list[Any] = []
    for idx, (lvl, title, bm_name) in enumerate(toc_entries):
        if idx == 0:
            p = placeholder_para
        else:
            new_p = OxmlElement("w:p")
            created_paras[-1]._p.addnext(new_p)
            from docx.text.paragraph import Paragraph

            p = Paragraph(new_p, placeholder_para._parent)

        p.style = styles["TOC 1"] if lvl == 1 else styles["TOC 2"]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.0 if lvl == 1 else 0.6)
        p.paragraph_format.space_before = Pt(2 if lvl == 1 else 0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.25

        if idx == 0:
            r_beg = p.add_run()
            set_run_font(r_beg, size_pt=14.0)
            fld_beg = OxmlElement("w:fldChar")
            fld_beg.set(qn("w:fldCharType"), "begin")
            r_beg._r.append(fld_beg)

            r_ins = p.add_run()
            set_run_font(r_ins, size_pt=14.0)
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = ' TOC \\o "1-2" \\n 1-2 \\h \\z \\u '
            r_ins._r.append(instr)

            r_sep = p.add_run()
            set_run_font(r_sep, size_pt=14.0)
            fld_sep = OxmlElement("w:fldChar")
            fld_sep.set(qn("w:fldCharType"), "separate")
            r_sep._r.append(fld_sep)

        p._p.append(make_toc_hyperlink(bm_name, title))

        if idx == len(toc_entries) - 1:
            r_end = p.add_run()
            set_run_font(r_end, size_pt=14.0)
            fld_end = OxmlElement("w:fldChar")
            fld_end.set(qn("w:fldCharType"), "end")
            r_end._r.append(fld_end)

        created_paras.append(p)


def enable_update_fields_on_open(doc: Any) -> None:
    settings_el = doc.settings.element
    old = settings_el.find(qn("w:updateFields"))
    if old is not None:
        settings_el.remove(old)
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings_el.append(upd)


def add_page_number_field(paragraph: Any, size_pt: float = 12.0) -> None:
    for ftype, instr_txt in (("begin", None), (None, " PAGE "), ("separate", None), ("end", None)):
        r = paragraph.add_run()
        set_run_font(r, size_pt=size_pt)
        if ftype is not None:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), ftype)
            r._r.append(fc)
        else:
            ins = OxmlElement("w:instrText")
            ins.set(qn("xml:space"), "preserve")
            ins.text = instr_txt
            r._r.append(ins)


def clear_hf(hf: Any) -> None:
    hf.is_linked_to_previous = False
    for p in list(hf.paragraphs):
        p._element.getparent().remove(p._element)
    for t in list(hf.tables):
        t._element.getparent().remove(t._element)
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


def populate_page_footer(ftr: Any) -> None:
    clear_hf(ftr)
    p_num = ftr.paragraphs[0]
    p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_num.paragraph_format.space_before = Pt(0)
    p_num.paragraph_format.space_after = Pt(0)
    p_num.paragraph_format.line_spacing = 1.0
    add_page_number_field(p_num, size_pt=12.0)


def normalize_preserved_title_table(tbl_elem: Any) -> None:
    """Normalize fonts inside preserved template Table 0 to Times New Roman,
    replace artificial letter spaces in cell (1,1) with native OOXML <w:spacing>,
    and keep ONLY 'ГОСТ Р' in cell (1,2) per ГОСТ Р 1.5-2012 Appendix A.
    """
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

    rows = tbl_elem.findall(qn("w:tr"))
    if len(rows) >= 2:
        tcs = rows[1].findall(qn("w:tc"))
        # Cell 1: whole words with native OOXML spacing (no letter-by-letter spaces!)
        if len(tcs) >= 2:
            mid_tc = tcs[1]
            for p in list(mid_tc.findall(qn("w:p"))):
                mid_tc.remove(p)
            for word in ("НАЦИОНАЛЬНЫЙ", "СТАНДАРТ", "РОССИЙСКОЙ", "ФЕДЕРАЦИИ"):
                pw = parse_xml(
                    f'<w:p {nsdecls("w")}>'
                    '<w:pPr><w:jc w:val="center"/><w:spacing w:before="20" w:after="20" w:line="240" w:lineRule="auto"/></w:pPr>'
                    '<w:r><w:rPr>'
                    f'<w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
                    '<w:b/><w:spacing w:val="60"/><w:sz w:val="22"/><w:szCs w:val="22"/>'
                    f"</w:rPr><w:t>{word}</w:t></w:r>"
                    "</w:p>"
                )
                mid_tc.append(pw)
        # Cell 2: ONLY 'ГОСТ Р' (no '(проект, первая редакция)' on title page!)
        if len(tcs) >= 3:
            right_tc = tcs[2]
            for p in list(right_tc.findall(qn("w:p"))):
                right_tc.remove(p)
            p_gost = parse_xml(
                f'<w:p {nsdecls("w")}>'
                '<w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>'
                '<w:r><w:rPr>'
                f'<w:rFonts w:ascii="{FONT_NAME}" w:hAnsi="{FONT_NAME}" w:cs="{FONT_NAME}" w:eastAsia="{FONT_NAME}"/>'
                '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/>'
                "</w:rPr><w:t>ГОСТ\u00A0Р</w:t></w:r>"
                "</w:p>"
            )
            right_tc.append(p_gost)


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
    char_spacing_twips: int | None = None,
    style: Any = None,
) -> Any:
    p = doc.add_paragraph()
    if style is not None:
        p.style = style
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
        add_inline_formatted_runs(
            p, text, size_pt=size_pt, base_bold=bold, base_italic=italic,
            char_spacing_twips=char_spacing_twips,
        )
    return p


def add_spaced_prefix_para(
    doc: Any,
    spaced_word: str,
    rest_text: str,
    size_pt: float = 12.0,
    indent_cm: float = 1.25,
    align: Any = WD_ALIGN_PARAGRAPH.JUSTIFY,
    space_before: float = 4.0,
    space_after: float = 4.0,
    keep_with_next: bool = False,
    spacing_twips: int = 60,
) -> Any:
    """Render a paragraph whose leading word ('Примечание', 'Примечания', 'Таблица')
    uses native OOXML letter-spacing (<w:spacing w:val="60"/>) with zero spaces inside the word.
    """
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(indent_cm) if indent_cm else Cm(0)
    pf.left_indent = Cm(0)
    pf.right_indent = Cm(0)
    pf.line_spacing = 1.15
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.keep_with_next = keep_with_next

    r_word = p.add_run(spaced_word)
    set_run_font(r_word, size_pt=size_pt, bold=False, italic=False, char_spacing_twips=spacing_twips)

    if rest_text:
        add_inline_formatted_runs(p, rest_text, size_pt=size_pt, base_bold=False, base_italic=False)
    return p


def add_gost_table(doc: Any, md_rows: list[list[str]], size_pt: float = 12.0) -> None:
    if not md_rows:
        return
    num_cols = max(len(r) for r in md_rows)
    tbl = doc.add_table(rows=len(md_rows), cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_full_width(tbl)
    set_table_borders(tbl, style="gost_data")

    for r_idx, row_vals in enumerate(md_rows):
        row = tbl.rows[r_idx]
        trPr = row._tr.get_or_add_trPr()
        if r_idx == 0:
            trPr.append(OxmlElement("w:tblHeader"))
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
                set_cell_bottom_border(cell, val="double", sz="6")


def add_framed_term_box(doc: Any, box_lines: list[str]) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_full_width(tbl)
    set_table_borders(tbl, style="box")
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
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
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = 1.0


# =============================================================================
# Structured Table-Based Appendix A Form Builders (Zero '____' strings!)
# =============================================================================

def _fmt_cell_para(
    cell: Any,
    text: str = "",
    size_pt: float = 10.5,
    bold: bool = False,
    italic: bool = False,
    align: Any = WD_ALIGN_PARAGRAPH.LEFT,
    space_before: float = 0.0,
    space_after: float = 0.0,
) -> Any:
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.0
    if text:
        r = p.add_run(text)
        set_run_font(r, size_pt=size_pt, bold=bold, italic=italic)
    else:
        r = p.add_run("\u00A0")
        set_run_font(r, size_pt=size_pt)
    return p


def _add_date_runs(p: Any, size_pt: float = 10.5) -> None:
    """Render clean date template «   »          20   г. using underlined NBSP runs (zero '_' chars)."""
    parts = [
        ("«", False),
        ("\u00A0" * 5, True),
        ("»\u00A0", False),
        ("\u00A0" * 18, True),
        ("\u00A020", False),
        ("\u00A0" * 4, True),
        ("\u00A0г.", False),
    ]
    for txt, ul in parts:
        r = p.add_run(txt)
        set_run_font(r, size_pt=size_pt, underline=ul)


def _add_approval_two_col_grid(container_cell: Any) -> None:
    """Add 3-column borderless table (46% | 8% | 46%) for СОГЛАСОВАНО / УТВЕРЖДАЮ with bottom-bordered blank lines."""
    tbl = container_cell.add_table(rows=6, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_full_width(tbl)
    set_table_borders(tbl, style="none")
    widths = (2300, 400, 2300)

    for r in tbl.rows:
        for idx, w in enumerate(widths):
            set_cell_width_pct(r.cells[idx], w)
            set_cell_margins(r.cells[idx], top=15, bottom=15, left=30, right=30)

    # Row 0: Headers
    _fmt_cell_para(tbl.rows[0].cells[0], "СОГЛАСОВАНО", size_pt=11.0, italic=True, space_after=4)
    _fmt_cell_para(tbl.rows[0].cells[1], "", size_pt=9.0)
    _fmt_cell_para(tbl.rows[0].cells[2], "УТВЕРЖДАЮ", size_pt=11.0, italic=True, space_after=4)

    # Row 1: Position fill-in line (bottom border)
    _fmt_cell_para(tbl.rows[1].cells[0], "", size_pt=10.5)
    set_cell_bottom_border(tbl.rows[1].cells[0], val="single", sz="4")
    _fmt_cell_para(tbl.rows[1].cells[1], "", size_pt=9.0)
    _fmt_cell_para(tbl.rows[1].cells[2], "", size_pt=10.5)
    set_cell_bottom_border(tbl.rows[1].cells[2], val="single", sz="4")

    # Row 2: Sub-caption
    _fmt_cell_para(
        tbl.rows[2].cells[0], "должность, головной исполнитель (исполнитель)",
        size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4,
    )
    _fmt_cell_para(tbl.rows[2].cells[1], "", size_pt=9.0)
    _fmt_cell_para(
        tbl.rows[2].cells[2], "должность, заказчик",
        size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4,
    )

    # Row 3: Signature fill-in line (bottom border)
    _fmt_cell_para(tbl.rows[3].cells[0], "", size_pt=10.5)
    set_cell_bottom_border(tbl.rows[3].cells[0], val="single", sz="4")
    _fmt_cell_para(tbl.rows[3].cells[1], "", size_pt=9.0)
    _fmt_cell_para(tbl.rows[3].cells[2], "", size_pt=10.5)
    set_cell_bottom_border(tbl.rows[3].cells[2], val="single", sz="4")

    # Row 4: Sub-caption
    _fmt_cell_para(
        tbl.rows[4].cells[0], "подпись, инициалы, фамилия",
        size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4,
    )
    _fmt_cell_para(tbl.rows[4].cells[1], "", size_pt=9.0)
    _fmt_cell_para(
        tbl.rows[4].cells[2], "подпись, инициалы, фамилия",
        size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4,
    )

    # Row 5: Dates
    for c_idx in (0, 2):
        p_d = tbl.rows[5].cells[c_idx].paragraphs[0]
        p_d.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_d.paragraph_format.first_line_indent = Cm(0)
        p_d.paragraph_format.space_before = Pt(2)
        p_d.paragraph_format.space_after = Pt(2)
        p_d.paragraph_format.line_spacing = 1.0
        _add_date_runs(p_d, size_pt=10.0)
    _fmt_cell_para(tbl.rows[5].cells[1], "", size_pt=9.0)


def _add_labeled_blank_field(
    container_cell: Any,
    label: str | None,
    subcaption: str | None,
    label_pct: int = 1500,
    bold_label: bool = False,
) -> None:
    """Add either a 1-col full-width bottom-bordered line or a 2-col [label | bottom-bordered line]
    with an optional centered 9 pt subcaption underneath the blank line.
    """
    rows_cnt = 2 if subcaption else 1
    cols_cnt = 2 if label else 1
    tbl = container_cell.add_table(rows=rows_cnt, cols=cols_cnt)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_full_width(tbl)
    set_table_borders(tbl, style="none")

    if cols_cnt == 1:
        set_cell_width_pct(tbl.rows[0].cells[0], 5000)
        set_cell_margins(tbl.rows[0].cells[0], top=30, bottom=15, left=20, right=20)
        _fmt_cell_para(tbl.rows[0].cells[0], "", size_pt=10.5)
        set_cell_bottom_border(tbl.rows[0].cells[0], val="single", sz="4")
        if subcaption:
            set_cell_width_pct(tbl.rows[1].cells[0], 5000)
            set_cell_margins(tbl.rows[1].cells[0], top=10, bottom=30, left=20, right=20)
            _fmt_cell_para(tbl.rows[1].cells[0], subcaption, size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        blank_pct = 5000 - label_pct
        set_cell_width_pct(tbl.rows[0].cells[0], label_pct)
        set_cell_width_pct(tbl.rows[0].cells[1], blank_pct)
        set_cell_margins(tbl.rows[0].cells[0], top=30, bottom=15, left=20, right=40)
        set_cell_margins(tbl.rows[0].cells[1], top=30, bottom=15, left=20, right=20)
        _fmt_cell_para(tbl.rows[0].cells[0], label, size_pt=11.0, bold=bold_label)
        _fmt_cell_para(tbl.rows[0].cells[1], "", size_pt=10.5)
        set_cell_bottom_border(tbl.rows[0].cells[1], val="single", sz="4")
        if subcaption:
            set_cell_width_pct(tbl.rows[1].cells[0], label_pct)
            set_cell_width_pct(tbl.rows[1].cells[1], blank_pct)
            set_cell_margins(tbl.rows[1].cells[0], top=10, bottom=30, left=20, right=40)
            set_cell_margins(tbl.rows[1].cells[1], top=10, bottom=30, left=20, right=20)
            _fmt_cell_para(tbl.rows[1].cells[0], "", size_pt=9.0)
            _fmt_cell_para(tbl.rows[1].cells[1], subcaption, size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER)


def render_structured_appendix_form(doc: Any, form_id: str) -> None:
    """Render Форма А.1, Форма А.2, or Форма А.3 cleanly inside a framed container table."""
    outer = doc.add_table(rows=1, cols=1)
    outer.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_full_width(outer)
    set_table_borders(outer, style="box")
    outer.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    cell = outer.rows[0].cells[0]
    set_cell_margins(cell, top=120, bottom=120, left=160, right=160)

    # Remove initial empty space on cell.paragraphs[0]
    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(2)
    p0.paragraph_format.line_spacing = 1.0

    if form_id == "A1":
        _add_approval_two_col_grid(cell)
        p_t = cell.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.first_line_indent = Cm(0)
        p_t.paragraph_format.space_before = Pt(12)
        p_t.paragraph_format.space_after = Pt(4)
        r_t = p_t.add_run("ТЕХНИЧЕСКОЕ ЗАДАНИЕ НА")
        set_run_font(r_t, size_pt=12.0, bold=True)

        _add_labeled_blank_field(cell, None, "ОКР, НИР, ТПр, ТП, ЭП (вид работы и наименование объекта разработки)")
        _add_labeled_blank_field(cell, None, "шифр работы, регистрационный номер")
        _add_labeled_blank_field(cell, None, "обозначение изделия (объекта разработки)")
        _add_labeled_blank_field(cell, "Часть*", None, label_pct=900)
        _add_labeled_blank_field(cell, "Действует с дополнением**", "номер дополнения", label_pct=2100)

        for fn in (
            "* Указывают при составлении ТЗ в двух и более частях.",
            "** Указывают при выпуске дополнений к ТЗ.",
        ):
            p_fn = cell.add_paragraph()
            p_fn.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_fn.paragraph_format.first_line_indent = Cm(0)
            p_fn.paragraph_format.space_before = Pt(3)
            p_fn.paragraph_format.space_after = Pt(1)
            p_fn.paragraph_format.line_spacing = 1.0
            r_fn = p_fn.add_run(fn)
            set_run_font(r_fn, size_pt=9.5)

    elif form_id == "A2":
        blocks = [
            (None, "должность, организация разработчика ТЗ"),
            ("СОГЛАСОВАНО", "должность, головной исполнитель (исполнитель)"),
            ("СОГЛАСОВАНО", "должность, другие организации, согласующие ТЗ"),
        ]
        for idx, (hdr_txt, role_sub) in enumerate(blocks):
            if hdr_txt:
                p_h = cell.add_paragraph()
                p_h.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p_h.paragraph_format.first_line_indent = Cm(0)
                p_h.paragraph_format.space_before = Pt(8 if idx > 0 else 2)
                p_h.paragraph_format.space_after = Pt(2)
                r_h = p_h.add_run(hdr_txt)
                set_run_font(r_h, size_pt=11.0, italic=True)

            _add_labeled_blank_field(cell, None, role_sub)

            # Signature + Date 3-col row (58% sig | 6% gap | 36% date)
            t_sd = cell.add_table(rows=2, cols=3)
            t_sd.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_full_width(t_sd)
            set_table_borders(t_sd, style="none")
            for r in t_sd.rows:
                set_cell_width_pct(r.cells[0], 2900)
                set_cell_width_pct(r.cells[1], 300)
                set_cell_width_pct(r.cells[2], 1800)
                for c in r.cells:
                    set_cell_margins(c, top=15, bottom=15, left=20, right=20)
            _fmt_cell_para(t_sd.rows[0].cells[0], "", size_pt=10.5)
            set_cell_bottom_border(t_sd.rows[0].cells[0], val="single", sz="4")
            _fmt_cell_para(t_sd.rows[0].cells[1], "", size_pt=9.0)
            p_dt = t_sd.rows[0].cells[2].paragraphs[0]
            p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_dt.paragraph_format.first_line_indent = Cm(0)
            p_dt.paragraph_format.space_before = Pt(0)
            p_dt.paragraph_format.space_after = Pt(0)
            p_dt.paragraph_format.line_spacing = 1.0
            _add_date_runs(p_dt, size_pt=10.0)

            _fmt_cell_para(
                t_sd.rows[1].cells[0], "подпись, инициалы, фамилия",
                size_pt=9.0, align=WD_ALIGN_PARAGRAPH.CENTER,
            )
            _fmt_cell_para(t_sd.rows[1].cells[1], "", size_pt=9.0)
            _fmt_cell_para(t_sd.rows[1].cells[2], "", size_pt=9.0)

    elif form_id == "A3":
        _add_approval_two_col_grid(cell)
        p_t1 = cell.add_paragraph()
        p_t1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t1.paragraph_format.first_line_indent = Cm(0)
        p_t1.paragraph_format.space_before = Pt(12)
        p_t1.paragraph_format.space_after = Pt(2)
        r_t1 = p_t1.add_run("ДОПОЛНЕНИЕ")
        set_run_font(r_t1, size_pt=12.0, bold=True)

        _add_labeled_blank_field(cell, None, "номер дополнения (при наличии частей указывают номер части)")

        p_t2 = cell.add_paragraph()
        p_t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t2.paragraph_format.first_line_indent = Cm(0)
        p_t2.paragraph_format.space_before = Pt(4)
        p_t2.paragraph_format.space_after = Pt(4)
        r_t2 = p_t2.add_run("К ТЕХНИЧЕСКОМУ ЗАДАНИЮ НА")
        set_run_font(r_t2, size_pt=12.0, bold=True)

        _add_labeled_blank_field(cell, None, "вид работы и полное наименование объекта разработки")
        _add_labeled_blank_field(cell, None, "шифр работы, регистрационный номер, обозначение объекта разработки")

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sp.paragraph_format.line_spacing = 1.0


def render_markdown_body(
    doc: Any,
    text: str,
    styles: dict[str, Any],
    toc_entries: list[tuple[int, str, str]],
    bm_counter: list[int],
    toc_placeholder_holder: list[Any],
    mode: str = "standard_main",  # coursework | standard_front | standard_main | standard_appendix | standard_biblio
) -> None:
    lines = text.splitlines()
    i = 0
    in_box = False
    box_buf: list[str] = []

    small_mode = mode in ("standard_appendix", "standard_biblio")
    base_size = 12.0 if small_mode else 14.0
    base_ls = 1.15 if small_mode else 1.5

    def register_toc_heading(p: Any, level: int, clean_title: str) -> None:
        bm_counter[0] += 1
        bm_name = f"_TocStd{bm_counter[0]:03d}"
        add_bookmark_to_paragraph(p, bm_counter[0], bm_name)
        toc_entries.append((level, clean_title, bm_name))

    while i < len(lines):
        raw_line = lines[i]
        stripped = raw_line.strip()

        if stripped == "<!-- page_break -->":
            doc.add_page_break()
            i += 1
            continue

        if stripped == "<!-- word_toc_field -->":
            toc_placeholder_holder.append(doc.add_paragraph())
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

        # Single-paragraph Heading 1 Appendix header with <w:br/> line breaks (cleanly enters Word TOC!)
        if stripped.startswith("<!-- appendix_heading:"):
            payload = re.match(r"^<!--\s*appendix_heading:\s*(.*?)\s*-->$", stripped).group(1)
            label, status, atitle = [part.strip() for part in payload.split("|", 2)]
            p_app = doc.add_paragraph(style=styles["Heading 1"])
            p_app.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_app.paragraph_format.first_line_indent = Cm(0)
            p_app.paragraph_format.left_indent = Cm(0)
            p_app.paragraph_format.space_before = Pt(0)
            p_app.paragraph_format.space_after = Pt(12)
            p_app.paragraph_format.line_spacing = 1.15
            p_app.paragraph_format.keep_with_next = True
            set_para_no_hyphen(p_app)

            r1 = p_app.add_run(label + " ")
            set_run_font(r1, size_pt=14.0, bold=True)
            r1.add_break()

            r2 = p_app.add_run(status + " ")
            set_run_font(r2, size_pt=14.0, bold=False)
            r2.add_break()

            r3 = p_app.add_run(atitle)
            set_run_font(r3, size_pt=14.0, bold=True)

            register_toc_heading(p_app, 1, f"{label} {status} {atitle}")
            i += 1
            continue

        if stripped.startswith("<!-- render_form:"):
            form_id = re.match(r"^<!--\s*render_form:\s*([A-Z0-9]+)\s*-->$", stripped).group(1)
            render_structured_appendix_form(doc, form_id)
            i += 1
            continue

        # Bibliographic data block on separate last page (no signature block!)
        if stripped == "<!-- biblio_data_start -->":
            udc, oks, kw = "", "", ""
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

            p_top = add_body_para(doc, "", size_pt=12.0, line_spacing=1.0, indent_cm=0, space_before=12, space_after=4)
            set_para_borders(p_top, bottom=True, sz="6")

            t_codes = doc.add_table(rows=1, cols=2)
            t_codes.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_full_width(t_codes)
            set_table_borders(t_codes, style="none")
            c0, c1 = t_codes.rows[0].cells[0], t_codes.rows[0].cells[1]
            set_cell_width_pct(c0, 2500)
            set_cell_width_pct(c1, 2500)
            set_cell_margins(c0, top=40, bottom=40, left=0, right=40)
            set_cell_margins(c1, top=40, bottom=40, left=40, right=0)
            p_c0 = c0.paragraphs[0]
            p_c0.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_c0.paragraph_format.first_line_indent = Cm(0)
            add_inline_formatted_runs(p_c0, udc, size_pt=12.0)
            p_c1 = c1.paragraphs[0]
            p_c1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p_c1.paragraph_format.first_line_indent = Cm(0)
            add_inline_formatted_runs(p_c1, oks, size_pt=12.0)

            p_kw = add_body_para(
                doc, kw, size_pt=12.0, line_spacing=1.15, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=6, space_after=6,
            )
            set_para_borders(p_kw, bottom=True, sz="6")
            i += 1
            continue

        if stripped.startswith("<!--") and stripped.endswith("-->"):
            i += 1
            continue

        if not stripped:
            i += 1
            continue

        # Markdown data table
        if stripped.startswith("|") and stripped.endswith("|"):
            tbl_rows: list[list[str]] = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                rline = lines[i].strip()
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

        # Level-1 centered element headings (# ...)
        if stripped.startswith("# "):
            title = stripped[2:].strip()
            if mode == "coursework":
                # Coursework heading -> CWHeading (excluded from standard TOC!)
                add_body_para(
                    doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=0,
                    align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                    space_before=0, space_after=12, keep_with_next=True, no_hyphen=True,
                    style=styles["CWHeading"],
                )
            elif mode == "standard_front":
                # Standard Предисловие / Содержание / Введение -> StdFrontHeading (excluded from TOC!)
                add_body_para(
                    doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=0,
                    align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                    space_before=0, space_after=12, keep_with_next=True, no_hyphen=True,
                    style=styles["StdFrontHeading"],
                )
            else:
                # Standard Библиография -> Heading 1 (centered, included in TOC!)
                p_bib = add_body_para(
                    doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=0,
                    align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                    space_before=0, space_after=12, keep_with_next=True, no_hyphen=True,
                    style=styles["Heading 1"],
                )
                register_toc_heading(p_bib, 1, title)
            i += 1
            continue

        # Standard Section headings (## 1 Область применения ... ## 8 ...) -> Heading 1 (in TOC!)
        if stripped.startswith("## "):
            title = stripped[3:].strip()
            p_sec = add_body_para(
                doc, title, size_pt=16.0, line_spacing=1.15, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
                space_before=24, space_after=12, keep_with_next=True, no_hyphen=True,
                style=styles["Heading 1"],
            )
            register_toc_heading(p_sec, 1, title)
            i += 1
            continue

        # Subheadings (### ...)
        if stripped.startswith("### "):
            title = stripped[4:].strip()
            if mode == "standard_appendix":
                # Форма А.1 / А.2 / А.3 -> AppendixSubheading (excluded from TOC!)
                add_body_para(
                    doc, title, size_pt=12.0, line_spacing=1.15, indent_cm=0,
                    align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                    space_before=12, space_after=6, keep_with_next=True, no_hyphen=True,
                    style=styles["AppendixSubheading"],
                )
            else:
                # Standard subsection 6.1..8.2 -> Heading 2 (in TOC!)
                p_sub = add_body_para(
                    doc, title, size_pt=14.0, line_spacing=1.15, indent_cm=1.25,
                    align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
                    space_before=18, space_after=8, keep_with_next=True, no_hyphen=True,
                    style=styles["Heading 2"],
                )
                register_toc_heading(p_sub, 2, title)
            i += 1
            continue

        # Table caption: whole word "Таблица" with native OOXML <w:spacing w:val="60"/>
        if stripped.startswith("Таблица "):
            rest = stripped[len("Таблица") :]
            add_spaced_prefix_para(
                doc, "Таблица", rest, size_pt=12.0, indent_cm=0,
                align=WD_ALIGN_PARAGRAPH.LEFT, space_before=10, space_after=4,
                keep_with_next=True, spacing_twips=60,
            )
            i += 1
            continue

        # Note: whole word "Примечание" / "Примечания" with native OOXML <w:spacing w:val="60"/>
        if stripped.startswith("Примечания"):
            rest = stripped[len("Примечания") :]
            add_spaced_prefix_para(
                doc, "Примечания", rest, size_pt=12.0, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=6, space_after=4,
                spacing_twips=60,
            )
            i += 1
            continue
        if stripped.startswith("Примечание"):
            rest = stripped[len("Примечание") :]
            add_spaced_prefix_para(
                doc, "Примечание", rest, size_pt=12.0, indent_cm=1.25,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=6, space_after=6,
                spacing_twips=60,
            )
            i += 1
            continue

        # Classic GOST bullet item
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

    BASE_TEMPLATE.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(RAW_TEMPLATE, BASE_TEMPLATE)

    doc = docx.Document(str(BASE_TEMPLATE))
    if not doc.tables:
        raise RuntimeError("Template does not contain Table 0 with RST logo.")
    title_tbl_xml = copy.deepcopy(doc.tables[0]._tbl)
    normalize_preserved_title_table(title_tbl_xml)

    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)

    styles = init_document_styles(doc)
    toc_entries: list[tuple[int, str, str]] = []
    bm_counter = [0]
    toc_placeholder_holder: list[Any] = []

    # =========================================================================
    # SECTION 0: Coursework Introduction (no GOST header, no page number)
    # =========================================================================
    sec0 = doc.sections[0]
    configure_section_margins(sec0, rules)
    sec0.different_first_page_header_footer = False
    clear_hf(sec0.header)
    clear_hf(sec0.footer)
    clear_hf(sec0.first_page_header)
    clear_hf(sec0.first_page_footer)
    set_section_page_num(sec0, None, None)

    cw_intro_md = (DRAFT_DIR / "00_cw_intro.md").read_text(encoding="utf-8")
    render_markdown_body(
        doc, cw_intro_md, styles, toc_entries, bm_counter, toc_placeholder_holder, mode="coursework"
    )

    # =========================================================================
    # SECTION 1: Standard Title Page (no header, no page number, RST logo, ONLY 'ГОСТ Р')
    # =========================================================================
    sec1 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec1, rules)
    sec1.different_first_page_header_footer = False
    clear_hf(sec1.header)
    clear_hf(sec1.footer)
    clear_hf(sec1.first_page_header)
    clear_hf(sec1.first_page_footer)
    set_section_page_num(sec1, None, None)

    sectPr_end = body.find(qn("w:sectPr"))
    sectPr_end.addprevious(title_tbl_xml)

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
    # SECTION 2: Standard Frontmatter (Предисловие II, Содержание III, Введение IV)
    # =========================================================================
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec2, rules)
    sec2.different_first_page_header_footer = False
    populate_draft_header(sec2.header)
    populate_page_footer(sec2.footer)
    set_section_page_num(sec2, fmt="upperRoman", start=2)

    front_md = (DRAFT_DIR / "01_std_frontmatter.md").read_text(encoding="utf-8")
    idx_pred = front_md.find("# Предисловие")
    render_markdown_body(
        doc, front_md[idx_pred:], styles, toc_entries, bm_counter, toc_placeholder_holder, mode="standard_front"
    )

    # =========================================================================
    # SECTION 3: Standard Main Body, Appendix A, Bibliography, Bibliographic Data
    # Arabic numbering starting at 1 + GOST Р / (проект, первая редакция) header
    # =========================================================================
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec3, rules)
    sec3.different_first_page_header_footer = False
    populate_draft_header(sec3.header)
    populate_page_footer(sec3.footer)
    set_section_page_num(sec3, fmt="decimal", start=1)

    # First page banner: whole words + native OOXML <w:spacing w:val="40"/>
    p_status = add_body_para(
        doc,
        "НАЦИОНАЛЬНЫЙ СТАНДАРТ РОССИЙСКОЙ ФЕДЕРАЦИИ",
        size_pt=12.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_before=0, space_after=10,
        char_spacing_twips=40,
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

    # Per МУ (p. 61) & ГОСТ Р 1.5-2012 (п. 5.9): italic 'Проект, первая редакция' instead of 'Издание официальное';
    # effective date ('Дата введения') is NOT indicated on the first page of a draft standard.
    add_body_para(
        doc, "Проект, первая редакция",
        size_pt=12.0, line_spacing=1.15, indent_cm=0,
        align=WD_ALIGN_PARAGRAPH.RIGHT, bold=False, italic=True,
        space_before=4, space_after=6,
    )

    # Sections 1-8 (continuous flow, no page breaks between sections 1-8)
    for fname in (
        "02_std_scope_refs_terms.md",
        "03_std_main_general.md",
        "03_std_main_content.md",
        "03_std_main_formatting.md",
        "03_std_main_lifecycle.md",
    ):
        md = (DRAFT_DIR / fname).read_text(encoding="utf-8")
        render_markdown_body(
            doc, md, styles, toc_entries, bm_counter, toc_placeholder_holder, mode="standard_main"
        )

    # Appendix A (starts with <!-- page_break -->, 12 pt)
    app_md = (DRAFT_DIR / "04_std_appendices.md").read_text(encoding="utf-8")
    render_markdown_body(
        doc, app_md, styles, toc_entries, bm_counter, toc_placeholder_holder, mode="standard_appendix"
    )

    # Bibliography (new page) & Bibliographic data (new page, last page of standard)
    bib_md = (DRAFT_DIR / "05_std_biblio_data.md").read_text(encoding="utf-8")
    render_markdown_body(
        doc, bib_md, styles, toc_entries, bm_counter, toc_placeholder_holder, mode="standard_biblio"
    )

    # Now populate the Word TOC field in Section 2 with all collected Heading 1/2 entries
    if toc_placeholder_holder:
        populate_word_toc_field(toc_placeholder_holder[0], toc_entries, styles)
    enable_update_fields_on_open(doc)

    # =========================================================================
    # SECTION 4: Coursework Conclusion & References (new pages, NO GOST header)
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
    render_markdown_body(
        doc, cw_outro_md, styles, toc_entries, bm_counter, toc_placeholder_holder, mode="coursework"
    )

    # Metadata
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
    print(f"Sections: {len(doc.sections)} | Paragraphs: {len(doc.paragraphs)} | Tables: {len(doc.tables)} | TOC entries: {len(toc_entries)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
