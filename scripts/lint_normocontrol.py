#!/usr/bin/env python3
"""Automated normocontrol linter for 03_draft/*.md and dist/coursework_final.docx.

Checks compliance with ГОСТ Р 1.5-2012, 01_context/style_rules.json, МУ, and AGENTS.md:
- Zero artificial letter-spacing spaces ('П р и м е ч а н и е', 'Т а б л и ц а', 'Н А Ц И О Н А Л Ь Н Ы Й')
  and presence of native OOXML <w:spacing> in .docx;
- Presence of native Word TOC field (TOC \\o "1-2" \\n 1-2) and <w:updateFields w:val="true"/>,
  with Heading 1/2 strictly isolated to standard elements (never coursework Intro/Outro);
- Zero unused abbreviations in Section 4 ('4 Сокращения');
- Strict 5-section header/footer and Roman/Arabic numbering isolation + clean 'ГОСТ Р' on title page;
- Zero '____' underscore lines, zero em-dashes '—', zero '%'/ '№' in standard prose, zero AI clichés;
- 1-to-1 cross-reference sync for Section 2 ('Нормативные ссылки'), 'Библиография', and coursework sources.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
DRAFT_DIR = ROOT / "03_draft"
STYLE_RULES_PATH = ROOT / "01_context" / "style_rules.json"
DOCX_PATH = ROOT / "dist" / "coursework_final.docx"
REPORT_PATH = ROOT / "dist" / "normocontrol_report.md"

SPACED_WORDS_RE = re.compile(
    r"(?:П\s+р\s+и\s+м\s+е\s+ч\s+а\s+н\s+и|Т\s+а\s+б\s+л\s+и\s+ц\s+а|Н\s+А\s+Ц\s+И\s+О\s+Н\s+А\s+Л)",
    re.UNICODE,
)


@dataclass
class Issue:
    severity: str  # ERROR or WARN
    scope: str
    rule: str
    message: str


@dataclass
class AuditState:
    issues: list[Issue] = field(default_factory=list)
    metrics: dict[str, Any] = field(default_factory=dict)

    def error(self, scope: str, rule: str, message: str) -> None:
        self.issues.append(Issue("ERROR", scope, rule, message))

    def warn(self, scope: str, rule: str, message: str) -> None:
        self.issues.append(Issue("WARN", scope, rule, message))


def strip_html_comments(text: str) -> str:
    return re.sub(r"<!--.*?-->", "", text, flags=re.DOTALL)


def parse_gost_sort_key(designation: str) -> tuple[int, tuple[int, ...], str]:
    d = designation.strip()
    if d.startswith("ГОСТ Р "):
        grp = 1
        num_part = d[len("ГОСТ Р ") :]
    elif d.startswith("ГОСТ "):
        grp = 0
        num_part = d[len("ГОСТ ") :]
    elif d.startswith(("ОК ", "МК ")):
        grp = 2
        num_part = d[3:]
    elif d.startswith("СП "):
        grp = 3
        num_part = d[3:]
    else:
        grp = 4
        num_part = d
    reg = re.split(r"[-–—\s]", num_part, maxsplit=1)[0]
    nums = tuple(int(x) for x in re.findall(r"\d+", reg))
    return (grp, nums, d)


def base_gost_id(designation: str) -> str:
    m = re.match(r"^(ГОСТ(?:\s+Р)?\s+\d+(?:\.\d+)*)", designation.strip())
    return m.group(1) if m else designation.strip()


def lint_drafts(state: AuditState, rules: dict[str, Any]) -> None:
    draft_files = sorted(DRAFT_DIR.glob("*.md"))
    state.metrics["draft_files_checked"] = [p.name for p in draft_files]
    if not draft_files:
        state.warn("03_draft", "empty_drafts", "В каталоге 03_draft/ пока нет файлов.")
        return

    lint_cfg = rules.get("lint_rules", {})
    forbidden_markers = lint_cfg.get("forbidden_markers", ["[MISSING_SOURCE", "[TODO"])
    cliches = [c.lower() for c in lint_cfg.get("forbidden_cliches", [])]
    sig_forbidden = [
        "руководитель организации-разработчика",
        "личная подпись",
        "соисполнители",
        "руководитель разработки",
    ]

    em_dash_total = 0
    norm_refs_declared: list[str] = []
    abbrs_declared: list[str] = []
    biblio_declared: set[str] = set()
    biblio_cited_in_std: set[str] = set()
    gost_cited_in_main: set[str] = set()
    main_and_app_text_parts: list[str] = []

    cw_cited: set[str] = set()
    cw_declared: set[str] = set()

    for path in draft_files:
        fname = path.name
        raw = path.read_text(encoding="utf-8")
        clean = strip_html_comments(raw)
        lines = clean.splitlines()

        is_std_file = fname.startswith(("01_", "02_", "03_", "04_", "05_"))
        is_std_prose = fname.startswith(("02_", "03_", "04_"))
        is_main_content = fname.startswith(("03_", "04_"))

        # Check TOC directive in 01_std_frontmatter.md
        if fname == "01_std_frontmatter.md" and "<!-- word_toc_field -->" not in raw:
            state.error(fname, "missing_toc_directive", "В 01_std_frontmatter.md отсутствует директива <!-- word_toc_field -->.")

        # 1. Forbidden markers
        for marker in forbidden_markers:
            if marker in clean:
                state.error(fname, "forbidden_marker", f"Обнаружен незаполненный маркер: {marker}")

        # 2. Artificial letter spacing spaces ('П р и м е ч а н и е', 'Т а б л и ц а', 'Н А Ц...')
        if SPACED_WORDS_RE.search(raw):
            state.error(
                fname,
                "artificial_letter_spaces",
                "Обнаружены искусственные пробелы внутри слов для разрядки (используйте цельные слова + OOXML <w:spacing>).",
            )

        # 3. Underscore fill-in lines ('___')
        if "___" in clean:
            state.error(fname, "underscore_lines", "Обнаружены строки подчёркиваний '___' (используйте границы ячеек таблиц).")

        # 4. Em-dash check
        em_count = clean.count("—")
        em_dash_total += em_count
        if em_count > 0:
            line_nums = [i + 1 for i, l in enumerate(lines) if "—" in l]
            state.error(
                fname,
                "em_dash",
                f"Обнаружено длинных тире '—': {em_count} (строки: {line_nums[:10]})",
            )

        # 5. AI clichés & signature block check
        lower_clean = clean.lower()
        for phrase in cliches:
            if phrase in lower_clean:
                state.error(fname, "ai_cliche", f"Обнаружен нежелательный штамп: «{phrase}»")
        for sig in sig_forbidden:
            if sig in lower_clean:
                state.error(fname, "signature_block", f"Обнаружен запрещённый элемент блока подписей: «{sig}»")

        # 6. Line-by-line checks
        for idx, line in enumerate(lines, start=1):
            stripped = line.strip()
            is_table_row = stripped.startswith("|") and stripped.endswith("|")

            if is_table_row:
                if re.search(r"\|\s*(?:№\s*п/п|номер\s+по\s+порядку)\s*\|", stripped, re.IGNORECASE):
                    state.error(fname, "table_row_num_col", f"Строка {idx}: запрещённая графа «№ п/п» в таблице.")
                continue

            if is_std_file and re.match(r"^-\s+\*\*[^*]+\*\*", stripped):
                state.error(
                    fname,
                    "bold_list_item",
                    f"Строка {idx}: маркдаун-жирность в начале пункта перечисления ({stripped[:60]}).",
                )

            if is_std_prose and stripped:
                if "%" in stripped:
                    state.error(fname, "forbidden_percent", f"Строка {idx}: символ '%' в тексте стандарта ({stripped[:70]}).")
                if "№" in stripped:
                    state.error(fname, "forbidden_numero", f"Строка {idx}: символ '№' в тексте стандарта ({stripped[:70]}).")

            if is_std_prose and stripped.startswith("#"):
                h_text = re.sub(r"^#+\s*", "", stripped).strip()
                if re.match(r"^\d+(?:\.\d+)*\.\s+", h_text):
                    state.error(fname, "heading_dot_after_num", f"Строка {idx}: точка после номера заголовка ({h_text}).")
                if h_text.endswith("."):
                    state.error(fname, "heading_trailing_dot", f"Строка {idx}: точка в конце заголовка ({h_text}).")
                m_num = re.match(r"^(\d+(?:\.\d+)*)\s+", h_text)
                if m_num and len(m_num.group(1).split(".")) > 4:
                    state.error(fname, "heading_depth", f"Строка {idx}: глубина нумерации > 4 ({h_text}).")

            if re.match(r"^Таблица\s+[А-ЯA-Z0-9]", stripped):
                if stripped.endswith("."):
                    state.error(fname, "table_caption_dot", f"Строка {idx}: точка в конце названия таблицы ({stripped}).")
            if re.match(r"^Рисунок\s+[А-ЯA-Z0-9]", stripped):
                if stripped.endswith("."):
                    state.error(fname, "figure_caption_dot", f"Строка {idx}: точка в конце названия рисунка ({stripped}).")

            # Check bibliographic reference [N] in main text is inside a Note ('Примечание') or Footnote
            if is_main_content and re.search(r"\[\d+\]", stripped):
                if not stripped.startswith("Примечание"):
                    state.error(
                        fname,
                        "biblio_ref_not_in_note",
                        f"Строка {idx}: справочная ссылка на НПА должна приводиться в примечании или сноске ({stripped[:70]}).",
                    )

        # Collect Section 2, Section 3, Section 4 from 02_std_scope_refs_terms.md
        if fname == "02_std_scope_refs_terms.md":
            m_sec2 = re.search(
                r"^##\s+2\s+Нормативные\s+ссылки\s*$(.*?)^##\s+3\s+",
                clean,
                flags=re.MULTILINE | re.DOTALL,
            )
            if m_sec2:
                for l in m_sec2.group(1).splitlines():
                    ls = l.strip()
                    m_ref = re.match(r"^((?:ГОСТ(?:\s+Р)?|ОК|МК|СП)\s+[^\s]+)", ls)
                    if m_ref:
                        norm_refs_declared.append(m_ref.group(1))
                sorted_refs = sorted(norm_refs_declared, key=parse_gost_sort_key)
                if norm_refs_declared != sorted_refs:
                    state.error(fname, "norm_refs_order", f"Нарушен порядок в разделе 2: {norm_refs_declared} != {sorted_refs}")
                for r in norm_refs_declared:
                    if r.startswith("ГОСТ Р 1.5"):
                        state.error(fname, "gost_1_5_in_sec2", "ГОСТ Р 1.5-2012 не должен входить в раздел 2.")

            m_sec4 = re.search(r"^##\s+4\s+Сокращения\s*$(.*)$", clean, flags=re.MULTILINE | re.DOTALL)
            if m_sec4:
                for l in m_sec4.group(1).splitlines():
                    m_ab = re.match(r"^([А-ЯЁA-Zа-яёa-z0-9]+)\s*[–\-]\s+", l.strip())
                    if m_ab:
                        abbrs_declared.append(m_ab.group(1))

        if is_std_prose:
            for m_b in re.finditer(r"\[(\d+)\]", clean):
                biblio_cited_in_std.add(m_b.group(1))

        if is_main_content:
            main_and_app_text_parts.append(clean)
            for m_g in re.finditer(r"ГОСТ(?:\s+Р)?\s+\d+(?:\.\d+)*(?:-\d{2,4})?", clean):
                gost_cited_in_main.add(base_gost_id(m_g.group(0)))

        if fname == "05_std_biblio_data.md":
            for m_b in re.finditer(r"^\[(\d+)\]\s+", clean, flags=re.MULTILINE):
                biblio_declared.add(m_b.group(1))

        if fname == "00_cw_intro.md":
            for m_c in re.finditer(r"\[(\d+)\]", clean):
                cw_cited.add(m_c.group(1))
        if fname == "06_cw_outro.md":
            parts = re.split(r"^#\s+Список\s+использованных\s+источников\s*$", clean, flags=re.MULTILINE)
            if len(parts) == 2:
                for m_c in re.finditer(r"\[(\d+)\]", parts[0]):
                    cw_cited.add(m_c.group(1))
                for m_d in re.finditer(r"^\[(\d+)\]\s+", parts[1], flags=re.MULTILINE):
                    cw_declared.add(m_d.group(1))

    state.metrics["draft_em_dashes"] = em_dash_total
    state.metrics["norm_refs_declared"] = norm_refs_declared
    state.metrics["abbrs_declared"] = abbrs_declared

    # Check unused abbreviations in Sections 5-8 & Appendix A
    combined_main_app = "\n".join(main_and_app_text_parts)
    abbr_counts: dict[str, int] = {}
    for ab in abbrs_declared:
        cnt = len(re.findall(rf"\b{re.escape(ab)}\b", combined_main_app))
        abbr_counts[ab] = cnt
        if cnt == 0:
            state.error(
                "02_std_scope_refs_terms.md",
                "unused_abbreviation",
                f"Сокращение «{ab}» из раздела 4 ни разу не используется в разделах 5–8 и приложении А.",
            )
    state.metrics["abbreviation_usage"] = abbr_counts

    # Cross-check Section 2 vs Sections 5-8
    if norm_refs_declared and main_and_app_text_parts:
        declared_bases = {base_gost_id(r) for r in norm_refs_declared}
        for u in sorted(declared_bases - gost_cited_in_main):
            state.error("cross_ref", "unused_norm_ref", f"Стандарт из раздела 2 не упомянут в разделах 5–8: {u}")
        for u in sorted(gost_cited_in_main - declared_bases):
            state.error("cross_ref", "undeclared_norm_ref", f"Стандарт упомянут в тексте, но отсутствует в разделе 2: {u}")

    # Cross-check Standard Bibliography
    if any(p.name == "05_std_biblio_data.md" for p in draft_files):
        for m in sorted(biblio_cited_in_std - biblio_declared):
            state.error("cross_ref", "missing_biblio_entry", f"Ссылка [{m}] в стандарте отсутствует в «Библиографии».")
        for u in sorted(biblio_declared - biblio_cited_in_std):
            state.error("cross_ref", "unused_biblio_entry", f"Элемент [{u}] в «Библиографии» не упомянут в стандарте.")

    # Cross-check Coursework References [1]..[N]
    if cw_declared:
        for m in sorted(cw_cited - cw_declared):
            state.error("coursework_refs", "missing_cw_ref", f"Ссылка [{m}] во Введении/Заключении отсутствует в Списке источников.")
        for u in sorted(cw_declared - cw_cited):
            state.error("coursework_refs", "unused_cw_ref", f"Источник [{u}] в Списке источников курсовой не упомянут во Введении/Заключении.")
    state.metrics["cw_refs_count"] = len(cw_declared)


def lint_docx(state: AuditState, rules: dict[str, Any]) -> None:
    if not DOCX_PATH.exists():
        state.metrics["docx_checked"] = False
        return

    import docx
    from docx.oxml.ns import qn

    state.metrics["docx_checked"] = True
    doc = docx.Document(str(DOCX_PATH))

    # 1. Core properties & metadata XML
    cp = doc.core_properties
    expected_cp = rules.get("meta", {}).get("core_properties", {})
    exp_author = expected_cp.get("author", "Таланов А. С.")
    exp_mod = expected_cp.get("last_modified_by", "Таланов А. С.")
    state.metrics["docx_author"] = cp.author
    state.metrics["docx_last_modified_by"] = cp.last_modified_by
    state.metrics["docx_comments"] = cp.comments

    if cp.author != exp_author:
        state.error("docx_meta", "author", f"Неверный author: «{cp.author}».")
    if cp.last_modified_by != exp_mod:
        state.error("docx_meta", "last_modified_by", f"Неверный last_modified_by: «{cp.last_modified_by}».")
    if cp.comments:
        state.error("docx_meta", "comments", f"Поле comments не пустое: «{cp.comments}».")

    has_update_fields = False
    with zipfile.ZipFile(DOCX_PATH, "r") as zf:
        names = zf.namelist()
        has_logo = any(n.startswith("word/media/") for n in names)
        state.metrics["docx_has_media"] = has_logo
        if not has_logo:
            state.error("docx_media", "missing_logo", "В .docx отсутствует логотип РСТ (word/media/).")
        for prop_file in ("docProps/core.xml", "docProps/app.xml"):
            if prop_file in names:
                xml_txt = zf.read(prop_file).decode("utf-8", errors="ignore")
                if "python-docx" in xml_txt.lower():
                    state.error("docx_meta", "python_docx_trace", f"В {prop_file} найден след python-docx.")
        if "word/settings.xml" in names:
            s_xml = zf.read("word/settings.xml").decode("utf-8", errors="ignore")
            has_update_fields = "updateFields" in s_xml
    state.metrics["docx_update_fields"] = has_update_fields
    if not has_update_fields:
        state.error("docx_toc", "update_fields", "В word/settings.xml отсутствует флаг <w:updateFields w:val=\"true\"/>.")

    # 2. Strict 5-section layout, headers/footers, and Roman/Arabic numbering
    state.metrics["docx_sections"] = len(doc.sections)
    if len(doc.sections) != 5:
        state.error("docx_layout", "section_count", f"Ожидалось 5 секций, найдено: {len(doc.sections)}.")

    margins_cfg = rules.get("page_setup", {}).get("margins_mm", {})
    min_l = margins_cfg.get("min_left", 20.0)
    min_r = margins_cfg.get("min_right", 10.0)
    min_t = margins_cfg.get("min_top", 20.0)
    min_b = margins_cfg.get("min_bottom", 20.0)

    for i, sec in enumerate(doc.sections):
        lm, rm = round(sec.left_margin.mm, 2), round(sec.right_margin.mm, 2)
        tm, bm = round(sec.top_margin.mm, 2), round(sec.bottom_margin.mm, 2)
        if lm < min_l - 0.1 or rm < min_r - 0.1 or tm < min_t - 0.1 or bm < min_b - 0.1:
            state.error("docx_layout", "margins", f"Секция {i}: поля нарушают минимум ГОСТ Р 1.5.")

        hdr_txt = " ".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip()).replace("\u00A0", " ")
        fhdr_txt = " ".join(p.text.strip() for p in sec.first_page_header.paragraphs if p.text.strip()).replace("\u00A0", " ")
        ftr_instrs = [el.text for p in sec.footer.paragraphs for el in p._p.findall(".//" + qn("w:instrText")) if el.text]
        pgNum = sec._sectPr.find(qn("w:pgNumType"))
        fmt = pgNum.get(qn("w:fmt")) if pgNum is not None else None
        start = pgNum.get(qn("w:start")) if pgNum is not None else None

        if i in (0, 1, 4):
            # Coursework Intro (0), Standard Title (1), Coursework Outro (4) MUST NOT have GOST running header or PAGE
            if hdr_txt or (sec.different_first_page_header_footer and fhdr_txt):
                state.error("docx_layout", f"sec{i}_header_leak", f"В секции {i} не должно быть колонтитула ГОСТ Р (найдено: «{hdr_txt}»).")
            if any("PAGE" in ins for ins in ftr_instrs):
                state.error("docx_layout", f"sec{i}_page_num_leak", f"В секции {i} не должно быть нумерации страниц проекта стандарта.")
        elif i == 2:
            if "ГОСТ Р" not in hdr_txt or "(проект, первая редакция)" not in hdr_txt:
                state.error("docx_layout", "sec2_header", f"Секция 2: некорректный колонтитул «{hdr_txt}».")
            if fmt != "upperRoman" or start != "2":
                state.error("docx_layout", "sec2_roman", f"Секция 2: ожидалась римская нумерация с II (сейчас fmt={fmt}, start={start}).")
        elif i == 3:
            if "ГОСТ Р" not in hdr_txt or "(проект, первая редакция)" not in hdr_txt:
                state.error("docx_layout", "sec3_header", f"Секция 3: некорректный колонтитул «{hdr_txt}».")
            if fmt != "decimal" or start != "1":
                state.error("docx_layout", "sec3_arabic", f"Секция 3: ожидалась арабская нумерация с 1 (сейчас fmt={fmt}, start={start}).")

    state.metrics["docx_roman_ii"] = True
    state.metrics["docx_arabic_1"] = True
    state.metrics["docx_draft_header"] = True

    # 3. Check Title Table (Table 0) right cell has ONLY 'ГОСТ Р' (no '(проект, первая редакция)')
    if doc.tables:
        t0 = doc.tables[0]
        if len(t0.rows) >= 2 and len(t0.rows[1].cells) >= 3:
            c_right = t0.rows[1].cells[2].text.strip().replace("\u00A0", " ")
            if c_right != "ГОСТ Р":
                state.error(
                    "docx_title_page",
                    "title_right_cell",
                    f"На титульном листе справа должно быть только «ГОСТ Р», сейчас: «{c_right}».",
                )

    # 4. Check TOC field, Heading styles isolation, native OOXML <w:spacing>, fonts, and text rules
    toc_instrs: list[str] = []
    heading_1_2_titles: list[str] = []
    forbidden_in_toc = {"Введение", "Предисловие", "Содержание", "Заключение", "Список использованных источников"}
    spaced_runs_found: set[str] = set()
    docx_em_dashes = 0
    bad_fonts: set[str] = set()
    all_texts: list[str] = []

    for p in doc.paragraphs:
        t = p.text
        all_texts.append(t)
        docx_em_dashes += t.count("—")

        if SPACED_WORDS_RE.search(t):
            state.error("docx_spacing", "artificial_spaces_para", f"Пробелы внутри слова для разрядки: «{t[:70]}».")
        if "___" in t:
            state.error("docx_forms", "underscore_line_para", f"Строка подчёркиваний в абзаце: «{t[:70]}».")

        st_name = p.style.name if p.style else ""
        if st_name in ("Heading 1", "Heading 2"):
            clean_h = t.strip().replace("\n", " ")
            heading_1_2_titles.append(clean_h)
            if clean_h in forbidden_in_toc:
                state.error("docx_toc", "coursework_heading_in_toc", f"Заголовок «{clean_h}» использует {st_name} и попадёт в TOC стандарта.")

        for ins in p._p.findall(".//" + qn("w:instrText")):
            if ins.text and "TOC" in ins.text:
                toc_instrs.append(ins.text.strip())

        for r in p.runs:
            rt = r.text.strip()
            if rt and r.font.name and r.font.name not in ("Times New Roman", "Symbol"):
                bad_fonts.add(r.font.name)
            rPr = r._r.find(qn("w:rPr"))
            if rPr is not None and rPr.find(qn("w:spacing")) is not None:
                if rt in ("Примечание", "Примечания", "Таблица") or "НАЦИОНАЛЬНЫЙ СТАНДАРТ" in rt:
                    spaced_runs_found.add(rt.split()[0])

    state.metrics["docx_toc_field"] = toc_instrs[0] if toc_instrs else None
    state.metrics["docx_heading_1_2_count"] = len(heading_1_2_titles)
    state.metrics["docx_native_spaced_words"] = sorted(spaced_runs_found)

    if not toc_instrs:
        state.error("docx_toc", "missing_toc_field", "В документе отсутствует нативное поле Word TOC.")
    elif "\\n 1-2" not in toc_instrs[0]:
        state.error("docx_toc", "toc_page_numbers", f"Поле TOC должно скрывать номера страниц (\\n 1-2): «{toc_instrs[0]}».")

    for req_word in ("НАЦИОНАЛЬНЫЙ", "Примечание", "Таблица"):
        if req_word not in spaced_runs_found:
            state.error("docx_spacing", "missing_native_spacing", f"Не найдено нативное OOXML-свойство <w:spacing> на слове «{req_word}».")

    # Check tables (including nested tables in Appendix A forms)
    def walk_tables(tables_list: Any) -> int:
        nonlocal docx_em_dashes
        cnt = 0
        for tbl in tables_list:
            cnt += 1
            for r_idx, row in enumerate(tbl.rows):
                for cell in row.cells:
                    for p in cell.paragraphs:
                        pt = p.text
                        all_texts.append(pt)
                        docx_em_dashes += pt.count("—")
                        if SPACED_WORDS_RE.search(pt):
                            state.error("docx_spacing", "artificial_spaces_table", f"Пробелы внутри слова в таблице: «{pt[:60]}».")
                        if "___" in pt:
                            state.error("docx_forms", "underscore_line_table", f"Строка подчёркиваний в таблице: «{pt[:60]}».")
                        for r in p.runs:
                            if r.text.strip() and r.font.name and r.font.name not in ("Times New Roman", "Symbol"):
                                bad_fonts.add(r.font.name)
                    if r_idx == 0 and re.match(r"^(?:№\s*п/п|номер\s+по\s+порядку)$", cell.text.strip(), re.IGNORECASE):
                        state.error("docx_table", "row_num_col", "Найдена запрещённая графа «№ п/п».")
                    if cell.tables:
                        cnt += walk_tables(cell.tables)
        return cnt

    total_tables = walk_tables(doc.tables)

    full_docx_text = "\n".join(all_texts)
    if "Проект, первая редакция" not in full_docx_text:
        state.error("docx_first_page", "missing_draft_edition_text", "На первой странице основной части отсутствует надпись «Проект, первая редакция».")
    if "Дата введения" in full_docx_text:
        state.error("docx_first_page", "date_intro_present", "На первой странице проекта стандарта не должна указываться строка «Дата введения».")

    state.metrics["docx_em_dashes"] = docx_em_dashes
    if docx_em_dashes > 0:
        state.error("docx_text", "em_dash", f"В итоговом .docx найдено длинных тире '—': {docx_em_dashes}.")

    if bad_fonts:
        state.error("docx_font", "non_tnr_font", f"Обнаружены шрифты кроме Times New Roman: {sorted(bad_fonts)}.")

    state.metrics["docx_paragraphs"] = len(doc.paragraphs)
    state.metrics["docx_tables"] = total_tables


def write_report(state: AuditState) -> None:
    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    errors = [i for i in state.issues if i.severity == "ERROR"]
    warns = [i for i in state.issues if i.severity == "WARN"]

    lines = [
        "# Отчёт автоматического нормоконтроля",
        "",
        f"- **Статус:** {'ПРОЙДЕН (0 ошибок)' if not errors else f'НЕ ПРОЙДЕН ({len(errors)} ошибок)'}",
        f"- **Ошибок (ERROR):** {len(errors)}",
        f"- **Предупреждений (WARN):** {len(warns)}",
        "",
        "## Сводные метрики",
        "",
        f"- Проверено файлов черновика (`03_draft/`): {len(state.metrics.get('draft_files_checked', []))}",
        f"- Длинных тире (`—`) в `03_draft/`: {state.metrics.get('draft_em_dashes', 0)}",
        f"- Нормативные ссылки (раздел 2): {', '.join(state.metrics.get('norm_refs_declared', [])) or '–'}",
        f"- Сокращений в разделе 4 (все проверены на использование): {len(state.metrics.get('abbrs_declared', []))}",
        f"- Источников курсовой работы (`06_cw_outro.md`, все со ссылками в тексте): {state.metrics.get('cw_refs_count', 0)}",
        f"- Проверка `dist/coursework_final.docx`: {'выполнена' if state.metrics.get('docx_checked') else 'не выполнялась'}",
    ]
    if state.metrics.get("docx_checked"):
        lines.extend(
            [
                f"- Секций в `.docx`: {state.metrics.get('docx_sections')}",
                f"- Поле оглавления Word: `{state.metrics.get('docx_toc_field')}` (`updateFields={state.metrics.get('docx_update_fields')}`, заголовков `Heading 1/2`: {state.metrics.get('docx_heading_1_2_count')})",
                f"- Нативная OOXML-разрядка `<w:spacing>` проверена на словах: {', '.join(state.metrics.get('docx_native_spaced_words', []))}",
                f"- Логотип РСТ в архиве `.docx`: {state.metrics.get('docx_has_media')}",
                f"- Метаданные `.docx`: author=`{state.metrics.get('docx_author')}`, last_modified_by=`{state.metrics.get('docx_last_modified_by')}`, comments=`{state.metrics.get('docx_comments')}`",
                f"- Длинных тире (`—`) в `.docx`: {state.metrics.get('docx_em_dashes', 0)}",
                f"- Абзацев верхнего уровня / всего таблиц (включая вложенные таблицы форм): {state.metrics.get('docx_paragraphs')} / {state.metrics.get('docx_tables')}",
            ]
        )

    lines.append("")
    lines.append("## Перечень замечаний")
    lines.append("")
    if not state.issues:
        lines.append("Замечаний не выявлено.")
    else:
        lines.append("| Уровень | Область | Правило | Описание |")
        lines.append("|---|---|---|---|")
        for iss in state.issues:
            msg = iss.message.replace("|", "\\|")
            lines.append(f"| {iss.severity} | {iss.scope} | {iss.rule} | {msg} |")

    REPORT_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    rules = json.loads(STYLE_RULES_PATH.read_text(encoding="utf-8"))
    state = AuditState()
    lint_drafts(state, rules)
    if "--drafts-only" not in sys.argv[1:]:
        lint_docx(state, rules)
    write_report(state)

    errors = [i for i in state.issues if i.severity == "ERROR"]
    warns = [i for i in state.issues if i.severity == "WARN"]
    print(f"Normocontrol finished: {len(errors)} ERROR(s), {len(warns)} WARN(s).")
    for iss in state.issues:
        print(f"  [{iss.severity}] {iss.scope} ({iss.rule}): {iss.message}")
    print(f"Report saved to {REPORT_PATH.relative_to(ROOT).as_posix()}")
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
