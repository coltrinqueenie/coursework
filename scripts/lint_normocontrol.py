#!/usr/bin/env python3
"""Automated normocontrol linter for 03_draft/*.md and dist/coursework_final.docx.

Checks compliance with ГОСТ Р 1.5-2012, 01_context/style_rules.json, and AGENTS.md.
Writes report to dist/normocontrol_report.md.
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
    """Return sorting key per ГОСТ Р 1.5-2012:
    group 0: ГОСТ (interstate)
    group 1: ГОСТ Р (national)
    group 2: ОК / МК (classifiers)
    group 3: СП (codes of practice)
    """
    d = designation.strip()
    if d.startswith("ГОСТ Р "):
        grp = 1
        num_part = d[len("ГОСТ Р "):]
    elif d.startswith("ГОСТ "):
        grp = 0
        num_part = d[len("ГОСТ "):]
    elif d.startswith(("ОК ", "МК ")):
        grp = 2
        num_part = d[3:]
    elif d.startswith("СП "):
        grp = 3
        num_part = d[3:]
    else:
        grp = 4
        num_part = d
    # Take registration number before '-' or '–'
    reg = re.split(r"[-–—\s]", num_part, maxsplit=1)[0]
    nums = tuple(int(x) for x in re.findall(r"\d+", reg))
    return (grp, nums, d)


def base_gost_id(designation: str) -> str:
    """Normalize 'ГОСТ Р 2.105-2019' -> 'ГОСТ Р 2.105'."""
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
    all_std_body_text = ""
    norm_refs_declared: list[str] = []
    biblio_declared: set[str] = set()
    biblio_cited_in_std: set[str] = set()
    gost_cited_in_main: set[str] = set()

    for path in draft_files:
        fname = path.name
        raw = path.read_text(encoding="utf-8")
        clean = strip_html_comments(raw)
        lines = clean.splitlines()

        is_std_file = fname.startswith(("01_", "02_", "03_", "04_", "05_"))
        is_std_prose = fname.startswith(("02_", "03_", "04_"))
        is_main_content = fname.startswith(("03_", "04_"))

        # 1. Forbidden markers
        for marker in forbidden_markers:
            if marker in clean:
                state.error(fname, "forbidden_marker", f"Обнаружен незаполненный маркер: {marker}")

        # 2. Em-dash check
        em_count = clean.count("—")
        em_dash_total += em_count
        if em_count > 0:
            line_nums = [i + 1 for i, l in enumerate(lines) if "—" in l]
            state.error(
                fname,
                "em_dash",
                f"Обнаружено длинных тире '—': {em_count} (строки: {line_nums[:10]})",
            )

        # 3. AI clichés check
        lower_clean = clean.lower()
        for phrase in cliches:
            if phrase in lower_clean:
                state.error(fname, "ai_cliche", f"Обнаружен нежелательный штамп: «{phrase}»")

        # 4. Signature block forbidden check
        for sig in sig_forbidden:
            if sig in lower_clean:
                state.error(fname, "signature_block", f"Обнаружен запрещённый элемент блока подписей: «{sig}»")

        # 5. Line-by-line structural checks
        in_table = False
        for idx, line in enumerate(lines, start=1):
            stripped = line.strip()
            is_table_row = stripped.startswith("|") and stripped.endswith("|")

            # Table header № п/п check
            if is_table_row:
                if re.search(r"\|\s*(?:№\s*п/п|номер\s+по\s+порядку)\s*\|", stripped, re.IGNORECASE):
                    state.error(fname, "table_row_num_col", f"Строка {idx}: запрещённая графа «№ п/п» в таблице.")
                in_table = True
                continue
            else:
                in_table = False

            # Bold-lead list items in standard files
            if is_std_file and re.match(r"^-\s+\*\*[^*]+\*\*", stripped):
                state.error(
                    fname,
                    "bold_list_item",
                    f"Строка {idx}: маркдаун-жирность в начале пункта перечисления ({stripped[:60]}).",
                )

            # Forbidden inline chars % and № in standard body prose
            if is_std_prose and stripped:
                # Ignore code fences or table captions if needed; % and № forbidden in prose
                if "%" in stripped:
                    state.error(fname, "forbidden_percent", f"Строка {idx}: символ '%' в тексте стандарта ({stripped[:70]}).")
                if "№" in stripped:
                    state.error(fname, "forbidden_numero", f"Строка {idx}: символ '№' в тексте стандарта ({stripped[:70]}).")

            # Headings in standard body
            if is_std_prose and stripped.startswith("#"):
                h_text = re.sub(r"^#+\s*", "", stripped).strip()
                # Check dot after number: e.g. "1. Область" or "6.1. Общая"
                if re.match(r"^\d+(?:\.\d+)*\.\s+", h_text):
                    state.error(fname, "heading_dot_after_num", f"Строка {idx}: точка после номера заголовка ({h_text}).")
                # Check trailing dot
                if h_text.endswith("."):
                    state.error(fname, "heading_trailing_dot", f"Строка {idx}: точка в конце заголовка ({h_text}).")
                # Check depth <= 4
                m_num = re.match(r"^(\d+(?:\.\d+)*)\s+", h_text)
                if m_num:
                    depth = len(m_num.group(1).split("."))
                    if depth > 4:
                        state.error(fname, "heading_depth", f"Строка {idx}: глубина нумерации > 4 ({h_text}).")

            # Table / Figure captions
            if re.match(r"^(?:Т\s*а\s*б\s*л\s*и\s*ц\s*а|Таблица)\s+[А-ЯA-Z0-9]", stripped):
                if stripped.endswith("."):
                    state.error(fname, "table_caption_dot", f"Строка {idx}: точка в конце названия таблицы ({stripped}).")
                if not stripped.startswith("Т а б л и ц а "):
                    state.error(fname, "table_caption_spacing", f"Строка {idx}: слово «Таблица» должно быть вразрядку ({stripped}).")
            if re.match(r"^Рисунок\s+[А-ЯA-Z0-9]", stripped):
                if stripped.endswith("."):
                    state.error(fname, "figure_caption_dot", f"Строка {idx}: точка в конце названия рисунка ({stripped}).")

            # TOC check in 01_std_frontmatter.md: no page numbers in Содержание
            if fname == "01_std_frontmatter.md":
                if re.search(r"\.{3,}\s*\d*\s*$", stripped):
                    state.error(fname, "toc_dots_or_pages", f"Строка {idx}: отточие/номера страниц в содержании проекта ({stripped}).")

        # Collect references for cross-checking
        if fname == "02_std_scope_refs_terms.md":
            # Extract section 2 lines up to section 3
            m_sec2 = re.search(
                r"^##\s+2\s+Нормативные\s+ссылки\s*$(.*?)^##\s+3\s+",
                clean,
                flags=re.MULTILINE | re.DOTALL,
            )
            if m_sec2:
                sec2_body = m_sec2.group(1)
                for l in sec2_body.splitlines():
                    ls = l.strip()
                    m_ref = re.match(r"^((?:ГОСТ(?:\s+Р)?|ОК|МК|СП)\s+[^\s]+)", ls)
                    if m_ref:
                        norm_refs_declared.append(m_ref.group(1))
                # Check ordering
                sorted_refs = sorted(norm_refs_declared, key=parse_gost_sort_key)
                if norm_refs_declared != sorted_refs:
                    state.error(
                        fname,
                        "norm_refs_order",
                        f"Нарушен порядок в разделе 2: {norm_refs_declared} != {sorted_refs}",
                    )
                # Check ГОСТ Р 1.5 is NOT in section 2
                for r in norm_refs_declared:
                    if r.startswith("ГОСТ Р 1.5"):
                        state.error(fname, "gost_1_5_in_sec2", "ГОСТ Р 1.5-2012 не должен входить в раздел «2 Нормативные ссылки».")

        if is_std_prose:
            all_std_body_text += "\n" + clean
            for m_b in re.finditer(r"\[(\d+)\]", clean):
                biblio_cited_in_std.add(m_b.group(1))

        if is_main_content:
            for m_g in re.finditer(r"ГОСТ(?:\s+Р)?\s+\d+(?:\.\d+)*(?:-\d{2,4})?", clean):
                gost_cited_in_main.add(base_gost_id(m_g.group(0)))

        if fname == "05_std_biblio_data.md":
            for m_b in re.finditer(r"^\[(\d+)\]\s+", clean, flags=re.MULTILINE):
                biblio_declared.add(m_b.group(1))

    state.metrics["draft_em_dashes"] = em_dash_total
    state.metrics["norm_refs_declared"] = norm_refs_declared
    state.metrics["gost_cited_in_main"] = sorted(gost_cited_in_main)
    state.metrics["biblio_declared"] = sorted(biblio_declared)
    state.metrics["biblio_cited_in_std"] = sorted(biblio_cited_in_std)

    # Cross-check Section 2 vs Sections 5-8 & Appendix A (only when main files exist)
    has_main = any(p.name.startswith("03_std_main_") for p in draft_files)
    if norm_refs_declared and has_main:
        declared_bases = {base_gost_id(r) for r in norm_refs_declared}
        unused_refs = declared_bases - gost_cited_in_main
        undeclared_refs = gost_cited_in_main - declared_bases
        for u in sorted(unused_refs):
            state.error("cross_ref", "unused_norm_ref", f"Стандарт из раздела 2 не упомянут в разделах 5–8/приложении: {u}")
        for u in sorted(undeclared_refs):
            state.error("cross_ref", "undeclared_norm_ref", f"Стандарт упомянут в тексте, но отсутствует в разделе 2: {u}")

    # Cross-check Bibliography vs [N] citations in standard
    if any(p.name == "05_std_biblio_data.md" for p in draft_files):
        missing_bib = biblio_cited_in_std - biblio_declared
        unused_bib = biblio_declared - biblio_cited_in_std
        for m in sorted(missing_bib):
            state.error("cross_ref", "missing_biblio_entry", f"Ссылка [{m}] в стандарте отсутствует в элементе «Библиография».")
        for u in sorted(unused_bib):
            state.error("cross_ref", "unused_biblio_entry", f"Элемент [{u}] в «Библиографии» не имеет ссылки в тексте стандарта.")


def lint_docx(state: AuditState, rules: dict[str, Any]) -> None:
    if not DOCX_PATH.exists():
        state.metrics["docx_checked"] = False
        return

    import docx
    from docx.oxml.ns import qn

    state.metrics["docx_checked"] = True
    doc = docx.Document(str(DOCX_PATH))

    # 1. Core properties
    cp = doc.core_properties
    expected_cp = rules.get("meta", {}).get("core_properties", {})
    exp_author = expected_cp.get("author", "Таланов А. С.")
    exp_mod = expected_cp.get("last_modified_by", "Таланов А. С.")
    state.metrics["docx_author"] = cp.author
    state.metrics["docx_last_modified_by"] = cp.last_modified_by
    state.metrics["docx_comments"] = cp.comments

    if cp.author != exp_author:
        state.error("docx_meta", "author", f"Неверный автор документа: «{cp.author}» (ожидалось «{exp_author}»).")
    if cp.last_modified_by != exp_mod:
        state.error("docx_meta", "last_modified_by", f"Неверный last_modified_by: «{cp.last_modified_by}» (ожидалось «{exp_mod}»).")
    if cp.comments:
        state.error("docx_meta", "comments", f"Поле comments должно быть пустым, сейчас: «{cp.comments}».")

    # Check zip metadata XML for python-docx traces and RST logo
    with zipfile.ZipFile(DOCX_PATH, "r") as zf:
        names = zf.namelist()
        has_logo = any(n.startswith("word/media/") for n in names)
        state.metrics["docx_has_media"] = has_logo
        if not has_logo:
            state.error("docx_media", "missing_logo", "В итоговом .docx отсутствует изображение логотипа РСТ (word/media/).")
        for prop_file in ("docProps/core.xml", "docProps/app.xml"):
            if prop_file in names:
                xml_txt = zf.read(prop_file).decode("utf-8", errors="ignore")
                if "python-docx" in xml_txt.lower():
                    state.error("docx_meta", "python_docx_trace", f"В {prop_file} найдено упоминание python-docx.")

    # 2. Sections: margins, headers, page numbering
    margins_cfg = rules.get("page_setup", {}).get("margins_mm", {})
    min_l = margins_cfg.get("min_left", 20.0)
    min_r = margins_cfg.get("min_right", 10.0)
    min_t = margins_cfg.get("min_top", 20.0)
    min_b = margins_cfg.get("min_bottom", 20.0)

    has_roman_ii = False
    has_arabic_1 = False
    has_draft_header = False

    for i, sec in enumerate(doc.sections):
        lm = round(sec.left_margin.mm, 2)
        rm = round(sec.right_margin.mm, 2)
        tm = round(sec.top_margin.mm, 2)
        bm = round(sec.bottom_margin.mm, 2)
        if lm < min_l - 0.1 or rm < min_r - 0.1 or tm < min_t - 0.1 or bm < min_b - 0.1:
            state.error("docx_layout", "margins", f"Секция {i}: поля (L={lm}, R={rm}, T={tm}, B={bm} мм) нарушают минимум ГОСТ Р 1.5.")

        pgNum = sec._sectPr.find(qn("w:pgNumType"))
        if pgNum is not None:
            fmt = pgNum.get(qn("w:fmt"))
            start = pgNum.get(qn("w:start"))
            if fmt == "upperRoman" and start == "2":
                has_roman_ii = True
            if fmt == "decimal" and start == "1":
                has_arabic_1 = True

        hdr_text = " ".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip()).replace("\u00A0", " ")
        if "ГОСТ Р" in hdr_text and "проект, первая редакция" in hdr_text.lower():
            has_draft_header = True

    state.metrics["docx_sections"] = len(doc.sections)
    state.metrics["docx_roman_ii"] = has_roman_ii
    state.metrics["docx_arabic_1"] = has_arabic_1
    state.metrics["docx_draft_header"] = has_draft_header

    if not has_roman_ii:
        state.error("docx_layout", "roman_numbering", "Не найдена секция с римской нумерацией начиная с II (Предисловие/Содержание/Введение).")
    if not has_arabic_1:
        state.error("docx_layout", "arabic_numbering", "Не найдена секция с арабской нумерацией начиная с 1 (основная часть проекта).")
    if not has_draft_header:
        state.error("docx_layout", "header", "В колонтитулах проекта не найден текст «ГОСТ Р» / «(проект, первая редакция)».")

    # 3. Full text & font & table checks in DOCX
    docx_em_dashes = 0
    bad_fonts: set[str] = set()
    sig_forbidden = [
        "руководитель организации-разработчика",
        "личная подпись",
        "соисполнители",
        "руководитель разработки",
    ]
    cliches = [c.lower() for c in rules.get("lint_rules", {}).get("forbidden_cliches", [])]

    all_texts: list[str] = []
    for p in doc.paragraphs:
        t = p.text
        all_texts.append(t)
        docx_em_dashes += t.count("—")
        for r in p.runs:
            if r.text.strip() and r.font.name and r.font.name not in ("Times New Roman", "Symbol"):
                bad_fonts.add(r.font.name)

    for t_idx, tbl in enumerate(doc.tables):
        for r_idx, row in enumerate(tbl.rows):
            for cell in row.cells:
                ct = cell.text
                all_texts.append(ct)
                docx_em_dashes += ct.count("—")
                if r_idx == 0 and re.match(r"^(?:№\s*п/п|номер\s+по\s+порядку)$", ct.strip(), re.IGNORECASE):
                    state.error("docx_table", "row_num_col", f"Таблица {t_idx}: найдена запрещённая графа «№ п/п».")
                # Skip font check on preserved RST title table (table 0) if desired, else check all
                if t_idx > 0:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            if r.text.strip() and r.font.name and r.font.name not in ("Times New Roman", "Symbol"):
                                bad_fonts.add(r.font.name)

    for sec in doc.sections:
        for p in list(sec.header.paragraphs) + list(sec.footer.paragraphs):
            docx_em_dashes += p.text.count("—")

    full_docx_text = "\n".join(all_texts)
    lower_full = full_docx_text.lower()

    state.metrics["docx_em_dashes"] = docx_em_dashes
    if docx_em_dashes > 0:
        state.error("docx_text", "em_dash", f"В итоговом .docx найдено длинных тире '—': {docx_em_dashes}.")

    for marker in ("[MISSING_SOURCE", "[TODO"):
        if marker in full_docx_text:
            state.error("docx_text", "forbidden_marker", f"В итоговом .docx найден маркер {marker}.")

    for sig in sig_forbidden:
        if sig in lower_full:
            state.error("docx_text", "signature_block", f"В итоговом .docx обнаружен текст блока подписей: «{sig}».")

    for phrase in cliches:
        if phrase in lower_full:
            state.error("docx_text", "ai_cliche", f"В итоговом .docx обнаружен штамп: «{phrase}».")

    if bad_fonts:
        state.error("docx_font", "non_tnr_font", f"В тексте .docx обнаружены шрифты, отличные от Times New Roman: {sorted(bad_fonts)}.")

    state.metrics["docx_paragraphs"] = len(doc.paragraphs)
    state.metrics["docx_tables"] = len(doc.tables)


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
        f"- Нормативные ссылки (раздел 2): {', '.join(state.metrics.get('norm_refs_declared', [])) or '—'}",
        f"- Проверка `dist/coursework_final.docx`: {'выполнена' if state.metrics.get('docx_checked') else 'не выполнялась (файл ещё не собран)'}",
    ]
    if state.metrics.get("docx_checked"):
        lines.extend(
            [
                f"- Секций в `.docx`: {state.metrics.get('docx_sections')}",
                f"- Римская нумерация с II / Арабская с 1 / Колонтитул проекта: "
                f"{state.metrics.get('docx_roman_ii')} / {state.metrics.get('docx_arabic_1')} / {state.metrics.get('docx_draft_header')}",
                f"- Логотип РСТ в архиве `.docx`: {state.metrics.get('docx_has_media')}",
                f"- Метаданные `.docx`: author=`{state.metrics.get('docx_author')}`, "
                f"last_modified_by=`{state.metrics.get('docx_last_modified_by')}`, "
                f"comments=`{state.metrics.get('docx_comments')}`",
                f"- Длинных тире (`—`) в `.docx`: {state.metrics.get('docx_em_dashes', 0)}",
                f"- Абзацев / таблиц в `.docx`: {state.metrics.get('docx_paragraphs')} / {state.metrics.get('docx_tables')}",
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
