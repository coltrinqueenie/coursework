#!/usr/bin/env python3
"""Convert all raw .docx and .pdf files from 00_raw/guidelines and 00_raw/sources
into clean Markdown files in 02_sources/parsed/ with <!-- page: N --> markers.

00_raw/ is strictly READ-ONLY.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

# Ensure UTF-8 output on Windows consoles
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "00_raw"
PARSED_DIR = ROOT / "02_sources" / "parsed"
REPORT_PATH = ROOT / "02_sources" / "parse_report.json"


def choose_slug(path: Path) -> str:
    name = path.name
    lower = name.lower()
    if "му к выполнению" in lower:
        return "guidelines_mu"
    if "этапы курсовой" in lower:
        return "guidelines_stages"
    if "технология разработки нтд" in lower or "источники" in lower:
        return "src_ntd_sources"
    if "15.016" in lower:
        return "src_gost_15_016_2016"
    if "19.201" in lower:
        return "src_gost_19_201_78"
    if "34.602" in lower:
        return "src_gost_34_602_2020"
    if "1.5-2012" in lower:
        return "src_gost_r_1_5_2012"
    if "2.105-2019" in lower:
        return "src_gost_r_2_105_2019"
    # Fallback slug
    base = re.sub(r"[^0-9a-zA-Zа-яА-ЯёЁ]+", "_", path.stem).strip("_")
    prefix = "guidelines" if "guidelines" in path.parts else "src"
    return f"{prefix}_{base[:48]}"


def _escape_md_cell(text: str) -> str:
    text = re.sub(r"\s+", " ", text.strip())
    return text.replace("|", "\\|")


def _extract_cell_text(cell: Any) -> str:
    """Extract text from a docx table cell, including any nested tables."""
    from docx.oxml.ns import qn

    parts: list[str] = []
    for child in cell._tc.iterchildren():
        if child.tag == qn("w:p"):
            # Collect all w:t inside this paragraph, avoiding mc:Fallback duplication
            t_parts: list[str] = []
            for el in child.iter():
                if el.tag == qn("w:t") and el.text:
                    # Skip text inside mc:Fallback
                    anc = el.getparent()
                    in_fallback = False
                    while anc is not None and anc is not child:
                        if anc.tag.endswith("}Fallback"):
                            in_fallback = True
                            break
                        anc = anc.getparent()
                    if not in_fallback:
                        t_parts.append(el.text)
            txt = "".join(t_parts).strip()
            if txt:
                parts.append(txt)
        elif child.tag == qn("w:tbl"):
            from docx.table import Table

            nested = Table(child, cell._parent)
            for nrow in nested.rows:
                row_txt = " ".join(_extract_cell_text(nc) for nc in nrow.cells).strip()
                if row_txt:
                    parts.append(row_txt)
    return _escape_md_cell(" ".join(parts))


def extract_docx_to_markdown(path: Path) -> tuple[str, dict[str, Any]]:
    import docx
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(str(path))
    lines: list[str] = [
        f"<!-- source_file: {path.relative_to(ROOT).as_posix()} -->",
        f"# {path.stem}",
        "",
        "<!-- page: 1 -->",
        "",
    ]

    page_num = 1
    para_count = 0
    table_count = 0

    for child in doc.element.body.iterchildren():
        tag = child.tag
        if tag == qn("w:p"):
            para = Paragraph(child, doc)
            # Check for explicit or rendered page breaks inside runs
            has_page_break_before = False
            pPr = child.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None:
                has_page_break_before = True

            if has_page_break_before:
                page_num += 1
                lines.append("")
                lines.append(f"<!-- page: {page_num} -->")
                lines.append("")

            # Check for page breaks inside runs
            breaks_in_para = 0
            for elem in child.iter():
                if elem.tag == qn("w:br") and elem.get(qn("w:type")) == "page":
                    breaks_in_para += 1
                elif elem.tag == qn("w:lastRenderedPageBreak"):
                    breaks_in_para += 1

            text = para.text.strip()
            if text:
                para_count += 1
                style_name = (para.style.name if para.style else "") or ""
                if style_name.startswith("Heading "):
                    try:
                        lvl = min(6, max(2, int(style_name.split()[-1]) + 1))
                    except ValueError:
                        lvl = 2
                    lines.append(f"{'#' * lvl} {text}")
                elif style_name.startswith("Заголовок "):
                    try:
                        lvl = min(6, max(2, int(style_name.split()[-1]) + 1))
                    except ValueError:
                        lvl = 2
                    lines.append(f"{'#' * lvl} {text}")
                else:
                    lines.append(text)
                lines.append("")

            for _ in range(breaks_in_para):
                page_num += 1
                lines.append(f"<!-- page: {page_num} -->")
                lines.append("")

        elif tag == qn("w:tbl"):
            tbl = Table(child, doc)
            table_count += 1
            rows_data: list[list[str]] = []
            for row in tbl.rows:
                row_cells = [_extract_cell_text(cell) for cell in row.cells]
                rows_data.append(row_cells)
            if rows_data:
                max_cols = max(len(r) for r in rows_data)
                norm_rows = [r + [""] * (max_cols - len(r)) for r in rows_data]
                header = norm_rows[0]
                lines.append("| " + " | ".join(header) + " |")
                lines.append("| " + " | ".join(["---"] * max_cols) + " |")
                for r in norm_rows[1:]:
                    lines.append("| " + " | ".join(r) + " |")
                lines.append("")

    content = "\n".join(lines).strip() + "\n"
    plain_chars = len(re.sub(r"\s+", "", content))
    stats = {
        "source": path.relative_to(ROOT).as_posix(),
        "type": "docx",
        "pages_estimated": page_num,
        "paragraphs": para_count,
        "tables": table_count,
        "total_chars": len(content),
        "non_ws_chars": plain_chars,
        "is_scan_blocker": False,
        "extractor": "python-docx",
    }
    return content, stats


def extract_pdf_to_markdown(path: Path) -> tuple[str, dict[str, Any]]:
    extractor = None
    pages_text: list[str] = []

    # Try PyMuPDF + pymupdf4llm first, fall back to pymupdf, then pypdf
    try:
        import pymupdf4llm  # type: ignore
        import pymupdf  # type: ignore

        doc = pymupdf.open(str(path))
        chunks = pymupdf4llm.to_markdown(doc, page_chunks=True, show_progress=False)
        for ch in chunks:
            pages_text.append((ch.get("text") or "").strip())
        doc.close()
        extractor = "pymupdf4llm"
    except Exception:
        try:
            import pymupdf  # type: ignore

            doc = pymupdf.open(str(path))
            for page in doc:
                pages_text.append((page.get_text("text") or "").strip())
            doc.close()
            extractor = "pymupdf"
        except Exception:
            from pypdf import PdfReader  # type: ignore

            reader = PdfReader(str(path))
            for page in reader.pages:
                pages_text.append((page.extract_text() or "").strip())
            extractor = "pypdf"

    lines: list[str] = [
        f"<!-- source_file: {path.relative_to(ROOT).as_posix()} -->",
        f"# {path.stem}",
        "",
    ]

    page_char_counts: list[int] = []
    for idx, ptext in enumerate(pages_text, start=1):
        lines.append(f"<!-- page: {idx} -->")
        lines.append("")
        if ptext:
            lines.append(ptext)
            lines.append("")
        page_char_counts.append(len(re.sub(r"\s+", "", ptext)))

    content = "\n".join(lines).strip() + "\n"
    total_pages = len(pages_text)
    total_text_chars = sum(len(t) for t in pages_text)
    total_non_ws = sum(page_char_counts)
    low_text_pages = sum(1 for c in page_char_counts if c < 50)
    avg_non_ws = (total_non_ws / total_pages) if total_pages else 0.0

    # Heuristic for scan without text layer
    is_scan_blocker = (
        total_pages == 0
        or total_non_ws < 200
        or (total_pages > 1 and avg_non_ws < 80)
        or (total_pages > 2 and low_text_pages / total_pages > 0.7)
    )

    stats = {
        "source": path.relative_to(ROOT).as_posix(),
        "type": "pdf",
        "pages": total_pages,
        "total_chars": total_text_chars,
        "non_ws_chars": total_non_ws,
        "avg_non_ws_per_page": round(avg_non_ws, 1),
        "low_text_pages": low_text_pages,
        "is_scan_blocker": is_scan_blocker,
        "extractor": extractor,
    }
    return content, stats


def main() -> int:
    docx_only = "--docx-only" in sys.argv[1:]
    PARSED_DIR.mkdir(parents=True, exist_ok=True)
    targets: list[Path] = []
    for sub in ("guidelines", "sources"):
        d = RAW_DIR / sub
        if d.exists():
            for p in sorted(d.iterdir()):
                if p.is_file() and p.suffix.lower() in {".docx", ".pdf"}:
                    if docx_only and p.suffix.lower() != ".docx":
                        continue
                    targets.append(p)

    existing_by_source: dict[str, dict[str, Any]] = {}
    if docx_only and REPORT_PATH.exists():
        prev = json.loads(REPORT_PATH.read_text(encoding="utf-8"))
        for item in prev.get("files", []):
            existing_by_source[item["source"]] = item

    results: list[dict[str, Any]] = []
    blockers: list[str] = []

    print(f"Found {len(targets)} raw files to convert.\n")
    for p in targets:
        slug = choose_slug(p)
        out_path = PARSED_DIR / f"{slug}.md"
        if p.suffix.lower() == ".docx":
            md, stats = extract_docx_to_markdown(p)
        else:
            md, stats = extract_pdf_to_markdown(p)

        out_path.write_text(md, encoding="utf-8")
        stats["output"] = out_path.relative_to(ROOT).as_posix()
        existing_by_source[stats["source"]] = stats
        results.append(stats)

        if stats.get("is_scan_blocker"):
            blockers.append(stats["source"])

        if stats["type"] == "pdf":
            status = "BLOCKER (SCAN / NO TEXT)" if stats["is_scan_blocker"] else "OK"
            print(
                f"[PDF]  {slug}.md | pages={stats['pages']:3d} | "
                f"chars={stats['total_chars']:7d} (non-ws={stats['non_ws_chars']:7d}, "
                f"avg/p={stats['avg_non_ws_per_page']:6.1f}, low_p={stats['low_text_pages']:2d}) | "
                f"via={stats['extractor']} | {status}"
            )
        else:
            print(
                f"[DOCX] {slug}.md | est_pages={stats['pages_estimated']:2d} | "
                f"paras={stats['paragraphs']:4d} | tables={stats['tables']:2d} | "
                f"chars={stats['total_chars']:7d} | OK"
            )

    if docx_only:
        final_files = sorted(existing_by_source.values(), key=lambda x: x["source"])
        final_blockers = [x["source"] for x in final_files if x.get("is_scan_blocker")]
    else:
        final_files = results
        final_blockers = blockers

    REPORT_PATH.parent.mkdir(parents=True, exist_ok=True)
    REPORT_PATH.write_text(
        json.dumps({"files": final_files, "scan_blockers": final_blockers}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    print(f"\nReport saved to {REPORT_PATH.relative_to(ROOT).as_posix()}")
    if final_blockers:
        print(f"WARNING: Scan blockers detected: {final_blockers}")
    else:
        print("All PDF files contain a valid text layer.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
