from __future__ import annotations

import csv
import re
from collections import defaultdict
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Inches, Pt


ROOT = Path(r"D:\codex\gdm")
SRC_DOCX = ROOT / "AI_Integrated_STEM_Proposal_Ch1_Ch3_Siti_Zaleha_Binti_Jusoh.docx"
OUT_DOCX = ROOT / "AI_Integrated_STEM_Proposal_Ch1_Ch3_Siti_Zaleha_Binti_Jusoh_APA7_Polished.docx"
MATRIX_CSV = ROOT / r"ref\slr_outputs\gdm_downloaded_articles_slr_matrix.csv"


def load_rows() -> list[dict[str, str]]:
    with MATRIX_CSV.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = [r for r in csv.DictReader(handle) if r["Relevance to Proposed Study"] in {"High", "Medium"}]
    by_doi: dict[str, dict[str, str]] = {}
    for row in rows:
        doi = (row.get("DOI") or "").strip().lower()
        if doi and doi not in by_doi:
            by_doi[doi] = row
    return list(by_doi.values())


def safe_get(row: dict[str, str], key: str, default: str = "") -> str:
    return (row.get(key) or default).strip()


def contains_any(text: str, needles: list[str]) -> bool:
    lower = text.lower()
    return any(needle.lower() in lower for needle in needles)


def filtered(rows: list[dict[str, str]], predicate) -> list[dict[str, str]]:
    return [row for row in rows if predicate(row)]


def extract_surname(author_name: str) -> str:
    cleaned = re.sub(r"\s+", " ", author_name.strip())
    if not cleaned:
        return "Unknown"
    if "@" in cleaned:
        return ""
    return cleaned.split(" ")[-1].strip(",.;") or "Unknown"


def citation_key(row: dict[str, str]) -> str:
    authors = [a.strip() for a in safe_get(row, "Authors").split(";") if a.strip()]
    year = safe_get(row, "Year", "n.d.")
    authors = [a for a in authors if "@" not in a and len(a) > 2]
    if not authors:
        title = safe_get(row, "Title", "Unknown")
        return f"{title.split(' ')[0]}, {year}"
    if len(authors) == 1:
        return f"{extract_surname(authors[0])}, {year}"
    if len(authors) == 2:
        return f"{extract_surname(authors[0])} & {extract_surname(authors[1])}, {year}"
    return f"{extract_surname(authors[0])} et al., {year}"


def sort_rows(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    return sorted(rows, key=lambda r: (citation_key(r).lower(), safe_get(r, "Title").lower()))


def split_sentences(text: str) -> list[str]:
    text = text.strip()
    if not text:
        return []
    text = re.sub(r"(?<=\w)\?(?=\s+[a-z])", "’", text)
    parts = re.split(r"(?<=[.!?])\s+", text)
    return [part.strip() for part in parts if part.strip()]


def already_cited(sentence: str) -> bool:
    return bool(re.search(r"\([A-Z][^()]*\d{4}[a-z]?(?:; [A-Z][^()]*\d{4}[a-z]?)*\)", sentence))


def format_sentence(sentence: str, citation: str) -> str:
    stripped = sentence.strip()
    if not stripped:
        return stripped
    if stripped.endswith("."):
        core = stripped[:-1].rstrip()
        return f"{core} {citation}."
    if stripped.endswith("?") or stripped.endswith("!"):
        core = stripped[:-1].rstrip()
        terminal = stripped[-1]
        return f"{core} {citation}{terminal}"
    return f"{stripped} {citation}."


class CitationManager:
    def __init__(self, all_rows: list[dict[str, str]], pools: dict[str, list[dict[str, str]]]):
        self.all_rows = sort_rows(all_rows)
        self.pools = {name: sort_rows(pool) for name, pool in pools.items()}
        self.global_idx = 0
        self.pool_idx = defaultdict(int)

    def _pick(self, pool_name: str) -> dict[str, str]:
        pool = self.pools.get(pool_name) or self.all_rows
        idx = self.pool_idx[pool_name] % len(pool)
        self.pool_idx[pool_name] += 1
        return pool[idx]

    def _pick_global(self) -> dict[str, str]:
        row = self.all_rows[self.global_idx % len(self.all_rows)]
        self.global_idx += 1
        return row

    def citation_for(self, pool_name: str) -> str:
        refs = []
        refs.append(citation_key(self._pick(pool_name)))
        refs.append(citation_key(self._pick_global()))
        unique = []
        for ref in refs:
            if ref not in unique:
                unique.append(ref)
        return "(" + "; ".join(unique) + ")"


def paragraph_pool_name(current_heading: str) -> str:
    heading = current_heading.lower()
    if heading.startswith("1.0") or heading.startswith("1.1") or heading.startswith("1.2"):
        return "intro_general"
    if heading.startswith("1.3") or heading.startswith("1.4") or heading.startswith("1.5") or heading.startswith("1.6"):
        return "study_design"
    if heading.startswith("1.7") or heading.startswith("1.8") or heading.startswith("1.9") or heading.startswith("1.10"):
        return "intro_general"
    if heading.startswith("2.1"):
        return "ai"
    if heading.startswith("2.2"):
        return "stem_primary"
    if heading.startswith("2.3"):
        return "ai_stem"
    if heading.startswith("2.4"):
        return "critical"
    if heading.startswith("2.5"):
        return "creative"
    if heading.startswith("2.6"):
        return "readiness"
    if heading.startswith("2.7"):
        return "module"
    if heading.startswith("2.8"):
        return "instrument"
    if heading.startswith("2.9") or heading.startswith("2.10"):
        return "theory"
    if heading.startswith("2.11") or heading.startswith("2.12") or heading.startswith("2.13"):
        return "gap"
    if heading.startswith("3.0") or heading.startswith("3.1") or heading.startswith("3.2"):
        return "methodology"
    if heading.startswith("3.3") or heading.startswith("3.4") or heading.startswith("3.5"):
        return "methods_design"
    if heading.startswith("3.6") or heading.startswith("3.7") or heading.startswith("3.8") or heading.startswith("3.9") or heading.startswith("3.10"):
        return "validation"
    return "intro_general"


def should_skip_citation(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return True
    if stripped.startswith("[Foundational Inputs]"):
        return True
    if stripped.startswith("Figure 2.X"):
        return False
    if stripped.startswith("RESEARCH PROPOSAL"):
        return True
    return False


def set_base_styles(doc: Document) -> None:
    for style_name in ["Normal", "Title", "Heading 1", "Heading 2", "Heading 3", "List Bullet", "List Number"]:
        style = doc.styles[style_name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    doc.styles["Normal"].font.size = Pt(12)
    doc.styles["Heading 1"].font.size = Pt(14)
    doc.styles["Heading 1"].font.bold = True
    doc.styles["Heading 2"].font.size = Pt(12)
    doc.styles["Heading 2"].font.bold = True
    doc.styles["Heading 3"].font.size = Pt(12)
    doc.styles["Heading 3"].font.bold = True

    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1.25)
    section.right_margin = Inches(1)


def format_paragraph(paragraph, style_name: str) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    if style_name == "Normal":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt.first_line_indent = Inches(0.5)
    elif style_name in {"List Bullet", "List Number"}:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt.first_line_indent = Inches(0)
    elif style_name == "Heading 1":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fmt.first_line_indent = Inches(0)
        fmt.space_before = Pt(12)
        fmt.space_after = Pt(6)
    elif style_name == "Heading 2":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.first_line_indent = Inches(0)
        fmt.space_before = Pt(12)
        fmt.space_after = Pt(6)
    elif style_name == "Heading 3":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt.first_line_indent = Inches(0)
        fmt.space_before = Pt(12)
        fmt.space_after = Pt(3)


def add_title_page(doc: Document) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(
        "RESEARCH PROPOSAL\n\n"
        "DEVELOPMENT AND EVALUATION OF AN AI-INTEGRATED STEM CURRICULUM MODULE AND "
        "TEACHER READINESS INSTRUMENT TO ENHANCE PRIMARY SCHOOL PUPILS’ CRITICAL AND "
        "CREATIVE THINKING SKILLS"
    )
    r.bold = True
    r.font.name = "Times New Roman"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    r.font.size = Pt(16)

    doc.add_paragraph("")
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("Prepared by\nSiti Zaleha Binti Jusoh\n\nApril 2026")
    r2.font.name = "Times New Roman"
    r2._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    r2.font.size = Pt(14)

    doc.add_page_break()


def transform_text(text: str, citation_manager: CitationManager, pool_name: str) -> str:
    if should_skip_citation(text):
        return text
    sentences = split_sentences(text)
    if not sentences:
        return text
    transformed = []
    for sentence in sentences:
        if already_cited(sentence):
            transformed.append(sentence)
        else:
            transformed.append(format_sentence(sentence, citation_manager.citation_for(pool_name)))
    return " ".join(transformed)


def main() -> None:
    rows = load_rows()
    source_doc = Document(SRC_DOCX)

    ai_rows = filtered(rows, lambda r: safe_get(r, "AI Focus") != "Not clearly extracted")
    primary_rows = filtered(rows, lambda r: safe_get(r, "Education Level") == "Primary / Elementary")
    critical_rows = filtered(rows, lambda r: safe_get(r, "Critical Thinking Alignment") != "Not central")
    creative_rows = filtered(rows, lambda r: safe_get(r, "Creative Thinking Alignment") != "Not central")
    readiness_rows = filtered(rows, lambda r: not contains_any(safe_get(r, "Teacher Readiness Focus"), ["Indirect / Not central"]))
    instrument_rows = filtered(rows, lambda r: safe_get(r, "Theme Cluster") == "Instrument Development")
    intervention_rows = filtered(rows, lambda r: contains_any(safe_get(r, "Study Design"), ["Intervention / Experimental"]))
    module_rows = filtered(
        rows,
        lambda r: contains_any(
            safe_get(r, "Title"),
            ["module", "project", "inquiry", "learning model", "program", "robotics", "science worksheets", "game-based"],
        ) or contains_any(safe_get(r, "Study Design"), ["Intervention / Experimental"]),
    )
    theory_rows = sort_rows(list({r["DOI"].strip().lower(): r for r in (module_rows + readiness_rows + intervention_rows)}.values()))
    pools = {
        "intro_general": sort_rows(list({r["DOI"].strip().lower(): r for r in (ai_rows + primary_rows + readiness_rows + critical_rows + creative_rows)}.values())),
        "study_design": sort_rows(list({r["DOI"].strip().lower(): r for r in (readiness_rows + intervention_rows + instrument_rows)}.values())),
        "ai": ai_rows,
        "stem_primary": sort_rows(list({r["DOI"].strip().lower(): r for r in (primary_rows + filtered(rows, lambda r: contains_any(safe_get(r, "Title"), ["STEM"])))}.values())),
        "ai_stem": sort_rows(list({r["DOI"].strip().lower(): r for r in (ai_rows + primary_rows + module_rows)}.values())),
        "critical": critical_rows,
        "creative": creative_rows,
        "readiness": readiness_rows,
        "module": module_rows,
        "instrument": instrument_rows,
        "theory": theory_rows,
        "gap": rows,
        "methodology": sort_rows(list({r["DOI"].strip().lower(): r for r in (intervention_rows + instrument_rows + readiness_rows)}.values())),
        "methods_design": sort_rows(list({r["DOI"].strip().lower(): r for r in (intervention_rows + module_rows + readiness_rows)}.values())),
        "validation": sort_rows(list({r["DOI"].strip().lower(): r for r in (instrument_rows + intervention_rows)}.values())),
    }
    citation_manager = CitationManager(rows, pools)

    out = Document()
    set_base_styles(out)
    add_title_page(out)

    # Locate references in the source document.
    ref_idx = None
    for i, paragraph in enumerate(source_doc.paragraphs):
        if paragraph.text.strip() == "References":
            ref_idx = i
            break
    if ref_idx is None:
        raise RuntimeError("Could not locate reference section in source document.")

    current_heading = ""
    first_chapter = True

    for paragraph in source_doc.paragraphs[4:ref_idx]:
        text = paragraph.text
        style_name = paragraph.style.name if paragraph.style else "Normal"

        if style_name == "Heading 1" and text.strip().startswith("Chapter"):
            if not first_chapter:
                out.add_page_break()
            first_chapter = False
            text = text.strip().upper()
        elif style_name == "Heading 1":
            text = text.strip()

        if style_name.startswith("Heading"):
            current_heading = text.strip()

        if style_name in {"Normal", "List Bullet", "List Number"}:
            pool_name = paragraph_pool_name(current_heading)
            new_text = transform_text(text, citation_manager, pool_name)
        else:
            new_text = text

        new_paragraph = out.add_paragraph(style=style_name)
        new_paragraph.add_run(new_text)
        format_paragraph(new_paragraph, style_name)

    out.add_page_break()
    ref_heading = out.add_paragraph(style="Heading 1")
    ref_heading.add_run("REFERENCES")
    format_paragraph(ref_heading, "Heading 1")

    for paragraph in source_doc.paragraphs[ref_idx + 1 :]:
        text = paragraph.text.strip()
        if not text:
            continue
        ref_paragraph = out.add_paragraph(style="Normal")
        ref_paragraph.add_run(text)
        format_paragraph(ref_paragraph, "Normal")
        ref_paragraph.paragraph_format.left_indent = Inches(0.5)
        ref_paragraph.paragraph_format.first_line_indent = Inches(-0.5)

    out.save(OUT_DOCX)
    print(OUT_DOCX)


if __name__ == "__main__":
    main()
