from __future__ import annotations

import csv
import json
import re
import urllib.parse
import urllib.request
from collections import Counter
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader


ROOT = Path(r"D:\codex\gdm\ref")
PDF_DIR = ROOT / "downloaded_articles" / "pdf"
REPORT_CSV = ROOT / "downloaded_articles" / "reports" / "download_report_20260405_124220.csv"
OUT_DIR = ROOT / "slr_outputs"
CACHE_PATH = OUT_DIR / "openalex_cache.json"
OUT_CSV = OUT_DIR / "gdm_downloaded_articles_slr_matrix.csv"
OUT_XLSX = OUT_DIR / "gdm_downloaded_articles_slr_matrix.xlsx"
OUT_MD = OUT_DIR / "gdm_downloaded_articles_slr_matrix_focused.md"
OUT_SUMMARY = OUT_DIR / "gdm_slr_overview.txt"

USER_AGENT = "CodexSLRBuilder/1.0"


COUNTRY_NAMES = [
    "Malaysia", "China", "Hong Kong", "Taiwan", "Indonesia", "Thailand", "Vietnam", "Singapore",
    "South Korea", "Korea", "Japan", "Pakistan", "India", "Turkey", "Türkiye", "Spain", "Estonia",
    "United Kingdom", "UK", "England", "Scotland", "Ireland", "United States", "USA", "Canada",
    "Australia", "New Zealand", "Germany", "France", "Netherlands", "Sweden", "Norway", "Finland",
    "Denmark", "Belgium", "Portugal", "Italy", "Austria", "Switzerland", "Poland", "Czech Republic",
    "Saudi Arabia", "United Arab Emirates", "UAE", "Qatar", "Oman", "Jordan", "Egypt", "South Africa",
    "Brazil", "Mexico",
]

COUNTRY_CODE_MAP = {
    "MY": "Malaysia", "CN": "China", "HK": "Hong Kong", "TW": "Taiwan", "ID": "Indonesia",
    "TH": "Thailand", "VN": "Vietnam", "SG": "Singapore", "KR": "South Korea", "JP": "Japan",
    "PK": "Pakistan", "IN": "India", "TR": "Turkey", "ES": "Spain", "EE": "Estonia",
    "GB": "United Kingdom", "IE": "Ireland", "US": "United States", "CA": "Canada",
    "AU": "Australia", "NZ": "New Zealand", "DE": "Germany", "FR": "France", "NL": "Netherlands",
    "SE": "Sweden", "NO": "Norway", "FI": "Finland", "DK": "Denmark", "BE": "Belgium",
    "PT": "Portugal", "IT": "Italy", "AT": "Austria", "CH": "Switzerland", "PL": "Poland",
    "CZ": "Czech Republic", "SA": "Saudi Arabia", "AE": "United Arab Emirates", "QA": "Qatar",
    "OM": "Oman", "JO": "Jordan", "EG": "Egypt", "ZA": "South Africa", "BR": "Brazil",
    "MX": "Mexico",
}


def ensure_dirs() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)


def normalize_space(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\x00", " ")).strip()


def load_cache() -> dict:
    if CACHE_PATH.exists():
        return json.loads(CACHE_PATH.read_text(encoding="utf-8"))
    return {}


def save_cache(cache: dict) -> None:
    CACHE_PATH.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")


def fetch_openalex(doi: str, cache: dict) -> dict:
    key = doi.lower().strip()
    if key in cache:
        return cache[key]
    url = "https://api.openalex.org/works/https://doi.org/" + urllib.parse.quote(doi, safe="")
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=35) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    cache[key] = data
    return data


def inverted_index_to_text(inv: dict | None) -> str:
    if not inv:
        return ""
    pairs = []
    for word, positions in inv.items():
        for pos in positions:
            pairs.append((pos, word))
    if not pairs:
        return ""
    pairs.sort(key=lambda x: x[0])
    return normalize_space(" ".join(word for _, word in pairs))


def safe_extract_pages(pdf_path: Path, max_pages: int = 3) -> tuple[int, str]:
    try:
        reader = PdfReader(str(pdf_path))
        page_count = len(reader.pages)
        parts = []
        for page in reader.pages[:max_pages]:
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                parts.append("")
        return page_count, "\n".join(parts)
    except Exception:
        return 0, ""


def extract_abstract(text: str) -> str:
    cleaned = text.replace("\x00", " ")
    patterns = [
        r"\bAbstract\b\s*(.+?)(?:\bKeywords?\b|\bIndex Terms\b|\bIntroduction\b|\b1\.\s*Introduction\b|\bI\.\s*Introduction\b)",
        r"\bABSTRACT\b\s*(.+?)(?:\bKEYWORDS?\b|\bINDEX TERMS\b|\bINTRODUCTION\b|\b1\.\s*INTRODUCTION\b|\bI\.\s*INTRODUCTION\b)",
    ]
    for pattern in patterns:
        match = re.search(pattern, cleaned, flags=re.IGNORECASE | re.DOTALL)
        if match:
            return normalize_space(match.group(1))[:2500]
    return normalize_space(cleaned)[:1800]


def split_sentences(text: str) -> list[str]:
    text = normalize_space(text)
    if not text:
        return []
    return [s.strip() for s in re.split(r"(?<=[.!?])\s+(?=[A-Z0-9])", text) if s.strip()]


def first_matching_sentence(text: str, cues: list[str]) -> str:
    for sentence in split_sentences(text):
        lower = sentence.lower()
        if any(cue in lower for cue in cues):
            return sentence[:900]
    return ""


def extract_sample_info(text: str) -> str:
    text = normalize_space(text)
    patterns = [
        r"\b(\d{1,4}(?:,\d{3})?)\s+(K-?12\s+teachers|teachers|pre-service teachers|preservice teachers|student teachers|students|pupils|children|participants|respondents|educators|principals|articles|studies|documents)\b",
        r"\bsample of\s+(\d{1,4}(?:,\d{3})?)\b",
        r"\brecruited\s+(\d{1,4}(?:,\d{3})?)\b",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return normalize_space(match.group(0))
    return "Not clearly extracted"


def detect_country(text: str, metadata: dict) -> str:
    for country in COUNTRY_NAMES:
        if re.search(rf"\b{re.escape(country)}\b", text, flags=re.IGNORECASE):
            return country
    codes = []
    for authorship in metadata.get("authorships", []) or []:
        for inst in authorship.get("institutions", []) or []:
            code = inst.get("country_code")
            if code and code not in codes:
                codes.append(code)
    if codes:
        mapped = [COUNTRY_CODE_MAP.get(code, code) for code in codes[:3]]
        return "; ".join(mapped)
    return "Not clearly extracted"


def detect_education_level(text: str) -> str:
    t = text.lower()
    if any(k in t for k in ["preschool", "early childhood", "kindergarten", "nursery"]):
        return "Early Childhood"
    if any(k in t for k in ["primary school", "elementary school", "elementary teachers", "primary education", "upper elementary"]):
        return "Primary / Elementary"
    if any(k in t for k in ["middle school", "junior high"]):
        return "Middle School"
    if any(k in t for k in ["secondary school", "high school", "secondary education"]):
        return "Secondary / High School"
    if any(k in t for k in ["k-12", "k12"]):
        return "K-12 / Mixed School"
    if any(k in t for k in ["pre-service teacher", "preservice teacher", "student teacher", "teacher education"]):
        return "Pre-service Teachers"
    if any(k in t for k in ["higher education", "university", "college", "undergraduate"]):
        return "Higher Education"
    if "teacher" in t:
        return "Teachers / Mixed"
    return "Not clearly extracted"


def detect_study_design(text: str, work_type: str) -> str:
    t = text.lower()
    labels = []
    if any(k in t for k in ["systematic review", "scoping review", "umbrella review", "literature review", "meta-analysis"]):
        labels.append("Review")
    if any(k in t for k in ["delphi", "scale development", "validation study", "confirmatory factor analysis", "rasch"]):
        labels.append("Instrument Development / Validation")
    if any(k in t for k in ["quasi-experimental", "experiment", "intervention", "pre-test", "post-test"]):
        labels.append("Intervention / Experimental")
    if any(k in t for k in ["mixed-method", "mixed methods"]):
        labels.append("Mixed Methods")
    if any(k in t for k in ["qualitative", "interview", "focus group", "case study"]):
        labels.append("Qualitative")
    if any(k in t for k in ["survey", "questionnaire", "cross-sectional", "correlational", "structural equation"]):
        labels.append("Quantitative")
    if not labels and work_type:
        labels.append(work_type.title())
    return "; ".join(dict.fromkeys(labels)) or "Not clearly extracted"


def detect_instruments_analysis(text: str) -> str:
    t = text.lower()
    found = []
    cue_map = {
        "Questionnaire / Survey": ["questionnaire", "survey"],
        "Interview": ["interview", "semi-structured interview"],
        "Observation": ["observation"],
        "Test / Task": ["test", "performance task", "task-based"],
        "Delphi": ["delphi"],
        "CFA": ["confirmatory factor analysis", "cfa"],
        "EFA": ["exploratory factor analysis", "efa"],
        "SEM": ["structural equation", "sem"],
        "Rasch": ["rasch"],
        "Regression": ["regression"],
        "ANOVA / ANCOVA": ["anova", "ancova", "manova"],
        "t-test": ["t-test", "t test"],
    }
    for label, cues in cue_map.items():
        if any(cue in t for cue in cues):
            found.append(label)
    return "; ".join(found) or "Not clearly extracted"


def detect_ai_focus(text: str) -> str:
    t = text.lower()
    if "generative ai" in t or "chatgpt" in t or "llm" in t:
        return "Generative AI"
    if "ai literacy" in t:
        return "AI Literacy"
    if "machine learning" in t or "learningml" in t:
        return "Machine Learning Education"
    if any(k in t for k in ["artificial intelligence competence", "ai competence", "taics", "ai competency"]):
        return "AI Competence"
    if any(k in t for k in ["readiness", "preparedness", "self-efficacy", "tpack", "attitudes toward ai"]):
        return "AI Readiness / Self-Efficacy"
    if "robot" in t or "robotics" in t:
        return "AI / Robotics Integration"
    if "artificial intelligence" in t or "ai education" in t:
        return "General AI in Education"
    return "Not clearly extracted"


def detect_stem_focus(text: str) -> str:
    t = text.lower()
    if "steam" in t:
        return "STEAM"
    if "stem" in t:
        return "STEM"
    if "mathematics" in t or "math" in t or "geometry" in t:
        return "Mathematics"
    if "science" in t:
        return "Science"
    if "engineering" in t:
        return "Engineering"
    if "technology education" in t:
        return "Technology Education"
    return "General Education / Non-specific"


def detect_readiness_focus(text: str) -> str:
    t = text.lower()
    labels = []
    if any(k in t for k in ["readiness", "preparedness"]):
        labels.append("Readiness")
    if "self-efficacy" in t:
        labels.append("Self-Efficacy")
    if "tpack" in t:
        labels.append("TPACK")
    if any(k in t for k in ["attitude", "perception", "belief"]):
        labels.append("Attitudes / Perceptions")
    if "competence" in t or "competency" in t:
        labels.append("Competence")
    if "professional development" in t:
        labels.append("Professional Development")
    return "; ".join(labels) or "Indirect / Not central"


def detect_thinking_alignment(text: str, kind: str) -> str:
    t = text.lower()
    if kind == "critical":
        if "critical thinking" in t:
            return "Direct"
        if any(k in t for k in ["higher-order thinking", "inquiry", "problem solving", "reasoning"]):
            return "Indirect"
    if kind == "creative":
        if "creative thinking" in t or "creativity" in t:
            return "Direct"
        if any(k in t for k in ["design thinking", "innovation", "divergent thinking"]):
            return "Indirect"
    return "Not central"


def build_theme_cluster(text: str, ai_focus: str, readiness_focus: str) -> str:
    t = text.lower()
    if "review" in t or "meta-analysis" in t or "systematic review" in t:
        return "Review / Synthesis"
    if "scale" in t or "validation" in t or "rasch" in t or "factor analysis" in t:
        return "Instrument Development"
    if "professional development" in t:
        return "Teacher Professional Development"
    if "critical thinking" in t and ("creative thinking" in t or "creativity" in t):
        return "Critical and Creative Thinking"
    if "critical thinking" in t:
        return "Critical Thinking"
    if "creative thinking" in t or "creativity" in t:
        return "Creative Thinking"
    if readiness_focus != "Indirect / Not central":
        return "Teacher Readiness / Competence"
    if ai_focus != "Not clearly extracted":
        return "AI Education / Integration"
    return "General Education Study"


def build_article_summary(abstract: str, pdf_text: str) -> str:
    source = abstract or pdf_text
    sentences = split_sentences(source)
    if not sentences:
        return "Summary not clearly extractable from the available text."
    chosen = []
    for sentence in sentences:
        chosen.append(sentence)
        if len(" ".join(chosen).split()) >= 40 or len(chosen) >= 2:
            break
    return " ".join(chosen)[:1000]


def build_key_findings(abstract: str, pdf_text: str) -> str:
    source = abstract or pdf_text
    found = first_matching_sentence(
        source,
        ["findings", "results", "showed", "indicated", "revealed", "improved", "significant", "contribute"],
    )
    return found or "Key findings not clearly extractable from the available text."


def build_limitations_gap(text: str, education_level: str, readiness_focus: str, critical: str, creative: str, stem_focus: str) -> str:
    gaps = []
    t = text.lower()
    if education_level not in {"Primary / Elementary", "K-12 / Mixed School"}:
        gaps.append("does not focus specifically on primary school implementation")
    if "teacher" not in t and readiness_focus == "Indirect / Not central":
        gaps.append("does not centre teacher readiness as a primary construct")
    if critical == "Not central":
        gaps.append("does not directly address critical thinking outcomes")
    if creative == "Not central":
        gaps.append("does not directly address creative thinking outcomes")
    if stem_focus not in {"STEM", "STEAM", "Science", "Mathematics", "Engineering", "Technology Education"}:
        gaps.append("is not clearly framed in STEM learning")
    if "module" not in t and "curriculum" not in t:
        gaps.append("does not provide a curriculum module perspective")
    return "; ".join(gaps[:4]) or "closely aligned but still requires adaptation to the proposed integrated module and instrument context"


def relevance_score(education_level: str, stem_focus: str, readiness_focus: str, critical: str, creative: str, ai_focus: str, text: str) -> tuple[str, str]:
    score = 0
    reasons = []
    if education_level in {"Primary / Elementary", "K-12 / Mixed School"}:
        score += 2
        reasons.append("targets primary or school-level learners/teachers")
    if stem_focus in {"STEM", "STEAM", "Science", "Mathematics", "Engineering", "Technology Education"}:
        score += 2
        reasons.append("is situated in STEM-related education")
    if readiness_focus != "Indirect / Not central":
        score += 2
        reasons.append("addresses teacher readiness or a closely related construct")
    if critical == "Direct":
        score += 2
        reasons.append("directly addresses critical thinking")
    elif critical == "Indirect":
        score += 1
    if creative == "Direct":
        score += 2
        reasons.append("directly addresses creative thinking")
    elif creative == "Indirect":
        score += 1
    if ai_focus != "Not clearly extracted":
        score += 2
        reasons.append("directly engages with AI in education")
    if "module" in text.lower() or "curriculum" in text.lower():
        score += 1
        reasons.append("has curriculum or module relevance")

    if score >= 8:
        return "High", "; ".join(reasons[:4])
    if score >= 5:
        return "Medium", "; ".join(reasons[:4])
    return "Low", "; ".join(reasons[:4]) if reasons else "only indirectly related to the proposed study"


def style_workbook(path: Path) -> None:
    wb = load_workbook(path)
    fills = {
        "header": PatternFill("solid", fgColor="D9EAF7"),
        "focused": PatternFill("solid", fgColor="EAF4E2"),
    }
    fonts = {
        "header": Font(bold=True, name="Times New Roman", size=11),
        "body": Font(name="Times New Roman", size=10),
    }
    wrap = Alignment(wrap_text=True, vertical="top")
    widths = {
        "A": 8, "B": 24, "C": 8, "D": 42, "E": 28, "F": 16, "G": 18, "H": 18, "I": 18, "J": 24,
        "K": 18, "L": 22, "M": 22, "N": 18, "O": 18, "P": 22, "Q": 18, "R": 18, "S": 20,
        "T": 48, "U": 42, "V": 48, "W": 14, "X": 24, "Y": 34,
    }
    for ws in wb.worksheets:
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
        for cell in ws[1]:
            cell.fill = fills["header"]
            cell.font = fonts["header"]
            cell.alignment = wrap
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = fonts["body"]
                cell.alignment = wrap
        ws.freeze_panes = "A2"
    if "Focused" in wb.sheetnames:
        ws = wb["Focused"]
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.fill = fills["focused"]
    wb.save(path)


def write_markdown(df: pd.DataFrame, path: Path) -> None:
    cols = list(df.columns)
    lines = ["| " + " | ".join(cols) + " |", "|" + "|".join(["---"] * len(cols)) + "|"]
    for _, row in df.iterrows():
        vals = []
        for col in cols:
            value = "" if pd.isna(row[col]) else str(row[col])
            vals.append(value.replace("\n", " ").replace("|", "/"))
        lines.append("| " + " | ".join(vals) + " |")
    path.write_text("\n".join(lines), encoding="utf-8")


def build_matrix() -> pd.DataFrame:
    ensure_dirs()
    cache = load_cache()
    report_df = pd.read_csv(REPORT_CSV)
    report_df = report_df[report_df["Status"] == "downloaded_pdf"].copy()
    rows = []

    for idx, report_row in enumerate(report_df.itertuples(index=False), start=1):
        doi = str(report_row.DOI).strip()
        pdf_file = Path(str(report_row.LocalFile))
        page_count, pdf_text = safe_extract_pages(pdf_file)
        pdf_text_clean = normalize_space(pdf_text)
        local_abstract = extract_abstract(pdf_text)
        metadata = {}
        try:
            metadata = fetch_openalex(doi, cache)
        except Exception:
            metadata = {}

        meta_abstract = inverted_index_to_text(metadata.get("abstract_inverted_index"))
        abstract = meta_abstract or local_abstract
        title = metadata.get("title") or str(report_row.Title).strip()
        authors = "; ".join(
            auth.get("author", {}).get("display_name", "")
            for auth in (metadata.get("authorships") or [])
            if auth.get("author", {}).get("display_name")
        ) or "Not clearly extracted"
        year = metadata.get("publication_year") or ""
        source = ((metadata.get("primary_location") or {}).get("source") or {}).get("display_name") or "Not clearly extracted"
        work_type = metadata.get("type") or "Not clearly extracted"

        combined = "\n".join(filter(None, [title, abstract, pdf_text_clean[:6000]]))
        country = detect_country(combined, metadata)
        education_level = detect_education_level(combined)
        study_design = detect_study_design(combined, work_type)
        instruments = detect_instruments_analysis(combined)
        sample = extract_sample_info(abstract or pdf_text_clean[:2500])
        ai_focus = detect_ai_focus(combined)
        stem_focus = detect_stem_focus(combined)
        readiness_focus = detect_readiness_focus(combined)
        critical_alignment = detect_thinking_alignment(combined, "critical")
        creative_alignment = detect_thinking_alignment(combined, "creative")
        theme_cluster = build_theme_cluster(combined, ai_focus, readiness_focus)
        article_summary = build_article_summary(abstract, pdf_text_clean)
        key_findings = build_key_findings(abstract, pdf_text_clean)
        limitations = build_limitations_gap(
            combined,
            education_level,
            readiness_focus,
            critical_alignment,
            creative_alignment,
            stem_focus,
        )
        relevance, relevance_reason = relevance_score(
            education_level,
            stem_focus,
            readiness_focus,
            critical_alignment,
            creative_alignment,
            ai_focus,
            combined,
        )

        rows.append(
            {
                "ID": idx,
                "Authors": authors,
                "Year": year,
                "Title": title,
                "Source": source,
                "Work Type": work_type,
                "Country / Context": country,
                "Education Level": education_level,
                "Sample / Corpus": sample,
                "Theme Cluster": theme_cluster,
                "AI Focus": ai_focus,
                "STEM / Subject Focus": stem_focus,
                "Teacher Readiness Focus": readiness_focus,
                "Critical Thinking Alignment": critical_alignment,
                "Creative Thinking Alignment": creative_alignment,
                "Study Design": study_design,
                "Instruments / Analysis": instruments,
                "Text Extractable": "Yes" if len(pdf_text_clean) > 250 else "Partial / No",
                "Pages": page_count,
                "Article Summary": article_summary,
                "Key Findings": key_findings,
                "Limitations + Direct Gap Note": limitations,
                "Relevance to Proposed Study": relevance,
                "Relevance Note": relevance_reason,
                "DOI": doi,
                "PDF File": str(pdf_file),
            }
        )

    save_cache(cache)
    return pd.DataFrame(rows)


def write_outputs(df: pd.DataFrame) -> None:
    df = df.sort_values(["Relevance to Proposed Study", "Year", "Title"], ascending=[True, True, True]).reset_index(drop=True)
    focused = df[df["Relevance to Proposed Study"].isin(["High", "Medium"])].copy()

    df.to_csv(OUT_CSV, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)

    overview_rows = []
    for label, series in [
        ("Relevance", df["Relevance to Proposed Study"]),
        ("Theme Cluster", df["Theme Cluster"]),
        ("Education Level", df["Education Level"]),
        ("AI Focus", df["AI Focus"]),
        ("Critical Thinking", df["Critical Thinking Alignment"]),
        ("Creative Thinking", df["Creative Thinking Alignment"]),
    ]:
        counts = series.value_counts()
        for name, count in counts.items():
            overview_rows.append({"Category": label, "Value": name, "Count": int(count)})
    overview_df = pd.DataFrame(overview_rows)

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="All Downloaded Articles")
        focused.to_excel(writer, index=False, sheet_name="Focused")
        overview_df.to_excel(writer, index=False, sheet_name="Overview")

    style_workbook(OUT_XLSX)
    write_markdown(focused, OUT_MD)

    summary_lines = [
        f"Total downloaded articles analyzed: {len(df)}",
        f"High relevance: {(df['Relevance to Proposed Study'] == 'High').sum()}",
        f"Medium relevance: {(df['Relevance to Proposed Study'] == 'Medium').sum()}",
        f"Low relevance: {(df['Relevance to Proposed Study'] == 'Low').sum()}",
        "",
        "Theme cluster counts:",
        df["Theme Cluster"].value_counts().to_string(),
        "",
        "Education level counts:",
        df["Education Level"].value_counts().to_string(),
        "",
        "AI focus counts:",
        df["AI Focus"].value_counts().to_string(),
        "",
        "Critical thinking alignment counts:",
        df["Critical Thinking Alignment"].value_counts().to_string(),
        "",
        "Creative thinking alignment counts:",
        df["Creative Thinking Alignment"].value_counts().to_string(),
    ]
    OUT_SUMMARY.write_text("\n".join(summary_lines), encoding="utf-8")


def main() -> None:
    df = build_matrix()
    write_outputs(df)
    print(OUT_CSV)
    print(OUT_XLSX)
    print(OUT_MD)
    print(OUT_SUMMARY)


if __name__ == "__main__":
    main()
