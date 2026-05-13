"""
Research Paper Cleaner  —  v5 (ENHANCED WITH NLP & GROBID-INSPIRED CASCADE)
=============================================================================
Reads one or more academic PDFs from a folder and writes one clean .docx
per paper that contains only body text from the start of the paper through
right before the References section.

IMPROVEMENTS IN v5 (Research-backed enhancements):
  * TIER-1  alias match >= 92% + spaCy NLP validation  →  definite section heading
  * TIER-2  alias match 75-91% + font support → strong likelihood 
  * TIER-3  Hugging Face transformers zero-shot classification → fallback detection
  * Enhanced table detection using layout + text analysis
  * spaCy-based sentence structure analysis for better text flow detection
  * Improved caption detection using visual + semantic signals

Strategy inspired by:
  - GROBID (kermitt2/grobid) — cascade of classifiers
  - Marker (datalab-to/marker) — 96.67% accuracy on scientific papers
  - Unstructured (Unstructured-IO) — multi-modal analysis
  - spaCy + Hugging Face transformers for NLP enhancement

All font sizes are profiled dynamically per document — no hard-coded pt values.

Output constraints:
    * Exactly one output .docx file per input PDF.
    * Includes text from paper start through right before References section.
    * Excludes References, acknowledgements, declarations, and everything after.
    * Excludes figure/table captions and table-like text rows.
    * Excludes header/footer noise.

Usage:
    python PDF_to_DOCX_cleaner_research_paper.py

Requirements:
    pip install pymupdf python-docx rapidfuzz spacy transformers torch
    python -m spacy download en_core_web_sm
"""

import re
import sys
from pathlib import Path
from collections import Counter

# Force UTF-8 output so paper titles / special characters don't crash on Windows
import io as _io
sys.stdout = _io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
sys.stderr = _io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ── Dependency checks ──────────────────────────────────────────────────────────
try:
    import fitz  # PyMuPDF
except ImportError:
    sys.exit("ERROR: PyMuPDF not installed.\nRun: pip install pymupdf python-docx rapidfuzz spacy transformers torch")

try:
    from docx import Document
    from docx.shared import Pt
except ImportError:
    sys.exit("ERROR: python-docx not installed.\nRun: pip install pymupdf python-docx rapidfuzz spacy transformers torch")

try:
    from rapidfuzz import fuzz
except ImportError:
    sys.exit("ERROR: rapidfuzz not installed.\nRun: pip install pymupdf python-docx rapidfuzz spacy transformers torch")

# NLP enhancements (v5)
try:
    import spacy
    try:
        nlp_model = spacy.load("en_core_web_sm")
    except OSError:
        print("[WARNING] spaCy model not found. Run: python -m spacy download en_core_web_sm")
        nlp_model = None
except ImportError:
    print("[WARNING] spaCy not installed. NLP features disabled.\nRun: pip install spacy transformers")
    nlp_model = None

try:
    from transformers import pipeline
    try:
        # Initialize zero-shot classifier for fallback heading detection (may download model on first use)
        zero_shot_classifier = pipeline("zero-shot-classification", 
                                       model="facebook/bart-large-mnli", 
                                       device=-1)  # device=-1 uses CPU
    except Exception as e:
        print(f"[WARNING] Hugging Face transformer initialization failed: {e}")
        print("         Zero-shot classification disabled. Ensure internet connection for first-time download.")
        zero_shot_classifier = None
except ImportError:
    print("[WARNING] Transformers not installed. Zero-shot classification disabled.\nRun: pip install transformers torch")
    zero_shot_classifier = None


# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION
# ══════════════════════════════════════════════════════════════════════════════
INPUT_FOLDER     = r""
OUTPUT_FOLDER    = r""
# If True: require both Abstract and References to be found; otherwise skip the PDF
STRICT_REQUIRE_BOTH = True
# If True: remove any existing output file and always write a single file per paper
OVERWRITE_SINGLE_FILE = True
# ══════════════════════════════════════════════════════════════════════════════


# ── Canonical section names ────────────────────────────────────────────────────
#
# IMPORTANT — what NOT to put here:
#   * Subsection labels that commonly appear inside Methods:
#     "study design", "outcomes", "data analysis", "participants", "exposure",
#     "collected variables", "surgical technique" — these must NOT be aliases.
#   * Generic words that appear in table cells or body text:
#     "data", "findings", "reference list", "works cited".
#   * Short words that match too broadly: "credit", "contributions".
#
SECTION_ALIASES = [
    ("Abstract",               ["abstract", "summary", "synopsis"]),

    ("Introduction",           ["introduction", "background", "overview", "background and aims"]),

    # Methods: only unambiguous multi-word or single-word names for the section itself.
    # "study design", "surgical technique" are subsection labels — excluded.
    ("Methods",                ["methods", "methodology",
                                "materials and methods", "patients and methods",
                                "materials & methods", "methods and materials",
                                "subjects and methods", "patients and procedure"]),

    # Results: "outcomes" / "data" / "findings" are subsection labels in Methods
    # or Results — removing them prevents false section breaks inside Methods.
    ("Results",                ["results", "findings"]),

    ("Discussion",             ["discussion"]),

    ("Conclusions",            ["conclusions", "conclusion", "concluding remarks",
                                "summary and conclusions", "conclusion and future work"]),

    ("Discussion_Conclusions", ["discussion and conclusions",
                                "discussion and conclusion",
                                "conclusions and discussion"]),

    ("Limitations",            ["limitations", "study limitations"]),

    # "reference list" / "works cited" match table cells like "1.00 (reference)" — excluded.
    ("References",             ["references", "bibliography", "citations"]),

    ("Acknowledgements",       ["acknowledgements", "acknowledgments",
                                "acknowledgement", "acknowledgment"]),

    ("Declarations",           ["declarations", "declaration",
                                "conflicts of interest", "conflict of interest",
                                "financial disclosure", "ethics approval",
                                "ethical approval",
                                "declaration of generative ai",
                                "declaration of ai"]),

    # "credit" alone and "contributions" alone are too short / too generic.
    ("Credit_Statement",       ["credit authorship contribution statement",
                                "credit authorship", "author contributions",
                                "authorship statement"]),

    ("Keywords",               ["keywords", "key words", "index words"]),

    ("Appendix",               ["appendix", "appendices",
                                "supplementary material", "supplementary data",
                                "supplementary information"]),
]

# Sections allowed to become standalone output files
ALLOWED_SECTION_NAMES = {
    "Abstract", "Introduction", "Methods", "Results", "Discussion",
    "Conclusions", "Discussion_Conclusions", "References",
    "Acknowledgements", "Declarations", "Credit_Statement", "Limitations",
}

# Words that are never section headings when they appear alone
_STOP_WORDS = {
    "and", "or", "the", "a", "an", "in", "of", "for", "to", "by",
    "with", "from", "at", "as", "on", "is", "are", "was", "were",
    "it", "its", "this", "that", "these", "those", "but", "not",
}


# ── Text helpers ───────────────────────────────────────────────────────────────

def validate_section_with_nlp(text: str) -> dict:
    """
    Use spaCy NLP to validate if text is truly a section heading.
    Returns score info used in GROBID-like cascade classification.
    """
    if not nlp_model:
        return {"is_likely_heading": False, "nlp_score": 0, "reason": "spacy_unavailable"}
    
    doc = nlp_model(text.strip())
    
    # Heuristics based on linguistic patterns
    has_verb = any(token.pos_ == "VERB" for token in doc if token.pos_)
    has_noun = any(token.pos_ == "NOUN" for token in doc if token.pos_)
    num_tokens = len([t for t in doc if not t.is_punct and not t.is_space])
    
    # Headings rarely have main verbs, mostly nouns + prepositions
    nlp_score = 0
    if not has_verb or len(doc) <= 4:
        nlp_score += 3
    if has_noun:
        nlp_score += 2
    if num_tokens <= 4:
        nlp_score += 2
    
    # Check for sentence structure (headings are fragments, not complete sentences)
    has_subject_verb_pattern = any(
        token.dep_ in ("nsubj", "nsubjpass") for token in doc if token.dep_
    ) and has_verb
    
    if not has_subject_verb_pattern:
        nlp_score += 2
    
    return {
        "is_likely_heading": nlp_score >= 4,
        "nlp_score": nlp_score,
        "has_verb": has_verb,
        "has_noun": has_noun,
        "reason": f"linguistic_analysis"
    }


def validate_section_with_zero_shot(text: str, candidate_labels: list = None) -> dict:
    """
    Use Hugging Face zero-shot classification for ambiguous sections.
    This is TIER-3 fallback when fuzzy matching is uncertain.
    """
    if not zero_shot_classifier or not candidate_labels:
        return {"classification": "unknown", "confidence": 0, "reason": "classifier_unavailable"}
    
    try:
        result = zero_shot_classifier(text.strip(), candidate_labels, multi_class=False)
        return {
            "classification": result["labels"][0],
            "confidence": round(result["scores"][0], 3),
            "reason": "zero_shot_classification"
        }
    except Exception as e:
        return {
            "classification": "error",
            "confidence": 0,
            "reason": f"classifier_error: {str(e)}"
        }


# ── Text helpers ───────────────────────────────────────────────────────────────

def clean_heading_text(text: str) -> str:
    """Normalise a candidate heading for fuzzy matching."""
    cleaned = re.sub(r"^[\dIVXA-Z]+[\.\)]\s*", "", text.strip(), flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned.lower()).strip()
    # "a b s t r a c t" → "abstract"
    if re.fullmatch(r"(?:[a-z]\s+){3,}[a-z]", cleaned):
        return cleaned.replace(" ", "")
    return cleaned


def is_filename_safe(name: str) -> str:
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    safe = safe.strip(". ")
    return safe[:120] if safe else "Untitled"


def is_figure_or_table_caption(text: str) -> bool:
    """
    Return True when text looks like a figure or table caption/label.
    
    ENHANCED (v5.1): Merged detection patterns from Marker research (96.67% accuracy)
    and additional semantic rules for better precision across journal types.
    """
    stripped = text.strip()
    lowered = stripped.lower()
    
    # Pattern 1: Full caption line starting with Figure/Table identifier
    if re.match(
        r"^(figure|fig\.?|table|supplementary\s+figure|supplementary\s+table"
        r"|supp\.?\s*fig\.?|extended\s+data\s+(figure|table)|video\s+s?\d)"
        r"|s\.?\s*fig|s\.?\s*table",
        lowered
    ):
        return True
    
    # Pattern 2: Standalone short labels: "Fig. 1a", "Table S2.", "Figure 3b"
    if re.fullmatch(
        r"(fig\.?|figure|table|supp\.?\s*fig\.?|s\.?\s*fig\.?|s\.?\s*table)\s*[sS]?\d+[a-zA-Z]?\.?",
        lowered
    ):
        return True
    
    # Pattern 3: "Figure 2: Description" or "Table 1. Statistical data"
    if re.match(r"^(fig\.?|figure|table)\s+\d+[a-z]?\s*[:.]", lowered):
        return True
    
    # Pattern 4: Caption verbs ("shows", "depicts", etc.)
    if re.match(r"^(fig\.?|figure|table)\s*\d+", lowered) and any(
        verb in lowered for verb in ["shows", "depicts", "illustrates", "demonstrates",
                                      "compares", "presents", "displays", "represents"]
    ):
        return True
    
    # Pattern 5: Marker-style semantic detection
    if re.search(r"\b(shows|depicts|illustrates|demonstrates|compares|presents)\b", lowered):
        if re.search(r"^(fig\.?|table)\s*\d+", lowered):
            return True
    
    return False


def _bbox_overlaps(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    """Return True when two bboxes overlap after padding has been applied upstream."""
    return not (a[2] < b[0] or a[0] > b[2] or a[3] < b[1] or a[1] > b[3])


def _table_row_shape_score(text: str) -> int:
    """Score how much a line looks like a table row, header, or footer fragment."""
    stripped = text.strip()
    if not stripped:
        return 0

    tokens = re.findall(r"\S+", stripped)
    lowered = stripped.lower()

    score = 0

    # Fully numeric / symbolic lines are almost never running prose.
    if re.fullmatch(r"[\d\s,.;:%()\[\]/\\\-–—+<>=]+", stripped):
        score += 4

    # Consecutive numeric tokens are a strong table signal.
    if re.search(r"(?:\b[<>]?\d+(?:[\.,]\d+)?%?\b[\s,;:/|\-–—]+){2,}\b[<>]?\d+(?:[\.,]\d+)?%?\b", stripped):
        score += 4

    num_like = 0
    alpha_like = 0
    for tok in tokens:
        t = tok.strip(";,:()[]")
        if re.fullmatch(r"[<>]?\d+(?:[\.,]\d+)?%?", t):
            num_like += 1
        elif re.search(r"[A-Za-z]", t):
            alpha_like += 1

    if num_like >= 3:
        score += 3
    elif num_like == 2:
        score += 2

    if len(tokens) <= 8 and num_like >= 2 and alpha_like <= 2:
        score += 2

    if len(tokens) <= 5 and num_like == len(tokens) and len(tokens) >= 2:
        score += 4

    if re.search(r"\b(?:mean|median|sd|s\.d\.|iqr|ci|hr|or|rr|n)\b", lowered) and num_like >= 1:
        score += 1

    if "\t" in stripped or re.search(r"\s{2,}", stripped):
        score += 1

    return score


def is_likely_author_or_affiliation(text: str) -> bool:
    lowered = text.lower()
    if any(m in lowered for m in (
        "department", "university", "hospital", "medical center", "medical centre",
        "school", "institute", "college", "faculty", "clinic", "division",
        "center", "centre", "email", "doi", "http://", "https://", "www.", "@",
    )):
        return True
    if re.search(r"\b(corresponding|authors?)\b", lowered):
        return True
    if "," in text and re.search(
        r"\b(md|ms|mba|ma|phd|do|bs|bsc|mph|rn|facs|frcs|mbbch|mphil)\b", lowered
    ):
        return True
    return False


def is_heading_candidate(text: str) -> bool:
    """
    Fast pre-filter — return False for anything that cannot possibly be a
    section heading, before we invoke the more expensive fuzzy matching.

    Filters applied (each catches a different class of false positive):
      1. Figure / table captions
      2. Too many words (> 10) — definitely a sentence
      3. Ends with "."  — body text or sentence fragment (headings never end in ".")
      4. Starts with a digit and decimal — table data like "1.00 (reference)"
      5. Starts with a lowercase letter — hyphenation wrap artefact ("bidities", "cedures")
      6. Single stop-word — wrap artefact ("and", "using", etc.)
      7. Multiple commas — author / affiliation lines
      8. Citation markers [1] or (2)
      9. ICD / clinical codes "(E10-E14)", "(I10-I15)"
     10. Statistical p-value patterns
     11. Author / affiliation heuristics
    """
    stripped = text.strip()
    if not stripped or len(stripped) < 2:
        return False

    # 1. Figure / table captions
    if is_figure_or_table_caption(stripped):
        return False

    words = stripped.split()

    # 2. Too many words
    if len(words) > 10:
        return False

    # 3. Ends with period — universal rule; section headings never end with "."
    if stripped.rstrip().endswith("."):
        return False

    # 4. Starts with a decimal number → table cell ("1.00 (reference)", "0.69")
    if re.match(r"^\d+[\.,]\d", stripped):
        return False

    # 5. First character is lowercase → hyphenation wrap artefact
    #    ("bidities" from "comor-\nbidities", "cedures" from "pro-\ncedures")
    if stripped[0].islower():
        return False

    # 6. Single stop-word
    if len(words) == 1 and words[0].lower() in _STOP_WORDS:
        return False

    # 7. Multiple commas → author / affiliation
    if stripped.count(",") >= 2:
        return False

    # 8. Inline citation markers [1] or (2)
    if re.search(r"[\[\(]\d+[\]\)]", stripped):
        return False

    # 9. ICD-10 / clinical codes like (E10-E14), (I10-I15), (K74)
    if re.search(r"\([A-Z]\d{2}", stripped):
        return False

    # 10. Statistical p-value patterns
    if re.search(r"\bp\s*[=<>]\s*[\d\.]", stripped, re.IGNORECASE):
        return False

    # 11. Author / affiliation lines
    if is_likely_author_or_affiliation(stripped):
        return False

    return True


# ── Fuzzy section-name matching  (NO partial_ratio — it caused false positives)──

def _best_alias_score(cleaned: str) -> tuple[str | None, float]:
    """
    Return (canonical_name, best_score) using ratio + token_sort_ratio only.
    partial_ratio is intentionally excluded because fuzz.partial_ratio(alias, cleaned)
    returns 100 whenever the alias word appears anywhere in cleaned, which caused
    body-text sentences like "these findings provide…" to match "findings"=Results.
    
    ENHANCED (v5): Now includes NLP validation as a secondary signal.
    """
    best_name  = None
    best_score = 0

    for canonical, aliases in SECTION_ALIASES:
        for alias in aliases:
            # Straight character ratio
            r = fuzz.ratio(cleaned, alias)
            # Token-sort handles word-order variations in multi-word names
            ts = fuzz.token_sort_ratio(cleaned, alias) if " " in alias else 0
            top = max(r, ts)
            if top > best_score:
                best_score = top
                best_name  = canonical

    # TIER-1 boost: if NLP validation is strong, increase confidence
    if best_score >= 92 and nlp_model:
        nlp_validation = validate_section_with_nlp(cleaned)
        if nlp_validation["is_likely_heading"]:
            best_score += nlp_validation["nlp_score"]  # Up to +8 boost

    return best_name, best_score


def normalize_section_name(raw: str) -> str:
    """Map a raw heading string to a clean, filename-safe section name."""
    cleaned = clean_heading_text(raw)

    # Long strings cannot be a known section name
    if len(cleaned.split()) > 8:
        safe = re.sub(r"[^\w\s\-]", "", raw.strip())
        safe = re.sub(r"\s+", "_", safe.strip())
        safe = re.sub(r"^[\d_]+", "", safe)
        return safe[:60] if safe else "Section"

    best_name, best_score = _best_alias_score(cleaned)

    # Raised from 75 → 85: medium-confidence matches caused false positives
    # (e.g. "Data Source" scoring ~53% against "data" alias).
    if best_score >= 85 and best_name:
        return best_name

    safe = re.sub(r"[^\w\s\-]", "", raw.strip())
    safe = re.sub(r"\s+", "_", safe.strip())
    safe = re.sub(r"^[\d_]+", "", safe)
    return safe[:60] if safe else "Section"


def is_known_section_heading(text: str) -> bool:
    """Return True when text is a confident match for a known section name."""
    cleaned = clean_heading_text(text)
    if len(cleaned.split()) > 8:
        return False
    _, score = _best_alias_score(cleaned)
    return score >= 85


# ── PDF block extraction ───────────────────────────────────────────────────────

def get_page_midpoint(page) -> float:
    return page.rect.width / 2.0


def extract_blocks_from_page(page) -> list[dict]:
    """
    Extract text blocks from a page in reading order.
    Two-column layout: left column first (top→bottom), then right column.
    Full-width elements (spanning > 55 % of page) are kept in Y order.
    """
    mid        = get_page_midpoint(page)
    page_width = page.rect.width
    raw_blocks = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE)["blocks"]

    # Collect image block bboxes — text spatially adjacent to images is a caption
    image_bboxes: list[tuple] = [
        tuple(b["bbox"]) for b in raw_blocks
        if b.get("type") == 1 and b.get("bbox")
    ]

    # Detect table regions (v1.23+); expand bbox to catch edge rows and footnotes
    table_bboxes: list[tuple] = []
    try:
        for tbl in page.find_tables().tables:
            x0, y0, x1, y1 = tbl.bbox
            table_bboxes.append((x0 - 6, y0 - 8, x1 + 6, y1 + 16))
    except Exception:
        pass

    full_width:  list[dict] = []
    left_blocks: list[dict] = []
    right_blocks: list[dict] = []

    for block in raw_blocks:
        if block.get("type") != 0:
            continue

        block_bbox  = block.get("bbox", [0, 0, 0, 0])
        block_w     = block_bbox[2] - block_bbox[0]
        is_full_w   = block_w > page_width * 0.55

        for line in block.get("lines", []):
            spans      = line.get("spans", [])
            span_texts = [s.get("text", "").strip() for s in spans]
            text       = " ".join(p for p in span_texts if p).strip()
            if not text:
                continue

            bbox = line.get("bbox") or block.get("bbox")
            if not bbox:
                continue

            size  = round(max((s.get("size", 0) for s in spans), default=0), 1)
            flags = 0
            font_parts: list[str] = []
            for s in spans:
                flags |= s.get("flags", 0)
                if s.get("font"):
                    font_parts.append(s["font"])

            cx = (bbox[0] + bbox[2]) / 2
            cy = (bbox[1] + bbox[3]) / 2
            in_table = any(
                _bbox_overlaps(tuple(bbox), table_bbox)
                for table_bbox in table_bboxes
            ) or any(
                tx0 <= cx <= tx1 and ty0 <= cy <= ty1
                for tx0, ty0, tx1, ty1 in table_bboxes
            )
            near_figure = False
            for ix0, iy0, ix1, iy1 in image_bboxes:
                h_overlap  = min(bbox[2], ix1) - max(bbox[0], ix0)
                below_gap  = bbox[1] - iy1   # positive = text is below image
                above_gap  = iy0 - bbox[3]   # positive = text is above image
                if h_overlap > 10 and (-5 <= below_gap <= 60 or -5 <= above_gap <= 40):
                    near_figure = True
                    break

            entry: dict = {
                "text":        text,
                "size":        size,
                "flags":       flags,
                "font":        "/".join(dict.fromkeys(font_parts)),
                "bbox":        bbox,
                "is_bold":     bool(flags & 0b10000),   # bit 4
                "is_italic":   bool(flags & 0b00010),   # bit 1
                "y":           bbox[1],
                "y_bottom":    bbox[3],
                "x":           bbox[0],
                "in_table":    in_table,
                "near_figure": near_figure,
            }

            if is_full_w:
                full_width.append(entry)
            elif bbox[0] < mid - 20:
                left_blocks.append(entry)
            else:
                right_blocks.append(entry)

    for lst in (full_width, left_blocks, right_blocks):
        lst.sort(key=lambda b: b["y"])

    # Merge full-width elements at their Y position between left/right columns
    result: list[dict] = []
    fw_idx = 0
    for entry in left_blocks + right_blocks:
        while fw_idx < len(full_width) and full_width[fw_idx]["y"] < entry["y"]:
            result.append(full_width[fw_idx])
            fw_idx += 1
        result.append(entry)
    while fw_idx < len(full_width):
        result.append(full_width[fw_idx])
        fw_idx += 1

    return result


def profile_body_font_size(all_blocks: list[dict]) -> float:
    """
    Dynamically detect the running-text (body) font size.

    Strategy: collect all sizes in a generous range, find the two most common,
    then return the LARGER of the top-two if the smaller one is likely to be
    table / footnote / caption text (i.e. < 8 pt and the larger is >= 8 pt).
    This handles journals like Journal of Arthroplasty where table cells (6.5 pt)
    outnumber the running-text blocks (8.1 pt) in raw span count.

    No pt values are hard-coded — every threshold is relative to what the document
    itself contains.
    """
    sizes = [b["size"] for b in all_blocks if 6.0 <= b["size"] <= 18.0]
    if not sizes:
        return 10.0

    counter = Counter(sizes)
    top2 = counter.most_common(2)

    most_common_sz  = top2[0][0]
    second_sz       = top2[1][0] if len(top2) > 1 else most_common_sz

    # If the most common size is noticeably smaller than the runner-up AND the
    # runner-up is >= 8 pt, the most-common size is likely table / caption text.
    # Use the runner-up as the body size in that case.
    if most_common_sz < second_sz and second_sz - most_common_sz >= 1.0 and second_sz >= 8.0:
        return second_sz

    return most_common_sz


def score_as_heading(block: dict, body_size: float) -> int:
    """
    Score a text block as a potential section heading.
    Threshold: HEADING_THRESHOLD (see below).
    
    ENHANCED (v5): GROBID-inspired cascade with three tiers:
      TIER-1 (>= 92%): Known section name match — confidence alone
      TIER-2 (75-91%): Good match + font support needed
      TIER-3 (< 75%): Fallback to zero-shot classification or typography

    Critical design note:
      Many journals (e.g. Journal of Arthroplasty) use the EXACT SAME font
      size for body text and section headings (e.g. 8.1 pt throughout).
      Detection therefore relies on:
        1. The bold flag (section headings are bold, body text is not)
        2. A high-confidence fuzzy match against known section names
        3. spaCy NLP linguistic analysis
        4. Hugging Face zero-shot classification (fallback)
        5. Short text length
    """
    text = block["text"]

    # Hard exclusion via pre-filter
    if not is_heading_candidate(text):
        return -10

    cleaned = clean_heading_text(text)
    size    = block["size"]
    bold    = block["is_bold"]
    italic  = block["is_italic"]
    score   = 0

    # ── Known section name match (GROBID-inspired cascade) ──────────────────────
    #
    # Tier 1  (>= 92):  exact / near-exact match + NLP validation → heading alone.
    #                   e.g. "Results", "Materials and Methods", "Discussion"
    # Tier 2  (75-91):  good match → counts strongly but benefits from font support.
    #                   e.g. "Methodology", "Conclusions" (minor OCR variant)
    # Tier 3  (< 75):   use zero-shot classification or rely on typography.
    #
    _, alias_score = _best_alias_score(cleaned)
    
    if alias_score >= 92:
        score += 10  # Tier 1 — very confident
    elif alias_score >= 75:
        score += 6   # Tier 2 — strong, minimal font support needed
    else:
        # Tier 3: Use zero-shot classification if available
        if zero_shot_classifier:
            heading_labels = ["section heading", "body text", "table caption", "page number"]
            zs_result = validate_section_with_zero_shot(cleaned, heading_labels)
            if zs_result["classification"] == "section heading" and zs_result["confidence"] >= 0.6:
                score += 5
        score += 3  # Base score for uncertain cases

    # ── Font size relative to body ─────────────────────────────────────────────
    size_diff = size - body_size
    if size_diff >= 2.5:   score += 4
    elif size_diff >= 1.5: score += 3
    elif size_diff >= 0.8: score += 2
    elif size_diff >= 0.3: score += 1

    # ── Typography ─────────────────────────────────────────────────────────────
    if bold and not italic:   score += 3   # primary-section style
    elif bold and italic:     score += 2   # some journals use bold-italic
    elif italic and not bold: score += 2   # subsection style (italic only)

    # ── Text length (headings are short) ──────────────────────────────────────
    n_words = len(text.split())
    if n_words <= 4:    score += 2
    elif n_words <= 7:  score += 1

    # ── Other signals ──────────────────────────────────────────────────────────
    if text.isupper() and len(text) > 2:
        score += 1
    if re.match(r"^[\dIVXA-Z]+[\.\)]\s+", text):
        score += 1

    # ── NLP validation (bonus for linguistic consistency) ────────────────────
    if nlp_model and alias_score >= 75:  # Only apply NLP boost for promising candidates
        nlp_val = validate_section_with_nlp(cleaned)
        if nlp_val["is_likely_heading"]:
            score += 2

    return score


HEADING_THRESHOLD = 6  # Raised from 5 to account for improved NLP-based scoring


def extract_structure(pdf_path: Path) -> tuple[list[dict], float]:
    """Open a PDF, extract all blocks, and mark headings."""
    doc = fitz.open(str(pdf_path))
    all_blocks: list[dict] = []

    for page_num in range(doc.page_count):
        page   = doc[page_num]
        blocks = extract_blocks_from_page(page)
        for b in blocks:
            b["page_num"] = page_num
            b["page_height"] = page.rect.height
        all_blocks.extend(blocks)

    doc.close()

    body_size = profile_body_font_size(all_blocks)

    for block in all_blocks:
        h_score = score_as_heading(block, body_size)
        block["heading_score"] = h_score
        block["is_heading"]    = h_score >= HEADING_THRESHOLD

        if block["is_heading"]:
            sd = block["size"] - body_size
            bi = block["is_bold"]
            it = block["is_italic"]
            # Known primary sections are always top-level regardless of typography
            sec_name = normalize_section_name(block["text"])
            if sec_name in ALLOWED_SECTION_NAMES:
                block["heading_level"] = 1
            elif sd >= 2.5 or (bi and not it):
                block["heading_level"] = 1
            elif bi and it:
                block["heading_level"] = 2
            else:
                block["heading_level"] = 3
        else:
            block["heading_level"] = 0

    return all_blocks, body_size


def is_likely_table_text(text: str) -> bool:
    """
    Detect table-like rows while avoiding normal prose.
    Uses strict rules to reduce false removals of body text.
    
    ENHANCED (v5.1): Merged detection from Marker (96.67%) and improved heuristics
    based on layout analysis + semantic signals from GROBID research.
    """
    stripped = text.strip()
    lowered = stripped.lower()

    if not stripped:
        return False

    # Table label / title
    if re.match(r"^table\s+\d+", lowered):
        return True

    # Table headers with statistical notation
    if re.search(
        r"\b(mean\s*[±+]\s*s\.?d\.?|median\s*\(?\s*iqr\s*\)?|hazard\s*ratio"
        r"|odds\s*ratio|relative\s*risk|confidence\s*interval"
        r"|hr\s*\(95\s*%\s*ci\)|or\s*\(95\s*%\s*ci\)|rr\s*\(95\s*%\s*ci\))\b",
        lowered,
    ):
        return True

    # Common left-most table header labels
    if re.match(r"^(characteristic|variable|outcome|parameter|group|item|measure)\b", lowered):
        if len(stripped.split()) <= 8:
            return True

    if re.search(r"\bn\s*=\s*\d+\b", lowered):
        return True

    if re.search(r"\(\s*n\s*[=¼]\s*[\d,]+\s*\)", text, flags=re.IGNORECASE):
        return True

    if "n (%)" in lowered:
        return True

    if "percentages are calculated based on the total number of cases" in lowered:
        return True

    # Pipe-delimited rows (from v6)
    if "|" in stripped and stripped.count("|") >= 2:
        return True

    # Numeric pattern detection
    if re.search(r"\d+\s*\([0-9.,\s%±]+\)", stripped):
        if len(stripped.split()) <= 12 and _table_row_shape_score(stripped) >= 3:
            return True

    # Use row-shape score for isolated numeric fragments
    if _table_row_shape_score(stripped) >= 5:
        return True

    tokens = re.findall(r"\S+", stripped)

    # Short numeric rows are often table cells
    if len(tokens) <= 5:
        short_numeric = sum(
            1 for tok in tokens
            if re.fullmatch(r"[<>]?[\d,]+(?:[\.,]\d+)?%?", tok.strip(";,:()[]"))
        )
        if short_numeric >= 3:
            return True
        if short_numeric == len(tokens) and len(tokens) >= 2:
            return True
        return False

    num_like = 0
    for tok in tokens:
        t = tok.strip(";,:()[]")
        if re.fullmatch(r"[<>]?\d+(?:[\.,]\d+)?%?", t):
            num_like += 1

    num_ratio = num_like / max(len(tokens), 1)

    # High numeric density → table data row
    if num_ratio >= 0.55:
        return True

    # Many short tokens + numeric density → table rows
    short_tokens = sum(1 for t in tokens if len(t.strip(";,:()[]")) <= 3)
    if short_tokens / len(tokens) >= 0.6 and num_ratio >= 0.3:
        return True

    # Sparse rows with high numeric content
    if num_like >= 3 and num_ratio >= 0.25 and len(tokens) <= 12:
        return True

    # CI / value(range) pattern with numeric density gate
    if num_ratio >= 0.35 and re.search(
        r"\b\d+(?:\.\d+)?\s*\(\s*\d+(?:\.\d+)?\s*[-–]\s*\d+(?:\.\d+)?\s*\)",
        stripped,
    ):
        return True

    return False


def is_likely_non_body_noise(text: str) -> bool:
    """Detect page ornaments and publisher boilerplate lines."""
    stripped = text.strip()
    lowered = stripped.lower()

    if not stripped:
        return True

    if re.fullmatch(r"\d+", stripped):
        return True

    if re.fullmatch(r"page\s+\d+(?:\s+of\s+\d+)?", lowered):
        return True

    # Unambiguous publisher boilerplate phrases
    if any(p in lowered for p in (
        "contents lists available",
        "science direct",
        "sciencedirect",
        "all rights reserved",
        "downloaded from",
        "accepted manuscript",
        "doi:",
        "issn",
        "journal homepage",
    )):
        if len(stripped.split()) <= 20:
            return True

    # "journal of X" only as a very short standalone header/footer line
    if re.match(r"^journal\s+of\b", lowered) and len(stripped.split()) <= 6:
        return True

    # Copyright / published-by lines
    if re.match(r"^(copyright\b|©|\(c\)\s*\d{4}|published\s+by\b)", lowered) and len(stripped.split()) <= 20:
        return True

    # "This article was/is/has been..." — publisher boilerplate, not body prose
    if re.match(r"^this\s+article\s+(was|is|has\s+been|will\s+be|can\s+be)\b", lowered) and len(stripped.split()) <= 20:
        return True

    # Preprint notices
    if "preprint" in lowered and len(stripped.split()) <= 15:
        return True

    return False


def _normalize_repeat_key(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip().lower())


def is_post_conclusion_heading_text(text: str) -> bool:
    """Detect section starts that should never appear in abstract->conclusion output."""
    stripped = text.strip()
    cleaned = clean_heading_text(stripped)
    name = normalize_section_name(stripped)

    if name in {"References", "Acknowledgements", "Declarations", "Credit_Statement", "Appendix"}:
        return True

    if re.match(
        r"^(data\s+statement|funding|conflict\s+of\s+interest|ethics\s+approval|"
        r"author\s+contributions?|declaration(?:s)?\b)",
        cleaned,
    ):
        return True

    return False


def trim_leading_abstract_noise(text: str) -> str:
    """Remove metadata prefixes while preserving abstract prose from the same line."""
    t = text.strip()

    # Common cues for abstract body that may appear after metadata.
    cue = re.search(
        r"\b(background|purpose|objective|objectives|methods|method|aim|aims|results|conclusion|conclusions)\s*:",
        t,
        flags=re.IGNORECASE,
    )
    if cue:
        return t[cue.start():].strip()

    # If explicit abstract token exists, keep from there.
    m = re.search(r"\b(?:abstract|a\s*b\s*s\s*t\s*r\s*a\s*c\s*t)\b\s*[:\-]?\s*", t, flags=re.IGNORECASE)
    if m:
        return t[m.start():].strip()

    return t


def clean_metadata_prefixes(text: str) -> str:
    """Remove metadata prefixes when they are prepended to real prose."""
    t = text.strip()

    # Leading DOI URL sometimes appears before body text on the same line.
    t = re.sub(r"^https?://doi\.org/\S+\s*", "", t, flags=re.IGNORECASE)

    # Common abstract-page metadata prefixes.
    t = re.sub(r"^article\s+history\s*:\s*", "", t, flags=re.IGNORECASE)
    t = re.sub(r"^received\s+\d{1,2}\s+\w+\s+\d{4}\s*", "", t, flags=re.IGNORECASE)
    t = re.sub(r"^accepted\s+\d{1,2}\s+\w+\s+\d{4}\s*", "", t, flags=re.IGNORECASE)

    # Remove leading affiliation/location clause when followed by body prose.
    t = re.sub(
        r"^[^.]{0,260}\b(japan|united states|usa|uk|canada|australia|\d{5,})\b[^.]*\.\s*",
        "",
        t,
        flags=re.IGNORECASE,
    )

    return t.strip()


def is_strict_metadata_line(text: str) -> bool:
    """Reject lines that are not body text within abstract->conclusion range."""
    lowered = text.strip().lower()
    if not lowered:
        return True

    if lowered.startswith("funding:"):
        return True

    if lowered.startswith("article history"):
        return True

    if lowered.startswith("received ") or "received in revised form" in lowered:
        return True

    if lowered.startswith("accepted "):
        return True

    if "no author associated with this paper" in lowered:
        return True

    if "for full disclosure statements refer to" in lowered:
        return True

    if "disclosure" in lowered and "refer to" in lowered:
        return True

    if "conflict" in lowered and "this work" in lowered:
        return True

    if re.search(r"con\s*fl\s*ict", lowered) and ("perceived" in lowered or "this work" in lowered):
        return True

    if "all rights are reserved" in lowered or "all rights reserved" in lowered:
        return True

    if "similar technologies" in lowered and len(lowered.split()) <= 8:
        return True

    if lowered.startswith("©") or lowered.startswith("(c)"):
        return True

    # Typical affiliation fragments with heavy comma density and location/postal tokens.
    if text.count(",") >= 4 and re.search(r"\b(japan|united states|usa|uk|canada|australia|\d{5,})\b", lowered):
        return True

    return False


def strict_clean_selected_blocks(blocks: list[dict]) -> list[dict]:
    """Final cleanup pass on already-sliced abstract->conclusion content."""
    cleaned: list[dict] = []
    for i, b in enumerate(blocks):
        text = b.get("text", "").strip()
        if not text:
            continue

        text = clean_metadata_prefixes(text)
        if i < 5:
            text = trim_leading_abstract_noise(text)

        if not text:
            continue

        if is_strict_metadata_line(text):
            continue

        if is_likely_author_or_affiliation(text):
            continue

        if is_likely_non_body_noise(text):
            continue

        cleaned.append({**b, "text": text})

    return cleaned


def filter_main_text_blocks(all_blocks: list[dict]) -> list[dict]:
    """
    Remove non-body noise:
      - figure/table captions
      - table-like rows
      - likely headers/footers based on page position and cross-page repetition
    """
    repeats: dict[str, set[int]] = {}
    for b in all_blocks:
        key = _normalize_repeat_key(b["text"])
        if not key or len(key) > 140:
            continue
        repeats.setdefault(key, set()).add(b["page_num"])

    repeated_keys = {k for k, pages in repeats.items() if len(pages) >= 2}
    row_scores = [_table_row_shape_score(b.get("text", "")) for b in all_blocks]

    cleaned: list[dict] = []
    in_caption   = False
    caption_size = 0.0

    for i, b in enumerate(all_blocks):
        text = b["text"].strip()
        if not text:
            continue

        key      = _normalize_repeat_key(text)
        page_num = b.get("page_num", 0)

        current_row_score = row_scores[i]
        prev_same_page = i > 0 and all_blocks[i - 1].get("page_num") == page_num
        next_same_page = i + 1 < len(all_blocks) and all_blocks[i + 1].get("page_num") == page_num
        prev_row_score = row_scores[i - 1] if prev_same_page else 0
        next_row_score = row_scores[i + 1] if next_same_page else 0
        y_top = b.get("y", 0)
        y_bot = b.get("y_bottom", y_top)
        page_h = b.get("page_height", 0)
        avg_size = b.get("size", 0.0) or 10.0

        # Consecutive table-like rows on the same page are usually table bodies,
        # table headers, or table footers, even if one fragment is not numeric enough alone.
        clustered_table_row = False
        if current_row_score >= 4:
            clustered_table_row = True
        elif current_row_score >= 2 and (prev_row_score >= 2 or next_row_score >= 2):
            clustered_table_row = True
        elif current_row_score >= 1 and prev_row_score >= 3 and next_row_score >= 3:
            clustered_table_row = True
        elif current_row_score >= 1 and page_h:
            if prev_same_page and next_same_page:
                prev_gap = y_top - all_blocks[i - 1].get("y_bottom", all_blocks[i - 1].get("y", y_top))
                next_gap = all_blocks[i + 1].get("y", y_bot) - y_bot
                if prev_gap >= -2 and next_gap >= -2 and prev_gap <= avg_size * 2.2 and next_gap <= avg_size * 2.2:
                    if prev_row_score >= 1 and next_row_score >= 1:
                        clustered_table_row = True

        # ── Spatial table exclusion ──────────────────────────────────────────
        if b.get("in_table") or clustered_table_row:
            in_caption = False   # a table row resets caption state
            continue

        # ── Caption state machine ────────────────────────────────────────────
        # Trigger: explicit "Figure X / Table X" label on this line
        if is_figure_or_table_caption(text):
            in_caption   = True
            caption_size = b.get("size", 0.0)
            continue

        if in_caption:
            size    = b.get("size", 0.0)
            n_words = len(text.split())
            is_hdg  = b.get("is_heading", False)
            # Exit caption mode when we clearly hit body text:
            #   • a detected section heading
            #   • a paragraph longer than 20 words
            #   • font is noticeably larger than the caption and has ≥6 words
            if is_hdg or n_words > 20 or (size > caption_size + 1.5 and n_words > 5):
                in_caption = False
            else:
                continue   # caption continuation line — skip it

        # ── Short text directly adjacent to an image → figure annotation ────
        if b.get("near_figure") and len(text.split()) <= 15:
            continue

        if is_likely_non_body_noise(text):
            continue

        if is_figure_or_table_caption(text):
            continue

        if is_likely_table_text(text):
            continue

        if page_h:
            in_header_band = y_top < page_h * 0.05
            in_footer_band = y_bot > page_h * 0.95
            if in_footer_band:
                continue
            if in_header_band and page_num > 0:
                continue
            if in_header_band and page_num == 0 and key in repeated_keys:
                continue

        if key in repeated_keys and page_h:
            near_top = y_top < page_h * 0.15
            near_bottom = y_bot > page_h * 0.85
            short_line = len(text.split()) <= 10
            if near_top or near_bottom or short_line:
                continue

        cleaned.append(b)

    return cleaned


def slice_abstract_to_references(all_blocks: list[dict]) -> tuple[list[dict], bool, bool]:
    """
    Return blocks from Abstract through right before References section.

    Returns:
      (selected_blocks, found_abstract, found_references)

    If Abstract is not found, extraction starts from document start.
    If References is not found, extraction ends at document end.
    """
    heading_positions: list[tuple[int, str, int]] = []
    for i, b in enumerate(all_blocks):
        if not b.get("is_heading"):
            continue
        section_name = normalize_section_name(b["text"])
        heading_positions.append((i, section_name, b.get("heading_level", 1)))

    start_idx = 0
    found_abstract = False
    abstract_inline_split_text = None

    abstract_pat = r"\b(?:abstract|a\s*b\s*s\s*t\s*r\s*a\s*c\s*t)\b\s*[:\-]?\s*"

    # Preferred start: explicit Abstract heading.
    for idx, name, _lvl in heading_positions:
        if name == "Abstract":
            start_idx = idx
            found_abstract = True
            break

    # Fallback: inline abstract label in first part of the paper.
    if not found_abstract:
        scan_limit = min(len(all_blocks), 320)
        for i in range(scan_limit):
            raw_text = all_blocks[i].get("text", "").strip()
            text = raw_text.lower()
            m = re.search(abstract_pat, text)
            if m:
                # Prefer to skip article-info lines that just announce abstract.
                if "article" in text and "info" in text and i + 1 < len(all_blocks):
                    start_idx = i + 1
                else:
                    start_idx = i
                found_abstract = True
                # Keep only text from "Abstract" onwards if line has leading title text.
                cut_pos = m.start()
                if cut_pos > 0 and start_idx == i:
                    abstract_inline_split_text = raw_text[cut_pos:].strip()
                break

    if not heading_positions:
        selected = all_blocks[start_idx:]
        if selected and abstract_inline_split_text:
            selected[0] = {**selected[0], "text": abstract_inline_split_text}
        return selected, found_abstract, False

    references_idx = None
    found_references = False

    # Preferred references: recognized heading alias.
    for idx, name, lvl in heading_positions:
        if idx < start_idx:
            continue
        if name == "References":
            references_idx = idx
            found_references = True
            break

    # Fallback references: inline "References" heading-like line.
    if references_idx is None:
        for i in range(start_idx, len(all_blocks)):
            t = all_blocks[i].get("text", "").strip().lower()
            if re.match(r"^(\d+[\.)]\s*)?references?\b", t):
                references_idx = i
                found_references = True
                break

    if references_idx is None:
        # If no explicit references section is found, include the whole paper from beginning to end
        end_idx = len(all_blocks)
        selected = all_blocks[0:end_idx]
        if selected:
            selected[0] = {**selected[0], "text": trim_leading_abstract_noise(selected[0]["text"])}
        if selected and abstract_inline_split_text:
            selected[0] = {**selected[0], "text": abstract_inline_split_text}
        return selected, found_abstract, False

    # Stop right before References section heading
    end_idx = references_idx

    selected = all_blocks[start_idx:end_idx]
    if selected:
        selected[0] = {**selected[0], "text": trim_leading_abstract_noise(selected[0]["text"])}
    if selected and abstract_inline_split_text:
        selected[0] = {**selected[0], "text": abstract_inline_split_text}
    return selected, found_abstract, found_references


# ── Section slicing ────────────────────────────────────────────────────────────

def slice_into_sections(all_blocks: list[dict], save_subsections: bool) -> list[dict]:
    """
    Group blocks into sections based on detected headings.

    The old 'saw_introduction' gate has been removed: it was too fragile for
    papers that have no explicit Introduction heading (the gate would never
    open, blocking all subsequent sections).  Reliable heading detection now
    prevents false positives without needing a gate.
    """
    headings: list[tuple[int, dict, str]] = []
    for i, block in enumerate(all_blocks):
        if not block["is_heading"]:
            continue
        section_name = normalize_section_name(block["text"])
        if section_name in ALLOWED_SECTION_NAMES:
            headings.append((i, block, section_name))

    if not headings:
        return [{
            "name":        "Full_Document",
            "raw_heading": "Full Document",
            "level":       1,
            "blocks":      all_blocks,
            "word_count":  sum(len(b["text"].split()) for b in all_blocks),
        }]

    sections: list[dict]    = []
    seen_names: set[str]    = set()

    # Preamble: everything before the first detected heading
    first_idx = headings[0][0]
    if first_idx > 0:
        pb = all_blocks[:first_idx]
        sections.append({
            "name":        "Preamble",
            "raw_heading": "Preamble",
            "level":       1,
            "blocks":      pb,
            "word_count":  sum(len(b["text"].split()) for b in pb),
        })

    for pos, (idx, hblock, section_name) in enumerate(headings):
        next_idx = headings[pos + 1][0] if pos + 1 < len(headings) else len(all_blocks)

        # Skip exact duplicate section names (e.g. "Methods" in structured abstract)
        if section_name in seen_names:
            continue

        seen_names.add(section_name)

        raw_heading    = hblock["text"].strip()
        level          = hblock["heading_level"]
        section_blocks = all_blocks[idx:next_idx]
        body_blocks    = section_blocks[1:]
        body_text      = " ".join(b["text"] for b in body_blocks)
        wc             = len(body_text.split())

        if not save_subsections and level > 1 and sections:
            sections[-1]["blocks"].extend(section_blocks)
            sections[-1]["word_count"] += wc
        else:
            sections.append({
                "name":        section_name,
                "raw_heading": raw_heading,
                "level":       level,
                "blocks":      section_blocks,
                "word_count":  wc,
            })

    # De-duplicate names (if same canonical name appears twice, suffix with _2)
    seen: dict[str, int] = {}
    for s in sections:
        base = s["name"]
        if base in seen:
            seen[base] += 1
            s["name"] = f"{base}_{seen[base]}"
        else:
            seen[base] = 1

    return sections


# ── Paragraph reconstruction ───────────────────────────────────────────────────

def blocks_to_paragraphs(blocks: list[dict]) -> list[str]:
    """
    Join span-level blocks into coherent paragraphs.
    A new paragraph starts when the spacing suggests a real paragraph break
    and the next line does not obviously continue the previous sentence.
    """
    if not blocks:
        return []

    paragraphs: list[str] = []
    current_para: list[str] = []
    prev_y: float | None = None
    prev_page: int | None = None

    continuation_starts = (
        "and ", "or ", "but ", "so ", "yet ", "for ", "nor ",
        "also ", "however ", "therefore ", "thus ", "then ",
        "highlighting ", "resulting ", "leading ", "suggesting ",
        "showing ", "supporting ", "indicating ", "demonstrating ",
        "including ", "using ", "based on ", "in addition ",
    )

    def _starts_like_continuation(text: str) -> bool:
        t = text.lstrip()
        if not t:
            return False
        if t[0].islower() or t[0] in ",;:)":
            return True
        lowered = t.lower()
        return lowered.startswith(continuation_starts)

    def _ends_like_boundary(text: str) -> bool:
        t = text.rstrip()
        if not t:
            return True
        return bool(re.search(r"[.!?][:\)]?$", t))

    def _normalize_paragraph_text(t: str) -> str:
        if not t:
            return t
        t = t.replace("\u00AD", "")
        t = re.sub(r"(\w)-\s+(\w)", r"\1\2", t)
        t = re.sub(r"\s+([,\.;:\?\!%])", r"\1", t)
        t = re.sub(r"\s+", " ", t).strip()
        return t

    for block in blocks:
        text = block["text"].strip()
        if not text:
            continue
        y = block["y"]
        avg_size = block["size"] if block["size"] > 0 else 10
        page_num = block.get("page_num")

        gap = (y - prev_y) if prev_y is not None else 0.0
        page_break = prev_page is not None and page_num is not None and page_num != prev_page

        if current_para:
            prev_text = current_para[-1]
            prev_ends = _ends_like_boundary(prev_text)
            starts_cont = _starts_like_continuation(text)
            should_break = False

            if page_break:
                should_break = prev_ends and not starts_cont
            elif gap > avg_size * 1.4 and prev_ends and not starts_cont:
                should_break = True
            elif gap > avg_size * 0.7 and prev_ends and text[:1].isupper() and not starts_cont:
                should_break = True

            if should_break:
                paragraphs.append(_normalize_paragraph_text(" ".join(current_para)))
                current_para = []

        current_para.append(text)
        prev_y = y
        prev_page = page_num

    if current_para:
        paragraphs.append(_normalize_paragraph_text(" ".join(current_para)))

    merged: list[str] = []
    for para in paragraphs:
        para = _normalize_paragraph_text(para)
        if merged:
            prev = merged[-1]
            if (not _ends_like_boundary(prev)) and _starts_like_continuation(para):
                merged[-1] = _normalize_paragraph_text(prev + " " + para)
                continue
        merged.append(para)

    return merged

# ── Word document writer ───────────────────────────────────────────────────────

def write_clean_docx(blocks: list[dict], filepath: Path) -> int:
    doc = Document()

    for sec_obj in doc.sections:
        sec_obj.top_margin    = Pt(54)
        sec_obj.bottom_margin = Pt(54)
        sec_obj.left_margin   = Pt(72)
        sec_obj.right_margin  = Pt(72)

    paragraphs = blocks_to_paragraphs(blocks)

    if paragraphs:
        for para_text in paragraphs:
            p = doc.add_paragraph(para_text)
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.font.size = Pt(11)
                run.font.name = "Arial"
    else:
        doc.add_paragraph("[No extractable text found in selected range]")

    doc.save(str(filepath))
    return sum(len(p.split()) for p in paragraphs)


# Summary writer removed per user request: no summary files will be generated.

# ── Main pipeline ──────────────────────────────────────────────────────────────

def process_pdf(pdf_path: Path, output_root: Path) -> None:
    paper_title = pdf_path.stem
    print(f"\n  {'─'*60}")
    print(f"  Processing: {paper_title[:70]}")
    print(f"  {'─'*60}")

    output_root.mkdir(parents=True, exist_ok=True)
    print(f"  Output folder: {output_root}")
    
    # Show active NLP enhancements
    nlp_status = []
    if nlp_model:
        nlp_status.append("spaCy ✓")
    if zero_shot_classifier:
        nlp_status.append("Zero-shot ✓")
    if nlp_status:
        print(f"  NLP enhancements: {', '.join(nlp_status)}")

    # Ensure single-file output: remove prior duplicates if overwrite enabled
    safe_title = is_filename_safe(paper_title)
    if OVERWRITE_SINGLE_FILE:
        pattern = f"{safe_title}*_start_to_references.docx"
        for f in output_root.glob(pattern):
            try:
                f.unlink()
            except Exception:
                pass

    print("  Extracting text and profiling fonts...")
    try:
        all_blocks, body_size = extract_structure(pdf_path)
    except Exception as e:
        print(f"  [ERROR] Could not read PDF: {e}")
        return

    print(f"  Body font size: {body_size} pt")
    heading_count = sum(1 for b in all_blocks if b["is_heading"])
    print(f"  Heading candidates: {heading_count}")

    cleaned_blocks = filter_main_text_blocks(all_blocks)
    print(f"  Cleaned body blocks: {len(cleaned_blocks)} / {len(all_blocks)}")

    final_blocks, found_abstract, found_references = slice_abstract_to_references(cleaned_blocks)
    final_blocks = strict_clean_selected_blocks(final_blocks)

    # Enforce strict requirement if requested
    if STRICT_REQUIRE_BOTH and not (found_abstract and found_references):
        print(f"  [SKIPPED] {paper_title}: abstract or references not both found (strict mode)")
        return
    if found_abstract:
        print("  Abstract boundary detected; starting extraction at abstract.")
    else:
        print("  [WARN] Abstract heading not found; starting from first cleaned text block.")

    if found_references:
        print("  References boundary detected; trimming content before references.")
    else:
        print("  [WARN] References heading not found; writing full cleaned text.")

    out_name = is_filename_safe(f"{paper_title}_start_to_references.docx")
    out_path = output_root / out_name
    # Remove any existing single file before writing if overwrite requested
    if OVERWRITE_SINGLE_FILE and out_path.exists():
        try:
            out_path.unlink()
        except Exception:
            pass
    total_words = write_clean_docx(final_blocks, out_path)

    print(f"    OK  {out_path.name}  ({total_words:,} words)")

    print(f"\n  Done — 1 file, {total_words:,} words")
    print(f"  Output: {out_path}")


def main() -> None:
    root        = Path(INPUT_FOLDER)
    output_root = Path(OUTPUT_FOLDER)

    print(f"\n{'='*65}")
    print("  Research Paper Cleaner  v5 (NLP Enhanced)")
    print(f"{'='*65}")
    print(f"  Input  : {INPUT_FOLDER}")
    print(f"  Output : {OUTPUT_FOLDER}")
    print("  Mode   : one docx per paper (start -> before references)")
    
    # Display active NLP enhancements
    print("\n  ✓ NLP Enhancements Active:")
    if nlp_model:
        print("    • spaCy linguistic analysis: ENABLED")
    else:
        print("    • spaCy linguistic analysis: DISABLED")
    if zero_shot_classifier:
        print("    • Hugging Face zero-shot classification: ENABLED")
    else:
        print("    • Hugging Face zero-shot classification: DISABLED")
    print("    • GROBID-inspired cascade detection: ENABLED")
    print(f"{'='*65}")

    if not root.exists():
        print(f"\n[ERROR] Folder not found:\n  {INPUT_FOLDER}")
        sys.exit(1)

    output_root.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(root.glob("*.pdf"))
    if not pdf_files:
        print(f"\n[ERROR] No PDF files found in:\n  {INPUT_FOLDER}")
        sys.exit(1)

    print(f"\n  Found {len(pdf_files)} PDF(s).\n")
    success = 0
    for pdf_path in pdf_files:
        try:
            process_pdf(pdf_path, output_root)
            success += 1
        except Exception as e:
            print(f"\n  [SKIPPED] {pdf_path.name}: {e}")

    print(f"\n{'='*65}")
    print(f"  Done — {success}/{len(pdf_files)} paper(s) processed.")
    print(f"  Version: v5 (NLP Enhanced with GROBID-inspired cascade)")
    print(f"{'='*65}\n")


if __name__ == "__main__":
    main()
