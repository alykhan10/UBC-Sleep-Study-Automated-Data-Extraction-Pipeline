import bisect
import io
import logging
import re
import unicodedata
from pathlib import Path
import fitz
import pandas as pd
from docling.document_converter import DocumentConverter, PdfFormatOption
from docling.datamodel.base_models import InputFormat, DocumentStream
from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

logger = logging.getLogger(__name__)

VALID_TABLE_CAPTION_RE = re.compile(r"^\s*Table\s+(?:[IVXLCDM]+|\d+)\b", re.IGNORECASE)
VALID_FIGURE_CAPTION_RE = re.compile(r"^\s*(?:Figure|Fig\.?)\s+(?:[IVXLCDM]+|\d+)\b", re.IGNORECASE)
ACRONYM_TOKEN_RE = re.compile(r"^[A-Z0-9\-/]{2,14}(?:\s+[A-Z0-9\-/]{2,14})*$")
BATCH_OR_COHORT_RE = re.compile(r"^(?:Batch|Cohort|Set|Group|Phase|Stage)\s+\w+$", re.IGNORECASE)
SECTION_BANNER_LABEL_RE = re.compile(
    r"^(?:up[\s\-]?regulated|down[\s\-]?regulated)(?:\s+(?:genes?|proteins?|metabolites?|pathways?|features?))?$",
    re.IGNORECASE,
)
TABULAR_FIGURE_HINT_RE = re.compile(
    r"\b(?:laboratory\s+data|baseline\s+characteristics|clinical\s+characteristics|demographic|mean\s*±|median\s*\(|centile|interquartile)\b",
    re.IGNORECASE,
)
INDEX_COL_HEADER_RE = re.compile(
    r"^(?:area|spot|band|peak|gel|sample|case|patient|item|row|serial|s\.?)?\s*(?:no\.?|#|id|index)$",
    re.IGNORECASE,
)
AXIS_COL0_HEADER_RE = re.compile(
    r"^(?:variable|characteristic|parameter|measure|biomarker|metabolite|analyte|item|factor|outcome|endpoint|symptom|index)s?$",
    re.IGNORECASE,
)
PATHWAY_PREFIX_RE = re.compile(
    r"^(?:GO:\d+|hsa\d+|mmu\d+|rno\d+|REACTOME|KEGG|WP|BIOCARTA|PID|HALLMARK|GOBP|GOCC|GOMF)\b",
    re.IGNORECASE,
)

# Max distance (pt) below a table to look for a caption that follows its footnotes.
BOTTOM_CAPTION_MAX_GAP = 220.0

# Remove raised reference numbers (e.g. 'obesity51', 'disease48', 'T2D53,54') from table text.
STRIP_CITATION_SUPERSCRIPTS = True
CITATION_TEXT_RE = re.compile(r"^[\d,;\s\-\u2013\u2212\u00b2\u00b3\u00b9\u2070-\u2079]+$")
SUPERSCRIPT_UNICODE_DIGITS = set("\u00b2\u00b3\u00b9\u2070\u2074\u2075\u2076\u2077\u2078\u2079")

# "95%CI" and "(n = 29)" in a header are labels, not numeric data values.
CI_TOKEN_RE = re.compile(r"95\s*%\s*CI", re.IGNORECASE)
SAMPLE_SIZE_RE = re.compile(r"\(?\s*\bn\s*=\s*\d+\s*\)?", re.IGNORECASE)
# A label word such as 'PC1', 'MRS', 'Specific' (starts with a letter, or an opening parenthesis then a letter).
WORDLIKE_TOKEN_RE = re.compile(r"^\(?[A-Za-z][A-Za-z0-9\-/()&,.']*$")
# PDF glyph encoding quirk where '=' renders as '1⁄4' (fraction slash \u2044) or '¼' (\u00bc)
BROKEN_EQUALS_RE = re.compile(r"(?<=\b[nNpPrRtTzZ])\s*(?:1\s*\u2044\s*4|\u00bc)\s*(?=\d)|(?<=\s)(?:1\s*\u2044\s*4|\u00bc)(?=\s*\d)")


def _strip_header_annotations(val: str) -> str:
    """Remove header-only numeric annotations like '95% CI' and '(n = 29)' before checking for data numbers."""
    cleaned = CI_TOKEN_RE.sub("", val)
    cleaned = SAMPLE_SIZE_RE.sub("", cleaned)
    return cleaned.strip()


def _has_data_numbers(vals: list[str]) -> bool:
    """True if any cell holds a real numeric value ('95%CI' or '(n = 29)' in a header doesn't count)."""
    return any(re.search(r"\b\d+[.,]?\d*\b", _strip_header_annotations(v)) for v in vals)


def _is_banner_text(text: str) -> bool:
    """True if every token is a label word ('PC1', 'MRS'), not a value ('3', '0.31', '[0.25,')."""
    tokens = text.split()
    return bool(tokens) and all(WORDLIKE_TOKEN_RE.match(t) for t in tokens)


def _is_section_banner_label(text: str) -> bool:
    """True if a standalone col-0 label is a group/section header (e.g. 'Up-regulated', 'Down-regulated') rather than a wrapped row label."""
    t = text.strip()
    return bool(t) and (bool(SECTION_BANNER_LABEL_RE.match(t)) or bool(BATCH_OR_COHORT_RE.match(t)))


def _is_index_column(col0_header: str, rows: list[list[str]]) -> bool:
    """True when column 0 is a row-number/ID column (e.g. 'Area no.', 'Spot no.', 'No.') with integer IDs."""
    non_empty = [r[0].strip() for r in rows if r and r[0].strip()]
    if len(non_empty) < 2:
        return False
    digit_hits = sum(1 for v in non_empty if re.fullmatch(r"\d+[a-zA-Z]?", v))
    if digit_hits / len(non_empty) < 0.7:
        return False
    return bool(INDEX_COL_HEADER_RE.match(col0_header.strip())) or digit_hits == len(non_empty)


def build_converter(do_ocr: bool = False) -> DocumentConverter:
    """Initialize Docling converter configured for accurate table structure extraction."""
    pipeline_options = PdfPipelineOptions()
    pipeline_options.do_table_structure = True
    pipeline_options.table_structure_options.mode = TableFormerMode.ACCURATE
    pipeline_options.do_ocr = do_ocr

    return DocumentConverter(
        format_options={
            InputFormat.PDF: PdfFormatOption(pipeline_options=pipeline_options)
        }
    )


def _normalize_text(text: str) -> str:
    """Normalize Unicode ligatures, strip soft hyphens/illegal Excel control chars, fix broken '=' / minus / beta glyphs, and clean whitespace."""
    cleaned = text.replace("\u00ad", "")
    # Legacy PDF font encodings often map the copyright symbol '©' to STX (\x02) before a year
    cleaned = re.sub(r"\x02(?=\s*\d{4}\b)", "©", cleaned)
    cleaned = ILLEGAL_CHARACTERS_RE.sub("", cleaned)
    cleaned = BROKEN_EQUALS_RE.sub("=", cleaned)
    cleaned = unicodedata.normalize("NFKC", cleaned)
    cleaned = re.sub(r"\(\s*([nNpPrRtTzZ])\s*1/4\s*(\d+)\s*\)", r"(\1 = \2)", cleaned)
    # Legacy Symbol-font encoding quirk: minus sign encoded as ')' before a number (e.g. ')0.02' -> '-0.02')
    cleaned = re.sub(r"(?:^|(?<=\s))\)(?=\d)", "-", cleaned)
    # Legacy Symbol-font encoding quirk: Greek beta encoded as 'b' in regression headers ('b' or 'SE(b)')
    cleaned = re.sub(r"\bSE\(b\)", "SE(β)", cleaned)
    if cleaned.strip() == "b":
        cleaned = "β"
    return cleaned.strip()


def _to_topleft_bbox(docling_bbox, page_h: float) -> tuple[float, float, float, float]:
    """Normalize Docling BoundingBox (TOPLEFT or BOTTOMLEFT) to PyMuPDF top-left coordinates."""
    origin = str(getattr(docling_bbox, "coord_origin", "BOTTOMLEFT")).upper()
    if "TOPLEFT" in origin:
        x0, y0, x1, y1 = docling_bbox.l, docling_bbox.t, docling_bbox.r, docling_bbox.b
    else:
        x0 = docling_bbox.l
        y0 = page_h - docling_bbox.t
        x1 = docling_bbox.r
        y1 = page_h - docling_bbox.b

    if y0 > y1:
        y0, y1 = y1, y0
    return (x0, y0, x1, y1)


def _get_horizontal_rules(page: fitz.Page) -> list[tuple[float, float, float]]:
    """Return sorted (y, x0, x1) for horizontal vector lines, merging short/dashed segments on the same y."""
    raw_rules: list[tuple[float, float, float]] = []
    for drawing in page.get_drawings():
        rect = drawing.get("rect")
        if not rect:
            continue
        if rect.height <= 5.0 and rect.width >= 4.0:
            raw_rules.append(((rect.y0 + rect.y1) / 2.0, rect.x0, rect.x1))
    raw_rules.sort(key=lambda r: (r[0], r[1]))

    merged: list[tuple[float, float, float]] = []
    for y, rx0, rx1 in raw_rules:
        if merged and abs(y - merged[-1][0]) <= 1.8:
            py, px0, px1 = merged[-1]
            merged[-1] = ((py + y) / 2.0, min(px0, rx0), max(px1, rx1))
        else:
            merged.append((y, rx0, rx1))

    return [r for r in merged if (r[2] - r[1]) >= 40.0]


def _find_side_or_top_caption(page: fitz.Page, bbox: tuple[float, float, float, float]) -> str | None:
    """Recover a 'Table N ...' caption located either directly above or in the left margin of a table."""
    x0, y0, x1, _ = bbox
    blocks = [b for b in page.get_text("blocks") if b[6] == 0]
    blocks.sort(key=lambda b: (b[1], b[0]))

    for idx_b, block in enumerate(blocks):
        bx0, by0, bx1, by1, text = block[0], block[1], block[2], block[3], _normalize_text(block[4])
        if not VALID_TABLE_CAPTION_RE.match(text):
            continue
        is_side = bx0 < x0 - 10.0 and abs(by0 - y0) <= 50.0
        is_top = bx0 >= x0 - 35.0 and bx1 <= x1 + 35.0 and -25.0 <= (y0 - by1) <= 95.0
        if is_side or is_top:
            parts = [text]
            if is_side:
                last_y1 = by1
                for nxt in blocks[idx_b + 1:]:
                    if nxt[0] < x0 - 10.0 and 0 <= (nxt[1] - last_y1) <= 12.0:
                        parts.append(_normalize_text(nxt[4]))
                        last_y1 = nxt[3]
            cleaned = re.sub(r"\s+", " ", " ".join(parts)).strip()
            cleaned = re.sub(r"\s+Number of features?$", "", cleaned).strip()
            return cleaned
    return None


def _is_raster_image_region(page: fitz.Page, docling_bbox) -> bool:
    """True if Docling's 'table' is really an embedded raster image (e.g. a confusion matrix)."""
    tx0, ty0, tx1, ty1 = _to_topleft_bbox(docling_bbox, page.rect.height)
    area = max(1.0, (tx1 - tx0) * (ty1 - ty0))

    covered = 0.0
    try:
        for info in page.get_image_info():
            ix0, iy0, ix1, iy1 = info["bbox"]
            w = min(tx1, ix1) - max(tx0, ix0)
            h = min(ty1, iy1) - max(ty0, iy0)
            if w > 0 and h > 0:
                covered += w * h
    except Exception:
        return False

    if covered / area < 0.5:
        return False

    words_inside = [
        w for w in page.get_text("words")
        if w[0] >= tx0 - 2.0 and w[2] <= tx1 + 6.0 and w[1] >= ty0 - 2.0 and w[3] <= ty1 + 2.0
    ]
    return len(words_inside) < 15


def _page_text_lines(page: fitz.Page) -> list[dict]:
    """Return text lines with bbox, text and block id."""
    out: list[dict] = []
    for b_idx, block in enumerate(page.get_text("dict").get("blocks", [])):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            text = _normalize_text("".join(span.get("text", "") for span in spans))
            if text:
                x0, y0, x1, y1 = line["bbox"]
                size_weight: dict[float, int] = {}
                for span in spans:
                    key = round(float(span.get("size", 0.0)), 1)
                    size_weight[key] = size_weight.get(key, 0) + len(span.get("text", ""))
                size = max(size_weight, key=size_weight.get) if size_weight else 0.0
                out.append({"x0": x0, "y0": y0, "x1": x1, "y1": y1, "text": text, "block": b_idx, "size": size})
    out.sort(key=lambda l: (l["y0"], l["x0"]))
    return out


def _debug_lines_below(page: fitz.Page, bbox: tuple[float, float, float, float], n: int = 6) -> str:
    _, _, _, y1 = bbox
    below = [l for l in _page_text_lines(page) if l["y0"] >= y1 - 5.0][:n]
    return " | ".join(f"[y={l['y0']:.0f} x={l['x0']:.0f}] {l['text'][:60]}" for l in below)


def _debug_lines_above(page: fitz.Page, bbox: tuple[float, float, float, float], n: int = 4) -> str:
    _, y0, _, _ = bbox
    above = [l for l in _page_text_lines(page) if l["y1"] <= y0 + 5.0][-n:]
    return " | ".join(f"[y={l['y0']:.0f} x={l['x0']:.0f}] {l['text'][:60]}" for l in above)


def _find_top_caption_lines(
    page: fitz.Page,
    bbox: tuple[float, float, float, float],
    claimed: set[str] | None = None,
    max_gap: float = 110.0,
) -> str | None:
    x0, y0, x1, _ = bbox
    claimed = claimed or set()
    lines = _page_text_lines(page)

    best = None
    for idx, ln in enumerate(lines):
        if not VALID_TABLE_CAPTION_RE.match(ln["text"]):
            continue
        key = re.sub(r"\s+", " ", ln["text"])[:40]
        if any(key == c[:40] for c in claimed):
            continue
        gap = y0 - ln["y1"]
        if -45.0 <= gap <= max_gap and x0 - 35.0 <= ln["x0"] <= x1:
            if best is None or abs(gap) < abs(best[0]):
                best = (gap, idx)
    if best is None:
        return None

    start = lines[best[1]]
    parts = [start["text"]]
    last_y1 = start["y1"]
    for nxt in lines[best[1] + 1:]:
        if VALID_TABLE_CAPTION_RE.match(nxt["text"]) or VALID_FIGURE_CAPTION_RE.match(nxt["text"]):
            break
        if -4.0 <= (nxt["y0"] - last_y1) <= 6.0 and nxt["x0"] >= x0 - 35.0 and nxt["y0"] < y0 + 45.0:
            parts.append(nxt["text"])
            last_y1 = nxt["y1"]
        else:
            break
    cleaned = re.sub(r"\s+", " ", " ".join(parts)).strip()
    return re.sub(r"\s+Number of features?$", "", cleaned).strip()


FOOTNOTE_START_RE = re.compile(r"^(?:[a-z*\u2020\u2021\u00a7\u00b6]\s?[A-Z(\u2265<>]|Abbreviations?\b|Note[s]?\b|Data are\b)")


def _find_footer_cutoff(page: fitz.Page, bbox: tuple[float, float, float, float]) -> float | None:
    x0, y0, x1, y1 = bbox
    width, height = x1 - x0, y1 - y0
    if width <= 0 or height <= 0:
        return None

    region = [l for l in _page_text_lines(page) if y0 <= l["y0"] <= y1 and l["x0"] >= x0 - 5.0]
    if not region:
        return None

    size_chars: dict[float, int] = {}
    for l in region:
        size_chars[l["size"]] = size_chars.get(l["size"], 0) + len(l["text"])
    body_size = max(size_chars, key=size_chars.get)

    closing_rules = [
        r[0] for r in _get_horizontal_rules(page)
        if (r[2] - r[1]) >= 0.8 * width and r[1] < x1 and r[2] > x0 and (y0 + 0.3 * height) <= r[0] <= y1 + 2.0
    ]
    closing_y = max(closing_rules) if closing_rules else None

    cut = None
    for ln in region:
        if ln["y0"] < y0 + 0.3 * height:
            continue
        if not (x0 - 5.0 <= ln["x0"] <= x0 + 15.0):
            continue
        if _numeric_token_count(ln["text"]) >= 3:
            continue
        line_w = ln["x1"] - ln["x0"]
        marker_hit = bool(FOOTNOTE_START_RE.match(ln["text"]) or VALID_TABLE_CAPTION_RE.match(ln["text"]))
        small_wide = ln["size"] <= body_size - 0.3 and line_w >= 0.70 * width
        under_closing_rule = closing_y is not None and ln["y0"] >= closing_y - 1.0 and line_w >= 0.55 * width
        if (marker_hit and line_w >= 0.55 * width) or small_wide or under_closing_rule:
            if cut is None or ln["y0"] < cut:
                cut = ln["y0"]
    return None if cut is None else cut - 1.0


ACCEPT_FIGURE_PANEL_TABLES = True
FIGURE_PANEL_MAX_GAP = 140.0


def _find_figure_caption_for_region(
    page: fitz.Page, bbox: tuple[float, float, float, float], max_gap: float = FIGURE_PANEL_MAX_GAP
) -> str | None:
    x0, _, x1, y1 = bbox
    lines = _page_text_lines(page)

    best = None
    for idx, ln in enumerate(lines):
        if not VALID_FIGURE_CAPTION_RE.match(ln["text"]):
            continue
        gap = ln["y0"] - y1
        if not (-5.0 <= gap <= max_gap):
            continue
        if ln["x1"] < x0 or ln["x0"] > x1:
            continue
        if best is None or gap < best[0]:
            best = (gap, idx)
    if best is None:
        return None

    start = lines[best[1]]
    parts = [start["text"]]
    last_y1 = start["y1"]
    for nxt in lines[best[1] + 1:]:
        if VALID_TABLE_CAPTION_RE.match(nxt["text"]) or VALID_FIGURE_CAPTION_RE.match(nxt["text"]):
            break
        if -4.0 <= (nxt["y0"] - last_y1) <= 6.0 and nxt["x0"] >= start["x0"] - 5.0:
            parts.append(nxt["text"])
            last_y1 = nxt["y1"]
        else:
            break
    return re.sub(r"\s+", " ", " ".join(parts)).strip()


def _looks_like_data_grid(columns: list[str], rows: list[dict]) -> bool:
    if len(rows) < 5 or len(columns) < 3:
        return False
    first_col = columns[0]
    values = [str(v) for r in rows for k, v in r.items() if k != first_col and str(v).strip()]
    if not values:
        return False
    numeric = sum(1 for v in values if re.search(r"\d", v))
    return numeric / len(values) >= 0.5


def _extract_table_notes(page: fitz.Page, bbox: tuple[float, float, float, float]) -> str:
    x0, y0, x1, y1 = bbox
    lines = _page_text_lines(page)

    size_chars: dict[float, int] = {}
    for ln in lines:
        if y0 <= ln["y0"] < y1 - 1 and ln["x0"] >= x0 - 5.0 and ln["x1"] <= x1 + 10.0:
            size_chars[ln["size"]] = size_chars.get(ln["size"], 0) + len(ln["text"])
    body_size = max(size_chars, key=size_chars.get) if size_chars else None

    notes: list[dict] = []
    last_y1 = y1
    for ln in lines:
        if ln["y0"] < y1 - 1:
            continue
        if ln["x0"] > x1 or ln["x1"] < x0:
            continue
        if VALID_TABLE_CAPTION_RE.match(ln["text"]) or VALID_FIGURE_CAPTION_RE.match(ln["text"]):
            break
        gap = ln["y0"] - last_y1
        if (notes and gap > 8.0) or (not notes and gap > 40.0):
            break
        if body_size is not None and ln["size"] > body_size + 0.4:
            break
        notes.append(ln)
        last_y1 = ln["y1"]
    if not notes:
        return ""

    ymin, ymax = notes[0]["y0"] - 1.0, notes[-1]["y1"] + 1.0
    words = [
        w for w in _page_words_no_citations(page)
        if ymin <= (w[1] + w[3]) / 2.0 <= ymax and w[0] >= x0 - 5.0 and w[2] <= x1 + 10.0
    ]
    text = ""
    for line in _cluster_words_into_lines(words, y_tolerance=3.2):
        text = _join_wrapped(text, " ".join(_normalize_text(w[4]) for w in line).strip())
    return re.sub(r"\s+", " ", text).strip()


def _find_bottom_caption(
    page: fitz.Page,
    bbox: tuple[float, float, float, float],
    claimed: set[str] | None = None,
) -> str | None:
    x0, _, x1, y1 = bbox
    claimed = claimed or set()
    lines = _page_text_lines(page)

    best = None
    for idx, ln in enumerate(lines):
        if not VALID_TABLE_CAPTION_RE.match(ln["text"]):
            continue
        key = re.sub(r"\s+", " ", ln["text"])[:40]
        if any(key == c[:40] for c in claimed):
            continue
        gap = ln["y0"] - y1
        if -5.0 <= gap <= BOTTOM_CAPTION_MAX_GAP and ln["x0"] >= x0 - 35.0 and ln["x0"] <= x1:
            if best is None or gap < best[0]:
                best = (gap, idx)

    if best is None:
        return None

    for ln in lines:
        if (
            VALID_FIGURE_CAPTION_RE.match(ln["text"])
            and -5.0 <= (ln["y0"] - y1) < best[0]
            and x0 - 35.0 <= ln["x0"] <= x1
        ):
            return None

    start = lines[best[1]]
    parts = [start["text"]]
    last_y1 = start["y1"]
    for nxt in lines[best[1] + 1:]:
        if VALID_TABLE_CAPTION_RE.match(nxt["text"]) or VALID_FIGURE_CAPTION_RE.match(nxt["text"]):
            break
        if -4.0 <= (nxt["y0"] - last_y1) <= 6.0 and nxt["x0"] >= x0 - 35.0:
            parts.append(nxt["text"])
            last_y1 = nxt["y1"]
        else:
            break
    cleaned = re.sub(r"\s+", " ", " ".join(parts)).strip()
    return re.sub(r"\s+Number of features?$", "", cleaned).strip()


def _extract_figure_panel_caption_from_text(page: fitz.Page) -> str | None:
    full_page_text = re.sub(r"\s+", " ", _normalize_text(page.get_text("text"))).strip()
    fig_match = re.search(
        r"\b((?:Figure|Fig\.?)\s+(?:[IVXLCDM]+|\d+)[.:]?\s+.*?)(?=\s+(?:Table\s+(?:[IVXLCDM]+|\d+)|Figure\s+(?:[IVXLCDM]+|\d+)|Fig\.?\s+(?:[IVXLCDM]+|\d+)|Introduction|Methods|Results|Discussion|Materials\s+and\s+Methods)\b|$)",
        full_page_text,
        re.IGNORECASE,
    )
    if not fig_match:
        return None

    full_fig_caption = fig_match.group(1).strip()
    if not TABULAR_FIGURE_HINT_RE.search(full_fig_caption):
        return None

    panels = list(re.finditer(r"\(([A-H])\)\s+", full_fig_caption))
    for idx_p, m in enumerate(panels):
        start = m.start()
        end = panels[idx_p + 1].start() if idx_p + 1 < len(panels) else len(full_fig_caption)
        segment = full_fig_caption[start:end].strip()
        if TABULAR_FIGURE_HINT_RE.search(segment):
            return segment

    short_cap = full_fig_caption.split(". ")[0].strip()
    return f"{short_cap} (Embedded Table)"


def _is_abbreviation_table(
    page: fitz.Page | None,
    bbox: tuple[float, float, float, float] | None,
    columns: list[str],
    rows: list[dict],
) -> bool:
    if not columns or not rows:
        return True

    if page is not None and bbox is not None:
        x0, y0, x1, _ = bbox
        for b in page.get_text("blocks"):
            if b[6] != 0:
                continue
            bx0, by0, bx1, by1, text = b[0], b[1], b[2], b[3], _normalize_text(b[4])
            if 0 <= (y0 - by1) <= 45.0 and bx1 >= x0 - 30.0 and bx0 <= x1 + 30.0:
                if re.match(r"^(?:Abbreviations?|Nomenclature|Glossary)\b", text, re.IGNORECASE):
                    return True

    if len(columns) == 2:
        col0_key, col1_key = columns[0], columns[1]
        col0_vals = [v for v in ([col0_key] + [str(r.get(col0_key, "")).strip() for r in rows]) if v]
        col1_vals = [v for v in ([col1_key] + [str(r.get(col1_key, "")).strip() for r in rows]) if v]

        if col0_vals and col1_vals:
            acronym_hits = sum(1 for v in col0_vals if ACRONYM_TOKEN_RE.match(v))
            has_numeric_data = any(re.search(r"\b\d+(?:[.,]\d+)?%?\b", v) for v in col1_vals)
            if acronym_hits / len(col0_vals) >= 0.6 and not has_numeric_data:
                return True

    return False


def _snap_bbox_with_rules(
    page: fitz.Page, docling_bbox, caption_bbox=None
) -> tuple[float, float, float, float]:
    page_h = page.rect.height
    x0, y0, x1, y1 = _to_topleft_bbox(docling_bbox, page_h)

    if caption_bbox is not None:
        cap_x0, _, _, cap_y1 = _to_topleft_bbox(caption_bbox, page_h)
        if cap_x0 >= (x0 - 15.0) and cap_y1 <= (y0 + 35.0):
            y0 = max(y0, cap_y1 + 1.0)

    rules = _get_horizontal_rules(page)
    table_rules = [r for r in rules if r[2] > (x0 + x1) / 2.0 and r[1] < x1 - 20.0]

    top_candidates = [
        r for r in table_rules
        if (y0 - 10.0) <= r[0] <= (y0 + 65.0)
        and (r[2] - r[1]) >= (x1 - x0) * 0.40
    ]
    if top_candidates:
        y0 = top_candidates[0][0] - 1.5
        x0 = top_candidates[0][1] - 1.0
        x1 = max(x1, top_candidates[0][2] + 2.0)
    else:
        span_rules = [
            r for r in table_rules
            if (y0 - 10.0) <= r[0] <= (y1 + 15.0)
            and (r[2] - r[1]) >= (x1 - x0) * 0.40
        ]
        if span_rules:
            x0 = min(r[1] for r in span_rules) - 1.0
            x1 = max(x1, max(r[2] for r in span_rules) + 2.0)

    candidate_bottoms = [
        r for r in table_rules
        if (y0 + 35.0) <= r[0] <= min(page_h - 30.0, y0 + 450.0)
        and abs(r[1] - x0) <= 25.0
    ]
    if candidate_bottoms:
        chosen_bottom = candidate_bottoms[0][0]
        for idx_r, r in enumerate(candidate_bottoms):
            has_close_follower = (
                idx_r + 1 < len(candidate_bottoms)
                and 12.0 <= (candidate_bottoms[idx_r + 1][0] - r[0]) <= 38.0
            )
            if idx_r > 0 and has_close_follower:
                break
            chosen_bottom = r[0]
        if chosen_bottom >= y1 - 12.0:
            y1 = chosen_bottom + 1.0

    return _extend_top_over_banner(page, (x0, y0, x1, y1))


def _extend_top_over_banner(
    page: fitz.Page, bbox: tuple[float, float, float, float]
) -> tuple[float, float, float, float]:
    """If a single short label (e.g. 'Underexpressed proteins') sits in its own band between two full-width rules
    directly above the table's top rule, include that band in the table box."""
    x0, y0, x1, y1 = bbox
    width = x1 - x0
    if width <= 0:
        return bbox
    wide = [r for r in _get_horizontal_rules(page) if (r[2] - r[1]) >= 0.8 * width and r[2] > x0 and r[1] < x1]
    top_y = y0 + 1.5
    if not any(abs(r[0] - top_y) <= 2.5 for r in wide):
        return bbox
    above = [r for r in wide if 8.0 <= top_y - r[0] <= 30.0]
    if not above:
        return bbox
    r_prev = above[-1]
    between = [
        l for l in _page_text_lines(page)
        if l["y0"] > r_prev[0] + 0.5 and l["y1"] < top_y + 1.0 and l["x1"] > x0 and l["x0"] < x1
    ]
    if len(between) != 1:
        return bbox
    l = between[0]
    txt = l["text"]
    if (
        VALID_TABLE_CAPTION_RE.match(txt) or VALID_FIGURE_CAPTION_RE.match(txt) or FOOTNOTE_START_RE.match(txt)
        or (l["x1"] - l["x0"]) > 0.5 * width or not re.match(r"^[A-Za-z]", txt) or _has_data_numbers([txt])
    ):
        return bbox
    return (x0, r_prev[0] - 1.5, x1, y1)


def _cluster_words_into_lines(words: list[tuple], y_tolerance: float = 3.2) -> list[list[tuple]]:
    if not words:
        return []

    words_sorted = sorted(words, key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    lines: list[list[tuple]] = []
    current_line = [words_sorted[0]]
    current_y = (words_sorted[0][1] + words_sorted[0][3]) / 2.0

    for w in words_sorted[1:]:
        wy = (w[1] + w[3]) / 2.0
        if abs(wy - current_y) <= y_tolerance:
            current_line.append(w)
            current_y = sum((item[1] + item[3]) / 2.0 for item in current_line) / len(current_line)
        else:
            lines.append(sorted(current_line, key=lambda item: item[0]))
            current_line = [w]
            current_y = wy

    lines.append(sorted(current_line, key=lambda item: item[0]))
    return lines


def _detect_header_line_count(
    lines: list[list[tuple]],
    assign_fn,
    page: fitz.Page,
    bbox: tuple[float, float, float, float],
) -> int:
    """Determine how many top visual lines (1..8) belong to the table header block."""
    if len(lines) <= 1:
        return 1

    x0, y0, x1, _ = bbox
    rules = _get_horizontal_rules(page)
    # Only consider rules strictly within the header band (10..48pt below top rule), never body separator rules.
    mid_rules = [
        r for r in rules
        if (y0 + 10.0) < r[0] < (y0 + 48.0)
        and (r[2] - r[1]) >= (x1 - x0) * 0.75
    ]

    rule_count = 1
    if mid_rules:
        header_bottom_y = mid_rules[0][0]
        c = sum(
            1 for line in lines
            if (sum((w[1] + w[3]) / 2.0 for w in line) / len(line)) < header_bottom_y
        )
        if 1 <= c <= 8:
            rule_count = c

    count = 1
    max_scan = min(8, len(lines) - 1)
    while count <= max_scan:
        prev_row = assign_fn(lines[count - 1])
        cur_row = assign_fn(lines[count])
        cur_non_empty = [v for v in cur_row if v]
        if not cur_non_empty:
            break

        # Never absorb a line with numeric data values or database/pathway IDs into the header block.
        if _has_data_numbers(cur_non_empty) or any(PATHWAY_PREFIX_RE.match(v) for v in cur_non_empty):
            break

        if count < rule_count:
            count += 1
            continue

        is_paren_or_n_row = all(
            (v.startswith("(") and v.endswith(")"))
            or (v.endswith(")") and "(" not in v)
            or bool(SAMPLE_SIZE_RE.fullmatch(v))
            for v in cur_non_empty
        )

        has_unfinished_prev = any(
            prev_row[i] and cur_row[i] and _label_looks_unfinished(prev_row[i])
            for i in range(len(prev_row))
        )

        col0_continues_header = (
            cur_row[0] != ""
            and not any(cur_row[1:])
            and prev_row[0] != ""
            and not _is_section_banner_label(cur_row[0])
            and (
                _label_looks_unfinished(prev_row[0])
                or cur_row[0][0].islower()
                or (cur_row[0].startswith("(") and cur_row[0].endswith(")"))
            )
        )

        if cur_row[0] != "" and not any(cur_row[1:]) and not col0_continues_header:
            break

        fills_blank_header = any(prev_row[i] == "" and cur_row[i] != "" for i in range(1, len(prev_row)))
        wraps_col_headers = (
            (cur_row[0] == "" or col0_continues_header)
            and any(cur_row[1:])
            and all(
                cur_row[i] == "" or prev_row[i] != "" or fills_blank_header
                for i in range(1, len(prev_row))
            )
        )

        if is_paren_or_n_row or has_unfinished_prev or col0_continues_header or fills_blank_header or wraps_col_headers:
            count += 1
        else:
            break

    return count


def _detect_paired_entity_metric_columns(columns: list[str]) -> list[tuple[str, int, int]] | None:
    num_cols = len(columns)
    if num_cols < 4 or num_cols % 2 != 0:
        return None

    pairs: list[tuple[str, int, int]] = []
    for c in range(0, num_cols, 2):
        left_parts = [p.strip() for p in columns[c].split("::")]
        right_parts = [p.strip() for p in columns[c + 1].split("::")]
        if len(left_parts) != 2 or len(right_parts) != 2:
            return None
        if left_parts[0] != right_parts[0]:
            return None
        if left_parts[1].lower() not in {"name", "gene", "gene symbol", "symbol", "protein", "metabolite", "node", "term", "pathway"}:
            return None
        if right_parts[1].lower() not in {"score", "value", "degree", "weight", "p-value", "pvalue", "count"}:
            return None
        pairs.append((left_parts[0], c, c + 1))

    return pairs if len(pairs) >= 2 else None


def _build_hierarchical_rows(
    columns: list[str],
    merged_rows: list[list[str]],
    has_hierarchical_sections: bool,
    row_meta: list[dict] | None = None,
) -> list[dict]:
    """
    Build JSON row dicts. Emits flat column-keyed dicts when col 0 is a standard entity/index column
    without section hierarchies, or hierarchical '::' keys when nested section/subgroup headers exist.
    """
    num_cols = len(columns)

    paired_blocks = _detect_paired_entity_metric_columns(columns)
    if paired_blocks is not None:
        out_rows: list[dict] = []
        for row in merged_rows:
            row_dict: dict[str, str] = {}
            for grp_name, name_idx, score_idx in paired_blocks:
                entity_val = row[name_idx].strip()
                score_val = row[score_idx].strip()
                if not entity_val and not score_val:
                    continue
                name_sub = columns[name_idx].split("::")[1].strip()
                score_sub = columns[score_idx].split("::")[1].strip()
                if entity_val and score_val:
                    key = f"{grp_name} :: {name_sub} :: {entity_val} :: {score_sub}"
                    row_dict[key] = score_val
                elif entity_val:
                    row_dict[columns[name_idx]] = entity_val
                else:
                    row_dict[columns[score_idx]] = score_val
            if row_dict:
                out_rows.append(row_dict)
        return out_rows

    if not has_hierarchical_sections:
        return [
            {columns[i]: row[i] for i in range(num_cols) if columns[i] and row[i] != ""}
            for row in merged_rows
            if any(row[i] != "" for i in range(num_cols))
        ]

    out_rows = []
    col0_header = columns[0].strip()
    current_section = ""
    current_subgroup = ""
    subgroup_indent_x0: float | None = None
    last_y1: float | None = None

    for idx, row in enumerate(merged_rows):
        row_label = row[0].strip()
        non_empty_indices = [i for i in range(1, num_cols) if row[i].strip()]
        meta = row_meta[idx] if (row_meta and idx < len(row_meta)) else {}
        cur_y0 = meta.get("y0")
        cur_y1 = meta.get("y1")
        cur_x0 = meta.get("col0_x0")

        if last_y1 is not None and cur_y0 is not None and (cur_y0 - last_y1) > 6.5:
            current_section = ""
            current_subgroup = ""
            subgroup_indent_x0 = None

        if not row_label and non_empty_indices == [1] and not re.search(r"\d", row[1]):
            current_section = row[1].strip()
            current_subgroup = ""
            subgroup_indent_x0 = None
            last_y1 = cur_y1
            continue

        if row_label and not non_empty_indices:
            if BATCH_OR_COHORT_RE.match(row_label):
                current_section = row_label
                current_subgroup = ""
                subgroup_indent_x0 = None
            else:
                current_subgroup = row_label
                subgroup_indent_x0 = None
            last_y1 = cur_y1
            continue

        is_pvalue_only_parent = (
            bool(row_label)
            and num_cols >= 3
            and non_empty_indices == [num_cols - 1]
            and "p" in columns[num_cols - 1].lower()
        )
        if is_pvalue_only_parent:
            current_section = ""
            current_subgroup = row_label
            subgroup_indent_x0 = cur_x0
            parent_prefix = " :: ".join(p for p in (col0_header, row_label) if p)
            row_dict = {
                f"{parent_prefix} :: {columns[num_cols - 1]}": row[num_cols - 1].strip()
            }
            out_rows.append(row_dict)
            last_y1 = cur_y1
            continue

        if (
            current_subgroup
            and subgroup_indent_x0 is not None
            and cur_x0 is not None
            and cur_x0 < subgroup_indent_x0 - 2.0
        ):
            current_subgroup = ""
            subgroup_indent_x0 = None

        prefix_parts = [p for p in (col0_header, current_section, current_subgroup, row_label) if p]
        row_prefix = " :: ".join(prefix_parts)

        row_dict = {}
        for i in range(1, num_cols):
            val = row[i].strip()
            if val == "":
                continue
            col_name = columns[i]
            key = f"{row_prefix} :: {col_name}" if (row_prefix and col_name) else (col_name or row_prefix)
            row_dict[key] = val

        if row_dict:
            out_rows.append(row_dict)
        last_y1 = cur_y1

    return out_rows


def _page_words_no_citations(page: fitz.Page) -> list[tuple]:
    """Like page.get_text('words'), but with raised citation numbers removed and Symbol-font glyphs decoded."""
    words: list[tuple] = []
    raw = page.get_text("rawdict")
    for b_idx, block in enumerate(raw.get("blocks", [])):
        if block.get("type") != 0:
            continue
        for l_idx, line in enumerate(block.get("lines", [])):
            spans = [s for s in line.get("spans", []) if s.get("chars")]
            if not spans:
                continue
            main = max(spans, key=lambda s: len(s["chars"]) * float(s.get("size", 0.0)))
            main_size = float(main.get("size", 0.0)) or 1.0
            main_oy = main["origin"][1]

            emitted = ""
            cur_chars: list[str] = []
            cur_box: list[float] | None = None
            w_no = 0

            def flush():
                nonlocal cur_chars, cur_box, w_no
                if cur_chars and cur_box:
                    words.append((cur_box[0], cur_box[1], cur_box[2], cur_box[3], "".join(cur_chars), b_idx, l_idx, w_no))
                    w_no += 1
                cur_chars, cur_box = [], None

            for span in spans:
                span_text = "".join(ch["c"] for ch in span["chars"])
                stripped = span_text.strip()
                size = float(span.get("size", 0.0))
                raised = span["origin"][1] < main_oy - 0.15 * main_size
                small = size < 0.85 * main_size
                unicode_sup = bool(stripped) and all(ch in SUPERSCRIPT_UNICODE_DIGITS for ch in stripped)
                is_sup = unicode_sup or (span is not main and small and (raised or (int(span.get("flags", 0)) & 1)))
                is_cite = bool(stripped) and bool(CITATION_TEXT_RE.match(stripped)) and is_sup

                if is_cite:
                    prev = emitted.rstrip()
                    base = prev[:-1].rstrip() if prev and prev[-1] in "\u2212-\u2013" else prev
                    is_unit = base.endswith("m") and (len(base) == 1 or base[-2] in "/ ckK\u03bc\u00b5")
                    is_exponent = bool(prev) and (
                        prev[-1].isdigit()
                        or (stripped == "2" and prev in {"r", "R"})
                    )
                    if is_unit or is_exponent:
                        is_cite = False

                if is_cite:
                    continue

                is_symbol_font = "symbol" in str(span.get("font", "")).lower()
                for ch in span["chars"]:
                    c = ch["c"]
                    if is_symbol_font:
                        if c == "b":
                            c = "β"
                        elif c == ")":
                            c = "-"
                    if c.isspace():
                        flush()
                        emitted += " "
                        continue
                    x0, y0, x1, y1 = ch["bbox"]
                    if cur_box is None:
                        cur_box = [x0, y0, x1, y1]
                    else:
                        cur_box = [min(cur_box[0], x0), min(cur_box[1], y0), max(cur_box[2], x1), max(cur_box[3], y1)]
                    cur_chars.append(c)
                    emitted += c
            flush()
    return words


CONTINUED_MARK_RE = re.compile(r"^\(?\s*continued\s*\)?\.?$", re.IGNORECASE)
CONTINUED_CAPTION_RE = re.compile(
    r"^\s*Table(?:\s+|(?=\d))((?:[IVXLCDM]+|\d+))\s*[\.\:\-|]?\s*(?:Contd?\.{0,3}|Continued)\b",
    re.IGNORECASE,
)
TABLE_NUMBER_RE = re.compile(r"^\s*Table(?:\s+|(?=\d))((?:[IVXLCDM]+|\d+))\b", re.IGNORECASE)
NUMERIC_TOKEN_ONLY_RE = re.compile(r"^[\d.,%\u00b1()\[\]\-+<>=E\u2212]+$")


def _numeric_token_count(text: str) -> int:
    return sum(1 for tok in text.split() if NUMERIC_TOKEN_ONLY_RE.match(tok))


def _attach_continuations(tables: list[dict]) -> list[dict]:
    def is_cont(t: dict) -> bool:
        return bool(CONTINUED_CAPTION_RE.match((t.get("caption") or "").strip()))

    def number(t: dict) -> str | None:
        m = TABLE_NUMBER_RE.match((t.get("caption") or "").strip())
        return m.group(1).upper() if m else None

    parent_numbers = {number(t) for t in tables if not is_cont(t) and number(t)}
    out: list[dict] = []
    for t in tables:
        if is_cont(t) and number(t) in parent_numbers:
            continue
        out.append(t)
        if not is_cont(t) and number(t):
            out.extend(c for c in tables if is_cont(c) and number(c) == number(t))
    return out


def _merge_continuation_tables_in_json(tables: list[dict]) -> list[dict]:
    merged: list[dict] = []
    for tbl in tables:
        caption = (tbl.get("caption") or "").strip()
        cont_match = CONTINUED_CAPTION_RE.match(caption)
        if cont_match and merged:
            target_num = cont_match.group(1).upper()
            prev_match = TABLE_NUMBER_RE.match((merged[-1].get("caption") or "").strip())
            if prev_match and prev_match.group(1).upper() == target_num:
                merged[-1]["rows"].extend(tbl.get("rows", []))
                merged[-1]["row_count"] = len(merged[-1]["rows"])
                for col in tbl.get("columns", []):
                    if col and col not in merged[-1]["columns"]:
                        merged[-1]["columns"].append(col)
                merged[-1]["column_count"] = len(merged[-1]["columns"])
                pages = merged[-1].setdefault("pages", [merged[-1]["page"]])
                if tbl.get("page") and tbl["page"] not in pages:
                    pages.append(tbl["page"])
                cont_notes = (tbl.get("comments") or "").strip()
                if cont_notes and cont_notes not in (merged[-1].get("comments") or ""):
                    merged[-1]["comments"] = f"{merged[-1].get('comments') or ''} {cont_notes}".strip()
                merged[-1]["markdown"] = pd.DataFrame(merged[-1]["rows"]).to_markdown(index=False)
                continue

        entry = dict(tbl)
        entry["rows"] = list(tbl.get("rows", []))
        entry["columns"] = list(tbl.get("columns", []))
        entry["pages"] = [tbl["page"]] if tbl.get("page") else []
        merged.append(entry)

    return merged


WRAP_MAX_LINE_GAP = 4.0
_UNFINISHED_TAIL_RE = re.compile(
    r"(?:[,/&:(\-\u2010\u2011\u2013]|\b(?:and|or|of|in|with|to|for|the|by|than|at|on|per|vs\.?))$",
    re.IGNORECASE,
)


def _label_looks_unfinished(text: str) -> bool:
    t = text.rstrip()
    if not t:
        return False
    if t.count("(") > t.count(")") or t.count("[") > t.count("]"):
        return True
    return bool(_UNFINISHED_TAIL_RE.search(t))


def _join_wrapped(prev: str, nxt: str) -> str:
    if not prev:
        return nxt
    if prev.endswith(("-", "/", "\u2010", "\u2011", "\u2013")):
        return prev + nxt
    return f"{prev} {nxt}"


def _group_lines_into_rows(
    body_lines: list[list[tuple]], grid, page_h: float, assign_fn=None
) -> list[list[list[tuple]]]:
    singles = [[ln] for ln in body_lines]
    if not grid or len(body_lines) < 2:
        return singles

    bands: list[tuple[float, float]] = []
    for row in grid:
        tops, bots = [], []
        for cell in row:
            if cell is None or not getattr(cell, "bbox", None):
                continue
            if (getattr(cell, "end_row_offset_idx", 1) - getattr(cell, "start_row_offset_idx", 0)) != 1:
                continue
            _, cy0, _, cy1 = _to_topleft_bbox(cell.bbox, page_h)
            if cy1 - cy0 > 0:
                tops.append(cy0)
                bots.append(cy1)
        if tops:
            bands.append((min(tops), max(bots)))
    bands.sort()
    if len(bands) < 2:
        return singles

    for (a0, a1), (b0, b1) in zip(bands, bands[1:]):
        if b0 < a1 - 0.3 * min(a1 - a0, b1 - b0):
            return singles

    def band_of(line: list[tuple]) -> int | None:
        cy = sum((w[1] + w[3]) / 2.0 for w in line) / len(line)
        for i, (t, b) in enumerate(bands):
            if t - 1.5 <= cy <= b + 1.5:
                return i
        return None

    groups: list[list[list[tuple]]] = []
    last_band = None
    for ln in body_lines:
        bi = band_of(ln)
        if bi is not None and groups and bi == last_band:
            if assign_fn is not None:
                prev_cells = assign_fn(groups[-1][-1])
                cur_cells = assign_fn(ln)
                # If cur_cells starts a new record (has its own col-0 label, or shares numeric data columns with prev_cells),
                # never merge it into the previous row even if Docling's row band overlaps.
                starts_new_record = (
                    (cur_cells[0] != "" and prev_cells[0] != "")
                    or any(prev_cells[k] != "" and cur_cells[k] != "" for k in range(1, len(cur_cells)))
                    or (cur_cells[0] != "" and _has_data_numbers(cur_cells[1:]))
                )
                if starts_new_record:
                    groups.append([ln])
                    last_band = bi
                    continue
            groups[-1].append(ln)
        else:
            groups.append([ln])
        last_band = bi
    return groups


SEX_TIER_RE = re.compile(r"^(?:both|male|female|males|females|men|women|overall|all|total)$", re.IGNORECASE)
NOTE_SYMBOLS_RE = re.compile(r"[\u2020\u2021\u00a7\u00b6]")
STRIP_NOTE_SYMBOLS = False


def _strip_note_symbols(text: str) -> str:
    return (NOTE_SYMBOLS_RE.sub("", text) if STRIP_NOTE_SYMBOLS else text).strip()


def _is_sex_tier(cells: list[str]) -> bool:
    vals = [v for v in cells[1:] if v]
    return len(vals) >= 2 and all(SEX_TIER_RE.match(v) for v in vals)


def _cell_looks_unfinished(text: str) -> bool:
    t = text.rstrip()
    return (
        t.count("[") > t.count("]")
        or t.count("(") > t.count(")")
        or t.endswith(("-", "\u2010", "\u2013", "\u2212", "["))
    )


def _is_wrap_continuation(prev: dict, cur: dict) -> bool:
    if cur["y0"] - prev["y1"] > WRAP_MAX_LINE_GAP:
        return False
    cols = [c for c in range(1, len(cur["cells"])) if cur["cells"][c]]
    if not cols:
        return False
    for c in cols:
        p, q = prev["cells"][c], cur["cells"][c]
        if not p:
            return False
        if not (_cell_looks_unfinished(p) or (q.startswith("[") and "[" not in p)):
            return False
    return True


def _merge_block_body(body, assign_fn, grid, page_h: float, num_cols: int, row_rules=None) -> list[dict]:
    def line_y(ln) -> float:
        return sum((w[1] + w[3]) / 2.0 for w in ln) / len(ln)

    use_rules = bool(row_rules) and len(row_rules) >= 3
    if use_rules:
        ys = sorted(row_rules)
        bands: dict[int, list] = {}
        for ln in body:
            bands.setdefault(bisect.bisect_left(ys, line_y(ln)), []).append(ln)
        groups = [sorted(bands[b], key=line_y) for b in sorted(bands)]
    else:
        groups = _group_lines_into_rows(body, grid, page_h, assign_fn=assign_fn)

    rows: list[dict] = []
    for g in groups:
        merged = [""] * num_cols
        for ln in g:
            cells = assign_fn(ln)
            for c in range(num_cols):
                if cells[c]:
                    merged[c] = _join_wrapped(merged[c], cells[c])
        words = [w for ln in g for w in ln]
        rows.append({"cells": merged, "y0": min(w[1] for w in words), "y1": max(w[3] for w in words)})

    if use_rules:
        return rows

    out: list[dict] = []
    for r in rows:
        if out and _is_wrap_continuation(out[-1], r):
            prev = out[-1]
            for c in range(num_cols):
                if r["cells"][c]:
                    prev["cells"][c] = _join_wrapped(prev["cells"][c], r["cells"][c])
            prev["y1"] = r["y1"]
        else:
            out.append(r)
    return out


def _parse_multiblock_table(lines, assign_fn, grid, page_h: float, row_rules=None):
    if len(lines) < 4:
        return None
    cells_per_line = [assign_fn(l) for l in lines]
    num_cols = len(cells_per_line[0])

    starts = [
        k - 1
        for k in range(1, len(lines) - 1)
        if _is_sex_tier(cells_per_line[k]) and any(cells_per_line[k - 1][1:])
    ]
    if not starts:
        return None
    for s in starts:
        if s + 2 >= len(lines):
            return None
        metric = [v for v in cells_per_line[s + 2][1:] if v]
        if len(metric) < 2 or _has_data_numbers(metric):
            return None

    out_cols: list[str] = [""]
    out_rows: list[dict] = []
    seen_cols: set[str] = set()

    for bi, s in enumerate(starts):
        tier_a, tier_b, tier_c = cells_per_line[s], cells_per_line[s + 1], cells_per_line[s + 2]
        end = starts[bi + 1] if bi + 1 < len(starts) else len(lines)
        block_name = _strip_note_symbols(tier_a[0] or tier_b[0])
        predictors = _strip_note_symbols(tier_c[0])

        names = [""] * num_cols
        cohort = ""
        sex = ""
        for c in range(1, num_cols):
            if tier_a[c]:
                cohort = tier_a[c]
            if tier_b[c]:
                sex = tier_b[c]
            if tier_c[c]:
                names[c] = " :: ".join(p for p in (cohort, sex, tier_c[c]) if p)
        for nm in names:
            if nm and nm not in seen_cols:
                seen_cols.add(nm)
                out_cols.append(nm)

        group = ""
        for r in _merge_block_body(lines[s + 3:end], assign_fn, grid, page_h, num_cols, row_rules):
            cells = r["cells"]
            label = _strip_note_symbols(cells[0])
            value_cols = [c for c in range(1, num_cols) if cells[c]]
            if label and not value_cols:
                group = label
                continue
            if not value_cols:
                continue
            prefix = [p for p in (block_name, predictors, group, label) if p]
            row_dict: dict[str, str] = {}
            for c in value_cols:
                if names[c]:
                    row_dict[" :: ".join(prefix + [names[c]])] = cells[c]
            if row_dict:
                out_rows.append(row_dict)

    if not out_rows:
        return None
    logger.info(f"Multi-block table parsed: {len(starts)} block(s), {len(out_cols) - 1} columns, {len(out_rows)} rows.")
    return out_cols, out_rows


SUBTABLE_LABEL_IN_KEYS = True
LEAF_TOKEN_RE = re.compile(r"^(?:[tT]\d+|[\u2013\u2212\-])$")
TIMEPOINT_RE = re.compile(r"^[tT]\d+$")
_DASH_ONLY_RE = re.compile(r"^[\u2013\u2212\-]$")


def _split_line_cells(line: list[tuple], gap: float = 10.0) -> list[dict]:
    cells: list[dict] = []
    for w in sorted(line, key=lambda w: w[0]):
        txt = _normalize_text(w[4])
        if not txt:
            continue
        if cells and w[0] - cells[-1]["x1"] <= gap:
            cells[-1]["text"] += " " + txt
            cells[-1]["x1"] = max(cells[-1]["x1"], w[2])
        else:
            cells.append({"x0": w[0], "x1": w[2], "text": txt})
    return cells


def _is_leaf_header(cells: list[dict]) -> bool:
    if len(cells) < 4 or LEAF_TOKEN_RE.match(cells[0]["text"]):
        return False
    rest = [c["text"] for c in cells[1:]]
    return all(LEAF_TOKEN_RE.match(t) for t in rest) and sum(1 for t in rest if TIMEPOINT_RE.match(t)) >= 2


def _emit_subtable_rows(axis: str, names: list[str], edges: list[float], body: list[list[dict]]) -> list[dict]:
    rows: list[dict] = []
    stack: list[str] = []
    last = "none"
    for cells in body:
        assigned = [""] * len(edges)
        for c in cells:
            idx = 0
            for i, e in enumerate(edges):
                if e <= c["x0"] + 6.0:
                    idx = i
            assigned[idx] = (assigned[idx] + " " + c["text"]).strip()
        label = assigned[0]
        value_cols = [i for i in range(1, len(edges)) if assigned[i]]

        if label and not value_cols:
            if last == "banner":
                stack.append(label)
            elif stack:
                stack[-1] = label
            else:
                stack = [label]
            last = "banner"
            continue
        if not value_cols:
            continue

        prefix = [p for p in [axis] + stack + [label] if p]
        row_dict = {" :: ".join(prefix + [names[i]]): assigned[i] for i in value_cols if names[i]}
        if row_dict:
            rows.append(row_dict)
        last = "data"
    return rows


def _parse_stacked_subtables(lines: list[list[tuple]]):
    if len(lines) < 4:
        return None
    line_cells = [_split_line_cells(l) for l in lines]
    leafs = [j for j, c in enumerate(line_cells) if c and _is_leaf_header(c)]
    if not leafs:
        return None

    left_x = min(c[0]["x0"] for c in line_cells if c)

    parts = []
    for j in leafs:
        g = None
        if j >= 1 and line_cells[j - 1] and line_cells[j - 1][0]["x0"] > left_x + 40.0 \
                and not _has_data_numbers([c["text"] for c in line_cells[j - 1]]):
            g = j - 1
        k = (g if g is not None else j) - 1
        t = k if (k >= 0 and len(line_cells[k]) == 1 and line_cells[k][0]["x0"] <= left_x + 15.0) else None
        start = min(x for x in (t, g, j) if x is not None)
        parts.append((start, line_cells[t][0]["text"] if t is not None else "",
                      line_cells[g] if g is not None else [], line_cells[j], j))

    out_cols: list[str] = [""]
    out_rows: list[dict] = []

    def register(names: list[str]) -> None:
        for nm in names[1:]:
            if nm and nm not in out_cols:
                out_cols.append(nm)

    first_start = parts[0][0]
    if first_start >= 2 and len(line_cells[0]) >= 2 and not _has_data_numbers([c["text"] for c in line_cells[0]]):
        head = line_cells[0]
        names = [c["text"] for c in head]
        edges = [c["x0"] for c in head]
        register(names)
        out_rows += _emit_subtable_rows(head[0]["text"], names, edges, line_cells[1:first_start])

    for pi, (start, title, group_cells, leaf_cells, j) in enumerate(parts):
        end = parts[pi + 1][0] if pi + 1 < len(parts) else len(lines)
        edges = [c["x0"] for c in leaf_cells]
        names = [""] * len(edges)
        for i in range(1, len(edges)):
            leaf = leaf_cells[i]["text"]
            if _DASH_ONLY_RE.match(leaf):
                leaf = "-"
            grp = title
            for gc in group_cells:
                if gc["x0"] <= edges[i] + 8.0:
                    grp = gc["text"]
            names[i] = " :: ".join(p for p in (grp, leaf) if p)
        register(names)
        axis = leaf_cells[0]["text"] if SUBTABLE_LABEL_IN_KEYS else ""
        out_rows += _emit_subtable_rows(axis, names, edges, line_cells[j + 1:end])

    if not out_rows:
        return None
    logger.info(f"Stacked sub-tables parsed: {len(parts) + 1} block(s), {len(out_cols) - 1} columns, {len(out_rows)} rows.")
    return out_cols, out_rows


STAT_DESCRIPTION_RE = re.compile(
    r"\b(?:mean|median|number|values?|data)\s*\((?:%|SD|IQR|range|SEM)\)|\((?:SD|IQR|SEM)\)",
    re.IGNORECASE,
)


def _normalize_stat_header_label(label: str) -> str:
    """'p value' -> 'p-value' (only used for headers that carry the bracketed statistics description)."""
    return re.sub(r"^(p)\s+value\b", r"\1-value", label.strip(), flags=re.IGNORECASE)


def _stat_description_of_row(cells: list[str]) -> str:
    """Text of a header-block line that only describes the statistics ('number (%), mean (SD) or median (IQR)').

    Must NOT match normal wrapped multi-line column headers like 'Sequence coverage (%)' or 'PI / mass (Kd)'.
    """
    if not cells or not cells[0]:
        return ""
    non_empty = [c for c in cells if c]
    if len(non_empty) >= 4:
        return ""
    joined = " ".join(non_empty).strip()
    if not STAT_DESCRIPTION_RE.search(joined):
        return ""
    if re.search(r"\d", re.sub(r"\((?:%|SD|IQR|SEM)\)", "", joined, flags=re.IGNORECASE)):
        return ""
    return re.sub(r"\s+", " ", joined)


def _find_left_margin_caption(page: fitz.Page, bbox: tuple[float, float, float, float]):
    x0, y0, x1, y1 = bbox
    lines = _page_text_lines(page)
    for l in lines:
        if not VALID_TABLE_CAPTION_RE.match(l["text"]) or CONTINUED_CAPTION_RE.match(l["text"]):
            continue
        if not (y0 - 60.0 <= l["y0"] <= y0 + 60.0):
            continue
        cap = [l]
        last = l
        for n in lines:
            if n is l or n["y0"] <= last["y0"]:
                continue
            if (n["block"] == l["block"] or abs(n["x0"] - l["x0"]) <= 4.0) and -4.0 <= n["y0"] - last["y1"] <= 8.0 \
                    and abs(n["x0"] - l["x0"]) <= 6.0 and n["x1"] <= max(c["x1"] for c in cap) + 40.0:
                cap.append(n)
                last = n
        cx0 = min(c["x0"] for c in cap)
        cx1 = max(c["x1"] for c in cap)
        cy1 = max(c["y1"] for c in cap)
        right_of = [o for o in lines if o not in cap and o["x0"] >= cx1 + 6.0 and o["y0"] >= y0 - 5.0 and o["y1"] <= y1 + 5.0]
        if not right_of:
            continue
        blocked = any(
            o not in cap and o["x1"] > cx0 + 1.0 and o["x0"] < cx1 - 1.0 and o["y0"] >= cy1 - 1.0 and o["y0"] <= y1 + 5.0
            for o in lines
        )
        if blocked:
            continue
        text = re.sub(r"\s+", " ", " ".join(c["text"] for c in cap)).strip()
        return text, [(c["x0"], c["y0"], c["x1"], c["y1"]) for c in cap]
    return None


def _reconstruct_table_from_words(
    page: fitz.Page,
    bbox: tuple[float, float, float, float],
    docling_table,
    doc,
    explicit_col_ranges: list[tuple[float, float]] | None = None,
) -> tuple[list[str], list[dict], str, str | None]:
    """Reconstruct clean columns, rows, mode, and any leading embedded caption from exact PDF word coordinates."""
    x0, y0, x1, y1 = bbox

    raw_words = _page_words_no_citations(page) if STRIP_CITATION_SUPERSCRIPTS else []
    if not raw_words:
        raw_words = page.get_text("words")
    table_words = [
        w for w in raw_words
        if w[0] >= x0 - 2.0
        and w[2] <= x1 + 6.0
        and ((w[1] + w[3]) / 2.0) >= y0
        and ((w[1] + w[3]) / 2.0) <= y1
    ]

    if not table_words:
        if docling_table is None:
            return [], [], "EMPTY_WORDS", None
        df = docling_table.export_to_dataframe(doc=doc)
        cols = [_normalize_text(str(c)) for c in df.columns]
        rows = [
            {cols[i]: _normalize_text(str(val)) for i, val in enumerate(row)}
            for row in df.fillna("").values.tolist()
        ]
        return cols, rows, "DOCLING_FALLBACK", None

    side_caption = _find_left_margin_caption(page, bbox)
    if side_caption is not None:
        cap_boxes = side_caption[1]
        table_words = [
            w for w in table_words
            if not any(
                bx0 - 1.0 <= (w[0] + w[2]) / 2.0 <= bx1 + 1.0 and by0 - 1.0 <= (w[1] + w[3]) / 2.0 <= by1 + 1.0
                for bx0, by0, bx1, by1 in cap_boxes
            )
        ]
        if not table_words:
            side_caption = None

    grid = docling_table.data.grid if docling_table is not None else None
    if explicit_col_ranges:
        col_x_ranges = list(explicit_col_ranges)
        num_cols = len(col_x_ranges)
    else:
        num_cols = docling_table.data.num_cols
        col_x_ranges = []
        for c_idx in range(num_cols):
            xs_left = []
            xs_right = []
            for r_idx in range(len(grid)):
                cell = grid[r_idx][c_idx]
                if cell and cell.bbox and (cell.end_col_offset_idx - cell.start_col_offset_idx) == 1:
                    cx0, _, cx1, _ = _to_topleft_bbox(cell.bbox, page.rect.height)
                    cx0 = max(cx0, x0)
                    xs_left.append(cx0)
                    xs_right.append(cx1)
            if xs_left and xs_right:
                col_x_ranges.append((min(xs_left), max(xs_right)))
            else:
                w_step = (x1 - x0) / max(1, num_cols)
                col_x_ranges.append((x0 + c_idx * w_step, x0 + (c_idx + 1) * w_step))

    split_boundaries = [x0 - 4.0]
    for i in range(len(col_x_ranges) - 1):
        mid = (col_x_ranges[i][1] + col_x_ranges[i + 1][0]) / 2.0
        split_boundaries.append(mid)
    split_boundaries.append(x1 + 10.0)

    lines = _cluster_words_into_lines(table_words, y_tolerance=3.2)

    embedded_caption: str | None = side_caption[0] if side_caption is not None else None
    if embedded_caption is None and lines and VALID_TABLE_CAPTION_RE.match(" ".join(_normalize_text(w[4]) for w in lines[0])):
        cap_parts = [" ".join(_normalize_text(w[4]) for w in lines.pop(0))]
        while lines:
            nxt_txt = " ".join(_normalize_text(w[4]) for w in lines[0]).strip()
            # Real column header rows have multiple wide column gutters (>18pt), whereas wrapped caption prose does not.
            sorted_w = sorted(lines[0], key=lambda w: w[0])
            wide_gaps = sum(1 for a, b in zip(sorted_w, sorted_w[1:]) if (b[0] - a[2]) > 18.0)
            if (
                nxt_txt
                and wide_gaps < 2
                and not _has_data_numbers([nxt_txt])
                and len(lines[0]) >= 3
                and (lines[0][0][0] <= x0 + 25.0)
                and (lines[0][-1][2] - lines[0][0][0]) >= (x1 - x0) * 0.45
            ):
                cap_parts.append(nxt_txt)
                lines.pop(0)
            else:
                break
        embedded_caption = re.sub(r"\s+", " ", " ".join(cap_parts)).strip()

    lines = [
        ln for ln in lines
        if not CONTINUED_MARK_RE.match(" ".join(_normalize_text(w[4]) for w in ln).strip())
    ]
    if not lines:
        return [], [], "EMPTY_LINES", embedded_caption

    for k in range(len(lines) - 1, 0, -1):
        trailing_txt = " ".join(_normalize_text(w[4]) for w in lines[k])
        if VALID_TABLE_CAPTION_RE.match(trailing_txt):
            if not embedded_caption:
                embedded_caption = " ".join(
                    " ".join(_normalize_text(w[4]) for w in ln) for ln in lines[k:]
                ).strip()
            lines = lines[:k]
            break
    if not lines:
        return [], [], "EMPTY_LINES", embedded_caption

    def assign_line_to_cols(line_words: list[tuple]) -> list[str]:
        buckets = [[] for _ in range(num_cols)]
        for w in line_words:
            wx_center = (w[0] + w[2]) / 2.0
            assigned = num_cols - 1
            for c_idx in range(num_cols):
                if split_boundaries[c_idx] <= wx_center < split_boundaries[c_idx + 1]:
                    assigned = c_idx
                    break
            buckets[assigned].append(_normalize_text(w[4]))
        return [" ".join(b).strip() for b in buckets]

    stacked = _parse_stacked_subtables(lines)
    if stacked is not None:
        return stacked[0], stacked[1], "WORD_GRID_SUBTABLES", embedded_caption

    row_rules = [
        r[0] for r in _get_horizontal_rules(page)
        if y0 - 2.0 <= r[0] <= y1 + 2.0 and (r[2] - r[1]) >= 0.8 * (x1 - x0)
    ]
    multiblock = _parse_multiblock_table(lines, assign_line_to_cols, grid, page.rect.height, row_rules)
    if multiblock is not None:
        return multiblock[0], multiblock[1], "WORD_GRID_MULTIBLOCK", embedded_caption

    lead_banner = ""
    if len(lines) >= 4:
        r0, r1 = assign_line_to_cols(lines[0]), assign_line_to_cols(lines[1])
        gap_top = max(w[3] for w in lines[0])
        gap_bot = min(w[1] for w in lines[1])
        rule_between = any(
            (gap_top - 1.0) <= r[0] <= (gap_bot + 1.0) and (r[2] - r[1]) >= 0.8 * (x1 - x0)
            for r in _get_horizontal_rules(page)
        )
        r0_non_empty = [v for v in r0 if v]
        is_banner_line = (
            len(r0_non_empty) in (1, 2)
            and all(r0[k] != "" for k in range(len(r0_non_empty)))
            and not _has_data_numbers(r0_non_empty)
            and any(r1[k] != "" for k in range(1, num_cols))
        )
        if rule_between and is_banner_line:
            lead_banner = " ".join(r0_non_empty)
            lines = lines[1:]

    header_line_count = _detect_header_line_count(lines, assign_line_to_cols, page, bbox)
    while 2 <= header_line_count < len(lines) and _stat_description_of_row(assign_line_to_cols(lines[header_line_count])):
        header_line_count += 1
    header_rows = [assign_line_to_cols(lines[i]) for i in range(header_line_count)]
    stat_parts: list[str] = []
    if header_line_count >= 2:
        for r_idx in range(1, len(header_rows)):
            desc = _stat_description_of_row(header_rows[r_idx])
            if desc:
                stat_parts.append(desc)
                header_rows[r_idx] = [""] * num_cols
    stat_note = " ".join(stat_parts).strip()

    if header_line_count >= 2:
        for c in range(num_cols):
            if header_rows[0][c].lower() == "number of":
                for adj in (c, c - 1, c + 1):
                    if 0 <= adj < num_cols and header_rows[1][adj].lower() in {"feature", "features"}:
                        header_rows[0][c] = f"{header_rows[0][c]} {header_rows[1][adj]}"
                        header_rows[1][adj] = ""
                        break

        # Build a lookup of (row_idx, col_idx) cells that belong to a multi-column spanned group in Docling's grid
        spanned_header_cells: set[tuple[int, int]] = set()
        if grid:
            for r_i in range(min(len(header_rows), len(grid))):
                for c_i in range(num_cols):
                    cell = grid[r_i][c_i]
                    if cell and (cell.end_col_offset_idx - cell.start_col_offset_idx) >= 2:
                        for k in range(cell.start_col_offset_idx, min(num_cols, cell.end_col_offset_idx)):
                            spanned_header_cells.add((r_i, k))

        # Fold same-column wrapped header lines across ALL header tiers before resolving spanned group banners.
        for r_idx in range(len(header_rows) - 1):
            for c in range(num_cols):
                if (r_idx, c) in spanned_header_cells:
                    continue
                top_val = header_rows[r_idx][c]
                bot_val = header_rows[r_idx + 1][c]
                if not top_val or not bot_val:
                    continue
                is_col_wrap = (
                    not _has_data_numbers([bot_val])
                    and not PATHWAY_PREFIX_RE.match(bot_val)
                    and (
                        _label_looks_unfinished(top_val)
                        or bot_val[0].islower()
                        or (bot_val.startswith("(") and bot_val.endswith(")"))
                        or bool(SAMPLE_SIZE_RE.fullmatch(bot_val))
                    )
                )
                if is_col_wrap:
                    header_rows[r_idx + 1][c] = _join_wrapped(top_val, bot_val)
                    header_rows[r_idx][c] = ""

        # Resolve spanned group headers across EVERY tier pair (r_idx -> r_idx + 1).
        col_centers = [(col_x_ranges[k][0] + col_x_ranges[k][1]) / 2.0 for k in range(num_cols)]
        for r_idx in range(len(header_rows) - 1):
            spanned_groups: list[tuple[int, int, str]] = []
            if grid and r_idx < len(grid):
                seen_spans: set[tuple[int, int]] = set()
                for c_idx in range(num_cols):
                    cell = grid[r_idx][c_idx]
                    if cell and (cell.end_col_offset_idx - cell.start_col_offset_idx) >= 2:
                        span_key = (cell.start_col_offset_idx, cell.end_col_offset_idx)
                        if span_key in seen_spans:
                            continue
                        seen_spans.add(span_key)
                        lbl = _normalize_text(getattr(cell, "text", ""))
                        if not lbl:
                            lbl = " ".join(
                                header_rows[r_idx][k]
                                for k in range(cell.start_col_offset_idx, min(num_cols, cell.end_col_offset_idx))
                                if header_rows[r_idx][k]
                            ).strip()
                        if lbl and not _label_looks_unfinished(lbl):
                            spanned_groups.append((cell.start_col_offset_idx, min(num_cols, cell.end_col_offset_idx), lbl))

            if spanned_groups:
                for start_c, end_c, grp_label in spanned_groups:
                    child_vals = [header_rows[r_idx + 1][k] for k in range(start_c, end_c)]
                    if any(child_vals):
                        for k in range(start_c, end_c):
                            header_rows[r_idx][k] = ""
                            if header_rows[r_idx + 1][k]:
                                header_rows[r_idx + 1][k] = f"{grp_label} :: {header_rows[r_idx + 1][k]}"
                            else:
                                header_rows[r_idx + 1][k] = grp_label
                continue

            tier_clusters: list[dict] = []
            for w in sorted(lines[r_idx], key=lambda item: item[0]):
                txt = _normalize_text(w[4])
                if not txt:
                    continue
                if tier_clusters and (w[0] - tier_clusters[-1]["x1"]) <= 14.0:
                    tier_clusters[-1]["text"] += " " + txt
                    tier_clusters[-1]["x1"] = max(tier_clusters[-1]["x1"], w[2])
                else:
                    tier_clusters.append({"x0": w[0], "x1": w[2], "text": txt})

            mapped_any_span = False
            if len(tier_clusters) < sum(1 for k in range(num_cols) if header_rows[r_idx][k]):
                for cl in tier_clusters:
                    if _label_looks_unfinished(cl["text"]):
                        continue
                    covered_cols = [
                        k for k in range(num_cols)
                        if (cl["x0"] - 12.0) <= col_centers[k] <= (cl["x1"] + 12.0)
                    ]
                    if len(covered_cols) >= 2 and any(header_rows[r_idx + 1][k] for k in covered_cols):
                        for k in covered_cols:
                            header_rows[r_idx][k] = ""
                            if header_rows[r_idx + 1][k]:
                                header_rows[r_idx + 1][k] = f"{cl['text']} :: {header_rows[r_idx + 1][k]}"
                            else:
                                header_rows[r_idx + 1][k] = cl["text"]
                        mapped_any_span = True

            if not mapped_any_span:
                # Only treat top-row labels in cols 1..num_cols-1 as group banners; col 0 is the row-label header (e.g. 'Accession').
                non_empty_top_cols = [k for k in range(1, num_cols) if header_rows[r_idx][k]]
                has_adjacent_top_headers = any(
                    (k + 1) in non_empty_top_cols for k in non_empty_top_cols
                )
                has_sparse_top_groups = (
                    len(non_empty_top_cols) >= 1
                    and not has_adjacent_top_headers
                    and any(header_rows[r_idx][k] == "" and header_rows[r_idx + 1][k] != "" for k in range(1, num_cols))
                    and not all(
                        (header_rows[r_idx + 1][k].startswith("(") and header_rows[r_idx + 1][k].endswith(")"))
                        or bool(SAMPLE_SIZE_RE.fullmatch(header_rows[r_idx + 1][k]))
                        for k in range(1, num_cols)
                        if header_rows[r_idx + 1][k]
                    )
                )
                if has_sparse_top_groups:
                    current_grp = ""
                    for k in range(1, num_cols):
                        if header_rows[r_idx][k]:
                            if header_rows[r_idx + 1][k] == "" and (k + 1 >= num_cols or header_rows[r_idx][k + 1] != ""):
                                current_grp = ""
                                continue
                            current_grp = header_rows[r_idx][k]
                            header_rows[r_idx][k] = ""
                        if current_grp and header_rows[r_idx + 1][k]:
                            header_rows[r_idx + 1][k] = f"{current_grp} :: {header_rows[r_idx + 1][k]}"
                        elif current_grp:
                            header_rows[r_idx + 1][k] = current_grp

        # If a 2-tier header stacks distinct uppercase/ID tokens in cols 1..N (e.g., 'GSE135917' above 'GPL6244'),
        # join them consistently with ' :: ' across all columns.
        for r_idx in range(len(header_rows) - 1):
            stacked_cols = [
                k for k in range(1, num_cols)
                if header_rows[r_idx][k] and header_rows[r_idx + 1][k]
                and not _label_looks_unfinished(header_rows[r_idx][k])
                and not header_rows[r_idx + 1][k][0].islower()
                and not header_rows[r_idx + 1][k].startswith("(")
            ]
            if len(stacked_cols) >= 2:
                for k in stacked_cols:
                    header_rows[r_idx + 1][k] = f"{header_rows[r_idx][k]} :: {header_rows[r_idx + 1][k]}"
                    header_rows[r_idx][k] = ""

    header_cells = []
    for c in range(num_cols):
        h_txt = ""
        for row in header_rows:
            if row[c]:
                h_txt = _join_wrapped(h_txt, row[c])
        header_cells.append(h_txt.strip())

    header_cells = [re.sub(r"(?<=\d)\s*:\s*(?=\d)", ":", h) for h in header_cells]   # 'Ratio 115 : 114' -> 'Ratio 115:114'
    if lead_banner:
        header_cells[0] = f"{lead_banner} :: {header_cells[0]}" if header_cells[0] else lead_banner

    if stat_note:
        for c in range(1, num_cols):
            if header_cells[c]:
                header_cells[c] = f"{_normalize_stat_header_label(header_cells[c])} [{stat_note}]"

    body_lines_visual = lines[header_line_count:]
    if header_cells[0] != "":
        row_groups = _group_lines_into_rows(
            body_lines_visual, grid, page.rect.height, assign_fn=assign_line_to_cols
        )
    else:
        row_groups = [[ln] for ln in body_lines_visual]

    body_lines = [[w for ln in g for w in ln] for g in row_groups]
    raw_rows = []
    for g in row_groups:
        per_line = [assign_line_to_cols(ln) for ln in g]
        merged_cells = []
        for c in range(num_cols):
            txt = ""
            for cells in per_line:
                if cells[c]:
                    txt = _join_wrapped(txt, cells[c])
            merged_cells.append(txt)
        raw_rows.append(merged_cells)

    col0_is_index = _is_index_column(header_cells[0], raw_rows)

    col0_right = split_boundaries[1] if len(split_boundaries) > 1 else x1
    col0_width = max(1.0, col0_right - split_boundaries[0])

    def _col0_left_edge(line_words: list[tuple]) -> float | None:
        xs = [w[0] for w in line_words if (w[0] + w[2]) / 2.0 < col0_right]
        return min(xs) if xs else None

    def _col0_right_edge(line_words: list[tuple]) -> float | None:
        xs = [w[2] for w in line_words if (w[0] + w[2]) / 2.0 < col0_right]
        return max(xs) if xs else None

    cleaned_rows: list[list[str]] = []
    cleaned_meta: list[dict] = []
    for line_idx, row_vals in enumerate(raw_rows):
        line_words = body_lines[line_idx]
        line_x0 = min(w[0] for w in line_words)
        line_x1 = max(w[2] for w in line_words)
        line_y0 = min(w[1] for w in line_words)
        line_y1 = max(w[3] for w in line_words)
        line_center = (line_x0 + line_x1) / 2.0
        table_center = (x0 + x1) / 2.0
        meta = {
            "y0": line_y0,
            "y1": line_y1,
            "col0_x0": _col0_left_edge(line_words),
            "col0_x1": _col0_right_edge(line_words),
            "spill": any(row_vals[1:]),
        }

        full_text = " ".join(v for v in row_vals if v).strip()
        non_empty_cols = [i for i, v in enumerate(row_vals) if v]

        # When col 0 is an index column (e.g. 'Area no.' = 1, 2, 3...), handle wrapped col-1 entity names
        # (e.g. 'Carbonmonoxy (T-state)', '3 precursor') and secondary sub-rows sharing the same entity.
        if col0_is_index and row_vals[0] == "" and cleaned_rows:
            if non_empty_cols == [1]:
                cleaned_rows[-1][1] = _join_wrapped(cleaned_rows[-1][1], row_vals[1])
                cleaned_meta[-1]["y1"] = line_y1
                continue
            if any(row_vals[2:]):
                if row_vals[1] == "" and cleaned_rows[-1][1]:
                    row_vals = list(row_vals)
                    row_vals[0] = cleaned_rows[-1][0]
                    row_vals[1] = cleaned_rows[-1][1]
                elif row_vals[1] != "" and cleaned_rows[-1][1]:
                    row_vals = list(row_vals)
                    row_vals[0] = cleaned_rows[-1][0]
                cleaned_rows.append(row_vals)
                cleaned_meta.append(meta)
                continue

        is_parenthetical_unit_wrap = (
            cleaned_rows
            and any(cleaned_rows[-1][1:])
            and row_vals[0] != ""
            and not any(row_vals[2:])
            and (line_y0 - cleaned_meta[-1]["y1"]) <= WRAP_MAX_LINE_GAP
            and full_text.startswith("(")
            and full_text.endswith(")")
        )
        if is_parenthetical_unit_wrap:
            cleaned_rows[-1][0] = _join_wrapped(cleaned_rows[-1][0], full_text)
            cleaned_meta[-1]["y1"] = line_y1
            if meta["col0_x1"] is not None:
                cleaned_meta[-1]["col0_x1"] = max(cleaned_meta[-1]["col0_x1"] or 0.0, meta["col0_x1"])
            continue

        # Fold wrapped text lines in middle columns (e.g., 'Description' in GO/KEGG enrichment tables) into the preceding data row
        if (
            cleaned_rows
            and row_vals[0] == ""
            and non_empty_cols
            and all(c >= 1 for c in non_empty_cols)
            and any(cleaned_rows[-1][k] for k in range(1, num_cols))
            and (line_y0 - cleaned_meta[-1]["y1"]) <= WRAP_MAX_LINE_GAP
            and not _has_data_numbers([row_vals[c] for c in non_empty_cols])
        ):
            for c in non_empty_cols:
                cleaned_rows[-1][c] = _join_wrapped(cleaned_rows[-1][c], row_vals[c])
            cleaned_meta[-1]["y1"] = line_y1
            continue

        if (
            non_empty_cols == [0]
            and cleaned_rows
            and any(cleaned_rows[-1][1:])
            and cleaned_meta[-1]["col0_x1"] is not None
            and (line_y0 - cleaned_meta[-1]["y1"]) <= WRAP_MAX_LINE_GAP
            and (
                _label_looks_unfinished(cleaned_rows[-1][0])
                or cleaned_meta[-1]["col0_x1"] >= col0_right - 0.20 * col0_width
                or row_vals[0][0].islower()
            )
        ):
            cleaned_rows[-1][0] = _join_wrapped(cleaned_rows[-1][0], row_vals[0])
            cleaned_meta[-1]["y1"] = line_y1
            if meta["col0_x1"] is not None:
                cleaned_meta[-1]["col0_x1"] = max(cleaned_meta[-1]["col0_x1"] or 0.0, meta["col0_x1"])
            continue

        is_left_wide_subheader = (
            not col0_is_index
            and num_cols >= 3
            and row_vals[0] != ""
            and not any(row_vals[2:])
            and _is_banner_text(full_text)
        )
        if is_left_wide_subheader:
            banner_row = [""] * num_cols
            banner_row[0] = full_text
            cleaned_rows.append(banner_row)
            cleaned_meta.append(meta)
            continue

        is_centered_subheader = (
            not col0_is_index
            and num_cols >= 3
            and abs(line_center - table_center) < 35.0
            and line_x0 > x0 + 40.0
            and not any(ch.isdigit() for ch in full_text)
        )
        if is_centered_subheader:
            subheader_row = [""] * num_cols
            subheader_row[1] = full_text
            cleaned_rows.append(subheader_row)
            cleaned_meta.append(meta)
            continue

        is_top_aligned_wrap = (
            non_empty_cols == [0]
            and cleaned_rows
            and any(cleaned_rows[-1][1:])
            and (line_y0 - cleaned_meta[-1]["y1"]) <= WRAP_MAX_LINE_GAP
            and (
                row_vals[0][0].islower()
                or row_vals[0].startswith(("(", "Indian/", "receptor"))
            )
        )

        if is_top_aligned_wrap:
            cleaned_rows[-1][0] = f"{cleaned_rows[-1][0]} {row_vals[0]}".strip()
            cleaned_meta[-1]["y1"] = line_y1
            if meta["col0_x1"] is not None:
                cleaned_meta[-1]["col0_x1"] = max(cleaned_meta[-1]["col0_x1"] or 0.0, meta["col0_x1"])
            continue

        cleaned_rows.append(row_vals)
        cleaned_meta.append(meta)

    merged_rows: list[list[str]] = []
    merged_meta: list[dict] = []
    skip_next = False
    for i in range(len(cleaned_rows)):
        if skip_next:
            skip_next = False
            continue

        curr = cleaned_rows[i]
        curr_m = dict(cleaned_meta[i])
        if i + 1 < len(cleaned_rows):
            nxt = cleaned_rows[i + 1]
            curr_non_empty = [idx for idx, v in enumerate(curr) if v]
            nxt_has_values = any(nxt[1:])
            nxt_col0 = nxt[0]

            continues_by_text = (
                bool(nxt_col0)
                and not _is_section_banner_label(curr[0])
                and (nxt_col0[0].islower() or nxt_col0.startswith(("(", "Indian/")))
                and not curr[0][0].islower()
            )
            continues_by_geometry = (
                bool(nxt_col0)
                and not _is_section_banner_label(curr[0])
                and not cleaned_meta[i]["spill"]
                and _label_looks_unfinished(curr[0])
                and (cleaned_meta[i + 1]["y0"] - cleaned_meta[i]["y1"]) <= WRAP_MAX_LINE_GAP
            )

            if (
                curr_non_empty == [0]
                and nxt_has_values
                and (continues_by_text or continues_by_geometry)
            ):
                combined = [_join_wrapped(curr[0], nxt_col0)] + nxt[1:]
                curr_m["y1"] = cleaned_meta[i + 1]["y1"]
                merged_rows.append(combined)
                merged_meta.append(curr_m)
                skip_next = True
                continue

        merged_rows.append(curr)
        merged_meta.append(curr_m)

    if num_cols >= 3 and header_cells[0] == "" and header_cells[1] == "" and any(r[1] for r in merged_rows):
        col0_entries = [r[0].strip() for r in merged_rows if r[0].strip()]
        if 1 <= len(col0_entries) <= 2 and all(
            not any(ch.isdigit() for ch in entry) for entry in col0_entries
        ):
            axis_label = " ".join(col0_entries)
            axis_prefix = re.sub(r"\s+method$", "", axis_label, flags=re.IGNORECASE).strip()

            normalized_rows: list[list[str]] = []
            normalized_meta: list[dict] = []
            current_subgroup = ""
            for r, m in zip(merged_rows, merged_meta):
                if r[1].strip():
                    current_subgroup = r[1].strip()
                if not current_subgroup or not any(r[2:]):
                    continue
                normalized_rows.append([current_subgroup] + r[2:])
                normalized_meta.append(m)

            if normalized_rows:
                header_cells = [axis_prefix] + header_cells[2:]
                merged_rows = normalized_rows
                merged_meta = normalized_meta
                num_cols -= 1

    has_standalone_col0_banners = (
        not col0_is_index
        and any(
            (r[0].strip() != "" and not any(r[k].strip() for k in range(1, num_cols)))
            for r in merged_rows
        )
    )
    col0_base_header = header_cells[0].split("::")[-1].strip()
    has_named_col0_axis = bool(AXIS_COL0_HEADER_RE.match(col0_base_header)) and not col0_is_index
    has_hierarchical_sections = has_named_col0_axis or (
        has_standalone_col0_banners
        and (
            header_cells[0] == ""
            or any(
                _is_section_banner_label(r[0])
                for r in merged_rows
                if r[0].strip() != "" and not any(r[k].strip() for k in range(1, num_cols))
            )
        )
    )

    columns: list[str] = []
    seen: dict[str, int] = {}
    for idx, h in enumerate(header_cells):
        if idx == 0 and h == "" and has_hierarchical_sections:
            columns.append("")
            continue
        col_name = h if h else f"Column_{idx + 1}"
        if col_name in seen:
            seen[col_name] += 1
            columns.append(f"{col_name}_{seen[col_name]}")
        else:
            seen[col_name] = 0
            columns.append(col_name)

    row_dicts = _build_hierarchical_rows(columns, merged_rows, has_hierarchical_sections, merged_meta)
    return columns, row_dicts, "WORD_GRID_RECONSTRUCTED", embedded_caption


def _infer_column_x_ranges_from_words(
    page: fitz.Page, bbox: tuple[float, float, float, float]
) -> list[tuple[float, float]]:
    """Infer column (x0, x1) ranges from header-line word spacing when Docling missed a wide vector table."""
    x0, y0, x1, y1 = bbox
    raw_words = _page_words_no_citations(page) if STRIP_CITATION_SUPERSCRIPTS else page.get_text("words")
    words = [
        w for w in raw_words
        if w[0] >= x0 - 2.0
        and w[2] <= x1 + 6.0
        and y0 <= ((w[1] + w[3]) / 2.0) <= y1
    ]
    lines = _cluster_words_into_lines(words, y_tolerance=3.2)
    if not lines:
        return []

    header_line = sorted(lines[0], key=lambda w: w[0])
    clusters: list[tuple[float, float]] = []
    for w in header_line:
        if clusters and (w[0] - clusters[-1][1]) <= 11.5:
            clusters[-1] = (clusters[-1][0], max(clusters[-1][1], w[2]))
        else:
            clusters.append((w[0], w[2]))

    refined: list[tuple[float, float]] = []
    for cx0, cx1 in clusters:
        inside = sorted(
            (w[0], w[2]) for w in words if cx0 - 1.0 <= (w[0] + w[2]) / 2.0 <= cx1 + 1.0
        )
        pieces: list[tuple[float, float]] = []
        if inside:
            start, end = inside[0]
            for a, b in inside[1:]:
                if a - end >= 6.0:
                    pieces.append((start, end))
                    start, end = a, b
                else:
                    end = max(end, b)
            pieces.append((start, end))
        refined.extend(pieces if len(pieces) > 1 else [(cx0, cx1)])
    return refined


def _scan_body_bottom(
    page: fitz.Page, top_y: float, header_rule_y: float, x_lo: float, x_hi: float
) -> float | None:
    """Bottom of a table that has NO closing rule: walk the rows under the header rule until the font size
    changes (footnotes are set smaller), a caption starts, or the row spacing jumps."""
    lines = [
        l for l in _page_text_lines(page)
        if l["y0"] >= top_y - 1.0 and l["x1"] >= x_lo - 2.0 and l["x0"] <= x_hi + 2.0
    ]
    head_sizes = sorted(l["size"] for l in lines if l["y1"] <= header_rule_y + 1.0 and l["size"] > 0)
    if not head_sizes:
        return None
    head_size = head_sizes[len(head_sizes) // 2]

    groups: list[dict] = []
    for l in sorted((l for l in lines if l["y0"] >= header_rule_y - 1.0), key=lambda l: (l["y0"], l["x0"])):
        yc = (l["y0"] + l["y1"]) / 2.0
        if groups and abs(yc - groups[-1]["yc"]) <= 3.5:
            groups[-1]["lines"].append(l)
            groups[-1]["y1"] = max(groups[-1]["y1"], l["y1"])
        else:
            groups.append({"yc": yc, "y1": l["y1"], "lines": [l]})

    bottom = None
    prev = None
    pitches: list[float] = []
    for g in groups:
        sizes = sorted(l["size"] for l in g["lines"])
        if abs(sizes[len(sizes) // 2] - head_size) > 0.8:
            break
        text = " ".join(l["text"] for l in g["lines"])
        if VALID_TABLE_CAPTION_RE.match(text) or VALID_FIGURE_CAPTION_RE.match(text):
            break
        if prev is not None:
            pitch = g["yc"] - prev["yc"]
            if len(pitches) >= 2 and pitch > 2.2 * sorted(pitches)[len(pitches) // 2]:
                break
            pitches.append(pitch)
        prev = g
        bottom = g["y1"]
    return bottom


def _simple_table_from_words(
    page: fitz.Page, bbox: tuple[float, float, float, float], col_ranges: list[tuple[float, float]]
) -> tuple[list[str], list[dict]]:
    """Plain word-grid reader used when the full reconstruction yields nothing: header line(s), then one row per line.

    Keys follow the usual pattern '<first-column header> :: [section ::] <row label> :: <column header>'.
    """
    x0, y0, x1, y1 = bbox
    words = [
        w for w in _page_words_no_citations(page)
        if w[0] >= x0 - 2.0 and w[2] <= x1 + 6.0 and y0 <= (w[1] + w[3]) / 2.0 <= y1
    ]
    lines = _cluster_words_into_lines(words, y_tolerance=3.2)
    n = len(col_ranges)
    if len(lines) < 2 or n < 2:
        return [], []

    bounds = [x0 - 4.0] + [(col_ranges[i][1] + col_ranges[i + 1][0]) / 2.0 for i in range(n - 1)] + [x1 + 10.0]

    def assign(line: list[tuple]) -> list[str]:
        buckets: list[list[str]] = [[] for _ in range(n)]
        for w in sorted(line, key=lambda t: t[0]):
            xc = (w[0] + w[2]) / 2.0
            idx = next((i for i in range(n) if bounds[i] <= xc < bounds[i + 1]), n - 1)
            buckets[idx].append(_normalize_text(w[4]))
        return [" ".join(b).strip() for b in buckets]

    grid = [assign(l) for l in lines]
    n_head = 1
    while n_head < min(3, len(grid) - 1) and grid[n_head][0] == "" and not _has_data_numbers([c for c in grid[n_head] if c]):
        n_head += 1
    columns: list[str] = []
    for c in range(n):
        txt = ""
        for r in range(n_head):
            if grid[r][c]:
                txt = _join_wrapped(txt, grid[r][c])
        columns.append(txt.strip())
    first = columns[0]

    rows: list[dict] = []
    section = ""
    pending_label = ""
    last_row: dict[str, str] | None = None
    last_prefix = ""
    body = grid[n_head:]
    for i, cells in enumerate(body):
        label, data = cells[0], cells[1:]
        has_data = any(data)
        if label and not has_data:
            nxt = body[i + 1] if i + 1 < len(body) else None
            if nxt is not None and nxt[0] == "" and any(nxt[1:]):
                pending_label = _join_wrapped(pending_label, label)
            else:
                section = label
                pending_label = ""
            continue
        if not has_data:
            continue
        if not label and last_row is not None and not pending_label:
            for c in range(1, n):
                if data[c - 1]:
                    key = f"{last_prefix} :: {columns[c] or f'Column_{c + 1}'}"
                    if key in last_row:
                        last_row[key] = _join_wrapped(last_row[key], data[c - 1])
            continue
        full_label = _join_wrapped(pending_label, label) if pending_label else label
        pending_label = ""
        prefix = " :: ".join(p for p in (first, section, full_label) if p)
        row: dict[str, str] = {}
        for c in range(1, n):
            if data[c - 1]:
                row[f"{prefix} :: {columns[c] or f'Column_{c + 1}'}"] = data[c - 1]
        if row:
            rows.append(row)
            last_row, last_prefix = row, prefix
    return columns, rows


STRICT_TABLE_CAPTION_RE = re.compile(
    r"^\s*Table\s+(?:[IVXLCDM]+|\d+)(?:\s*[.:|\u2014\u2013-]|\s+[A-Z\u00c0-\u00de(])", re.IGNORECASE
)


def _is_strict_table_caption(text: str) -> bool:
    """A real caption ('Table 3. Diagnostic ...', 'Table 2  Baseline data ...'), not a sentence such as 'Table 2 shows ...'."""
    t = text.strip()
    m = re.match(r"^\s*Table\s+(?:[IVXLCDM]+|\d+)\b\s*(.?)", t, re.IGNORECASE)
    if not m:
        return False
    rest = t[m.end(0) - len(m.group(1)):] if m.group(1) else ""
    if not rest:
        return True
    if rest[0] in ".:|\u2014\u2013-":
        return True
    return rest[0].isupper() or rest[0] == "("


def _rule_based_table_region(
    page: fitz.Page, rules: list[tuple[float, float, float]], cap_bottom: float
) -> tuple[float, float, float, float] | None:
    """Table box from the horizontal rules that sit directly under a caption (top rule + header rule [+ closing rule])."""
    below_rules = [
        r for r in rules
        if (cap_bottom - 2.0) <= r[0] <= (cap_bottom + 420.0) and (r[2] - r[1]) >= 200.0
    ]
    if len(below_rules) < 2 or (below_rules[0][0] - cap_bottom) > 60.0:
        return None

    top_rule = below_rules[0]
    bottom_rule = None
    for r in below_rules[1:]:
        if (r[0] - top_rule[0]) >= 35.0:
            bottom_rule = r
            break
    header_rule = next((r for r in below_rules[1:] if 4.0 <= (r[0] - top_rule[0]) < 35.0), None)

    text_bottom = None
    if header_rule is not None:
        text_bottom = _scan_body_bottom(page, top_rule[0], header_rule[0], top_rule[1], top_rule[2])
    if bottom_rule is not None and text_bottom is not None and bottom_rule[0] > text_bottom + 25.0:
        bottom_rule = None

    if bottom_rule is not None:
        return (
            min(top_rule[1], bottom_rule[1]) - 1.0,
            top_rule[0] - 1.5,
            max(top_rule[2], bottom_rule[2]) + 2.0,
            bottom_rule[0] + 1.0,
        )
    if text_bottom is not None and (text_bottom - top_rule[0]) >= 20.0:
        return (top_rule[1] - 1.0, top_rule[0] - 1.5, top_rule[2] + 2.0, text_bottom + 1.5)
    return None


def _text_only_table_region(
    page: fitz.Page, cap_bottom: float
) -> tuple[float, float, float, float] | None:
    """Table box found from the words alone (no usable rules): a multi-column header line right under the caption,
    followed by rows set in the same type size that contain numbers; the (smaller) footnotes end the table."""
    words = [w for w in _page_words_no_citations(page) if (w[1] + w[3]) / 2.0 >= cap_bottom - 1.0]
    lines = _cluster_words_into_lines(words, y_tolerance=3.2)
    if len(lines) < 4:
        return None

    def height(line: list[tuple]) -> float:
        hs = sorted(w[3] - w[1] for w in line)
        return hs[len(hs) // 2]

    def n_clusters(line: list[tuple]) -> int:
        ws = sorted(line, key=lambda w: w[0])
        n, end = 1, ws[0][2]
        for w in ws[1:]:
            if w[0] - end > 11.5:
                n += 1
            end = max(end, w[2])
        return n

    first_y = min((w[1] + w[3]) / 2.0 for w in lines[0])
    if first_y - cap_bottom > 45.0 or n_clusters(lines[0]) < 3:
        return None

    head_h = height(lines[0])
    accepted = [lines[0]]
    pitches: list[float] = []
    for ln in lines[1:]:
        text = " ".join(_normalize_text(w[4]) for w in ln)
        if abs(height(ln) - head_h) > 0.12 * head_h:
            break
        if VALID_TABLE_CAPTION_RE.match(text) or VALID_FIGURE_CAPTION_RE.match(text):
            break
        prev_yc = sum((w[1] + w[3]) / 2.0 for w in accepted[-1]) / len(accepted[-1])
        yc = sum((w[1] + w[3]) / 2.0 for w in ln) / len(ln)
        pitch = yc - prev_yc
        if len(pitches) >= 2 and pitch > 2.4 * sorted(pitches)[len(pitches) // 2]:
            break
        pitches.append(pitch)
        accepted.append(ln)

    body = accepted[1:]
    if len(body) < 3:
        return None
    numeric_rows = sum(1 for ln in body if _has_data_numbers([" ".join(_normalize_text(w[4]) for w in ln)]))
    if numeric_rows < 0.5 * len(body):
        return None

    flat = [w for ln in accepted for w in ln]
    return (
        min(w[0] for w in flat) - 2.0,
        min(w[1] for w in flat) - 2.0,
        max(w[2] for w in flat) + 4.0,
        max(w[3] for w in flat) + 1.5,
    )


def _recover_missed_vector_tables(
    fitz_doc: fitz.Document,
    claimed_captions: set[str],
    doc,
    extracted_numbers: set[str] | None = None,
) -> list[tuple[int, str, tuple[float, float, float, float], list[str], list[dict], str]]:
    """Find captioned 'Table N' vector tables that were not extracted (Docling skipped or dropped them).

    Only real captions count ('Table 3. ...'), never running text such as 'Table 2 shows ...', and a table number that
    was already extracted is never recovered a second time.
    """
    recovered: list[tuple[int, str, tuple[float, float, float, float], list[str], list[dict], str]] = []
    done_numbers = set(extracted_numbers or set())

    for p_idx in range(len(fitz_doc)):
        page = fitz_doc[p_idx]
        page_no = p_idx + 1
        lines = _page_text_lines(page)
        rules = _get_horizontal_rules(page)

        for idx_l, ln in enumerate(lines):
            if not _is_strict_table_caption(ln["text"]):
                continue
            m_num = TABLE_NUMBER_RE.match(ln["text"])
            number = m_num.group(1).upper() if m_num else None
            if number and number in done_numbers:
                continue
            if CONTINUED_CAPTION_RE.match(ln["text"]):
                continue

            cap_parts = [ln["text"]]
            last_y1 = ln["y1"]
            for nxt in lines[idx_l + 1:]:
                if VALID_TABLE_CAPTION_RE.match(nxt["text"]) or VALID_FIGURE_CAPTION_RE.match(nxt["text"]):
                    break
                crosses_rule = any((last_y1 - 1.0) <= r[0] <= (nxt["y0"] + 1.0) and (r[2] - r[1]) >= 100.0 for r in rules)
                if (
                    not crosses_rule
                    and -4.0 <= (nxt["y0"] - last_y1) <= 6.0
                    and abs(nxt["x0"] - ln["x0"]) <= 15.0
                    and nxt["size"] >= ln["size"] - 0.6
                    and not _has_data_numbers([nxt["text"]])
                ):
                    cap_parts.append(nxt["text"])
                    last_y1 = nxt["y1"]
                else:
                    break
            caption_text = re.sub(r"\s+", " ", " ".join(cap_parts)).strip()
            tag = f"Page {page_no}: '{caption_text[:50]}'"

            candidates: list[tuple[str, tuple[float, float, float, float]]] = []
            bbox_rules = _rule_based_table_region(page, rules, last_y1)
            if bbox_rules is not None:
                candidates.append(("rules", bbox_rules))
            bbox_text = _text_only_table_region(page, last_y1)
            if bbox_text is not None and (
                bbox_rules is None or abs(bbox_text[1] - bbox_rules[1]) > 6.0 or abs(bbox_text[3] - bbox_rules[3]) > 6.0
            ):
                candidates.append(("text", bbox_text))
            if not candidates:
                logger.info(f"{tag} not recovered - no table region found under the caption.")
                continue

            result = None
            for how, bbox in candidates:
                col_ranges = _infer_column_x_ranges_from_words(page, bbox)
                if len(col_ranges) < 3:
                    logger.info(f"{tag} {how}-region: only {len(col_ranges)} columns inferred, bbox={tuple(round(v) for v in bbox)}.")
                    continue
                cols, rows, mode_r, _ = _reconstruct_table_from_words(
                    page, bbox, None, doc, explicit_col_ranges=col_ranges
                )
                if cols and rows:
                    result = (how, bbox, cols, rows)
                    break
                logger.info(f"{tag} {how}-region: full reconstruction gave no rows (mode={mode_r}, bbox={tuple(round(v) for v in bbox)}); using the simple grid reader.")
                cols, rows = _simple_table_from_words(page, bbox, col_ranges)
                if cols and rows:
                    result = (how + "+simple", bbox, cols, rows)
                    break
            if result is None:
                logger.info(f"{tag} not recovered - no rows could be read from the table region.")
                continue

            how, bbox, cols, rows = result
            claimed_captions.add(re.sub(r"\s+", " ", caption_text))
            if number:
                done_numbers.add(number)
            recovered.append((page_no, caption_text, bbox, cols, rows, "VECTOR_RULE_FALLBACK" if how.startswith("rules") else "TEXT_REGION_FALLBACK"))

    return recovered


def _clean_ocr_column_name(col: str) -> str:
    """Clean stray OCR periods and normalize Docling's multi-header 'Parent.Child' to 'Parent :: Child'."""
    cleaned = _normalize_text(col)
    cleaned = re.sub(r"\b([A-Za-z][A-Za-z0-9\-]*)\.([A-Za-z][A-Za-z0-9\-]*)\b", r"\1 :: \2", cleaned)
    parts = [re.sub(r"\.+$", "", part).strip() for part in cleaned.split("::")]
    return " :: ".join(p for p in parts if p)


def _extract_raster_figure_table_with_ocr(
    fitz_doc: fitz.Document, page_idx: int, panel_caption: str
) -> list[tuple[list[str], list[dict], str]]:
    """Render the figure region at 300 DPI and run targeted Docling OCR for flattened figure tables."""
    page = fitz_doc[page_idx]

    fig_y_limit = page.rect.height
    for b in page.get_text("blocks"):
        if b[6] == 0 and VALID_FIGURE_CAPTION_RE.match(_normalize_text(b[4])):
            fig_y_limit = max(120.0, b[1] - 2.0)
            break

    clip_rect = fitz.Rect(0, 0, page.rect.width, fig_y_limit)
    pix = page.get_pixmap(dpi=300, clip=clip_rect)
    img_bytes = pix.tobytes("png")

    ocr_converter = build_converter(do_ocr=True)
    stream = DocumentStream(name=f"page_{page_idx + 1}_fig.png", stream=io.BytesIO(img_bytes))
    ocr_result = ocr_converter.convert(stream)
    ocr_doc = ocr_result.document

    recovered: list[tuple[list[str], list[dict], str]] = []
    for tbl in ocr_doc.tables:
        df = tbl.export_to_dataframe(doc=ocr_doc)
        if df.empty or len(df.columns) < 3 or len(df) < 5:
            continue

        raw_cols = [_clean_ocr_column_name(str(c)) for c in df.columns]
        columns: list[str] = []
        seen: dict[str, int] = {}
        for idx, c in enumerate(raw_cols):
            name = c if c else f"Column_{idx + 1}"
            if name in seen:
                seen[name] += 1
                columns.append(f"{name}_{seen[name]}")
            else:
                seen[name] = 0
                columns.append(name)

        rows = [
            {columns[i]: _normalize_text(str(val)) for i, val in enumerate(row)}
            for row in df.fillna("").values.tolist()
        ]
        numeric_cells = sum(
            1 for r in rows for val in r.values() if re.search(r"\d", val)
        )
        if numeric_cells >= 10:
            recovered.append((columns, rows, panel_caption))

    return recovered


def _clean_grouped_metric_table(columns: list[str], rows: list[dict]) -> tuple[list[str], list[dict]]:
    """Strip any residual side-caption bleed from grouped metric tables while keeping exact PDF header wording."""
    if len(columns) >= 4 and columns[0].startswith("Table ") and columns[1] == "Column_2":
        c1_key, c2_key, rest_keys = columns[1], columns[2], columns[3:]
        feat_col = "Number of features" if c2_key.lower().startswith("number of") else c2_key
        new_cols = ["Feature selection", feat_col] + rest_keys
        new_rows = []
        curr_method = ""
        for r in rows:
            m_val = str(r.get(c1_key, "")).strip()
            f_val = str(r.get(c2_key, "")).strip()
            if not f_val and not any(str(r.get(k, "")).strip() for k in rest_keys):
                continue
            if m_val:
                curr_method = m_val
            if not curr_method:
                continue
            entry = {"Feature selection": curr_method, feat_col: f_val}
            for k in rest_keys:
                entry[k] = str(r.get(k, "")).strip()
            new_rows.append(entry)
        if new_rows:
            return new_cols, new_rows

    return columns, rows


def _has_col0_row_span(grid, header_line_count: int = 1) -> bool:
    """True if Docling's structural grid shows a multi-row merged cell in column 0 below the header."""
    if not grid:
        return False
    for r_idx in range(header_line_count, len(grid)):
        if not grid[r_idx]:
            continue
        cell = grid[r_idx][0]
        if cell and (cell.end_row_offset_idx - cell.start_row_offset_idx) >= 2:
            return True
    return False


def _forward_fill_spanning_group_column(
    columns: list[str],
    rows: list[dict],
    has_explicit_span: bool = False,
) -> list[dict]:
    """
    Algorithmically detect and forward-fill a vertically merged group column in col 0
    (e.g., a category/trend column printed once at the top of each multi-row block).
    """
    if len(columns) < 3 or len(rows) < 3:
        return rows

    col0 = columns[0]
    if not col0 or col0.startswith("Column_"):
        return rows

    col0_vals = [str(r.get(col0, "")).strip() for r in rows]
    non_empty_indices = [i for i, v in enumerate(col0_vals) if v]

    if not non_empty_indices or non_empty_indices[0] != 0 or len(non_empty_indices) == len(rows):
        return rows

    other_cols = columns[1:]
    if not all(any(str(r.get(c, "")).strip() for c in other_cols) for r in rows):
        return rows

    distinct_labels = {col0_vals[i] for i in non_empty_indices}
    avg_words = sum(len(v.split()) for v in distinct_labels) / len(distinct_labels)
    has_numeric_values = any(re.search(r"\b\d+(?:\.\d+)?\b", v) for v in distinct_labels)

    is_structural_group_col = has_explicit_span or (
        len(non_empty_indices) / len(rows) <= 0.45
        and len(distinct_labels) >= 2
        and avg_words <= 3.0
        and not has_numeric_values
    )
    if not is_structural_group_col:
        return rows

    current_group = ""
    filled_rows: list[dict] = []
    for r in rows:
        new_r = dict(r)
        val = str(new_r.get(col0, "")).strip()
        if val:
            current_group = val
        elif current_group:
            new_r[col0] = current_group
        filled_rows.append(new_r)

    return filled_rows


def extract_tables_from_pdf(
    pdf_path: Path, converter: DocumentConverter | None = None
) -> dict:
    """Extract captioned 'Table N' tables, raster figure-embedded tables (via targeted OCR), and continuations."""
    if converter is None:
        converter = build_converter(do_ocr=False)

    print(f"\nProcessing PDF: {pdf_path.name}")
    result = converter.convert(pdf_path)
    doc = result.document
    fitz_doc = fitz.open(pdf_path)

    extracted_tables = []
    prev_ctx = None

    claimed_captions: set[str] = set()
    for _t in doc.tables:
        _c = _t.caption_text(doc=doc) if hasattr(_t, "caption_text") else ""
        if _c:
            _c = _normalize_text(_c)
            if "Table " in _c:
                _c = _c[_c.index("Table "):]
            claimed_captions.add(re.sub(r"\s+", " ", _c))

    try:
        for table in doc.tables:
            page_no = table.prov[0].page_no if getattr(table, "prov", None) else None
            caption_text = table.caption_text(doc=doc) if hasattr(table, "caption_text") else ""
            caption_text = _normalize_text(caption_text) if caption_text else None

            if caption_text and "Table " in caption_text and not caption_text.startswith("Table "):
                caption_text = caption_text[caption_text.index("Table "):]

            page = None
            embedded_caption = None
            if page_no and getattr(table, "prov", None):
                page = fitz_doc[page_no - 1]
                if _is_raster_image_region(page, table.prov[0].bbox):
                    logger.info(f"Skipping Page {page_no} raster image (not a text table), e.g. a confusion matrix.")
                    continue
                cap_bbox = None
                if getattr(table, "captions", None):
                    cap_ref = table.captions[0].resolve(doc)
                    if getattr(cap_ref, "prov", None):
                        cap_bbox = cap_ref.prov[0].bbox

                snapped_bbox = _snap_bbox_with_rules(page, table.prov[0].bbox, cap_bbox)
                cut_y = _find_footer_cutoff(page, snapped_bbox)
                if cut_y is not None and cut_y > snapped_bbox[1] + 20.0:
                    snapped_bbox = (snapped_bbox[0], snapped_bbox[1], snapped_bbox[2], cut_y)

                columns, rows, mode, embedded_caption = _reconstruct_table_from_words(
                    page, snapped_bbox, table, doc
                )

                if not caption_text or not VALID_TABLE_CAPTION_RE.match(caption_text):
                    recovered = embedded_caption
                    if not recovered:
                        recovered = _find_side_or_top_caption(page, snapped_bbox)
                    if not recovered:
                        recovered = _find_top_caption_lines(page, snapped_bbox, claimed_captions)
                    if not recovered:
                        recovered = _find_bottom_caption(page, snapped_bbox, claimed_captions)
                    if recovered:
                        caption_text = recovered
                        claimed_captions.add(re.sub(r"\s+", " ", recovered))
                else:
                    caption_text = re.sub(r"\s+Number of features?$", "", caption_text).strip()
            else:
                df = table.export_to_dataframe(doc=doc)
                columns = [_normalize_text(str(col)) for col in df.columns]
                rows = [
                    {columns[i]: _normalize_text(str(val)) for i, val in enumerate(row)}
                    for row in df.fillna("").values.tolist()
                ]
                mode = "DOCLING_DEFAULT"
                snapped_bbox = None

            columns, rows = _clean_grouped_metric_table(columns, rows)
            has_span = _has_col0_row_span(table.data.grid, 1) if getattr(table, "data", None) else False
            rows = _forward_fill_spanning_group_column(columns, rows, has_explicit_span=has_span)
            if not columns or not rows:
                continue

            has_valid_table_caption = bool(caption_text and VALID_TABLE_CAPTION_RE.match(caption_text))

            if (
                not has_valid_table_caption
                and ACCEPT_FIGURE_PANEL_TABLES
                and page is not None
                and snapped_bbox is not None
                and _looks_like_data_grid(columns, rows)
            ):
                fig_cap = _find_figure_caption_for_region(page, snapped_bbox)
                if fig_cap:
                    logger.info(f"Page {page_no}: text table inside a figure panel accepted (caption: '{fig_cap[:70]}...').")
                    caption_text = fig_cap
                    has_valid_table_caption = True

            if not has_valid_table_caption:
                prev_tbl = extracted_tables[-1] if extracted_tables else None
                if (
                    prev_tbl is not None and prev_ctx is not None and prev_ctx["bbox"] is not None
                    and snapped_bbox is not None and page is not None
                    and prev_ctx["page"] == page_no and prev_tbl["page"] == page_no
                ):
                    pb = prev_ctx["bbox"]
                    gap = snapped_bbox[1] - pb[3]
                    overlap = min(pb[2], snapped_bbox[2]) - max(pb[0], snapped_bbox[0])
                    if -5.0 <= gap <= 60.0 and overlap > 0.5 * (pb[2] - pb[0]):
                        union = (min(pb[0], snapped_bbox[0]), pb[1], max(pb[2], snapped_bbox[2]), snapped_bbox[3])
                        u_cols, u_rows, u_mode, _ = _reconstruct_table_from_words(page, union, prev_ctx["table"], doc)
                        if u_mode == "WORD_GRID_SUBTABLES" and u_rows:
                            prev_tbl.update({
                                "columns": u_cols, "rows": u_rows, "row_count": len(u_rows),
                                "column_count": len(u_cols), "mode": u_mode,
                                "markdown": pd.DataFrame(u_rows).to_markdown(index=False),
                                "comments": _extract_table_notes(page, union) or prev_tbl.get("comments", ""),
                            })
                            prev_ctx["bbox"] = union
                            logger.info(f"Page {page_no}: caption-less sub-table merged into '{prev_tbl['caption']}'.")
                            continue
                if (
                    prev_tbl is not None
                    and mode == "WORD_GRID_MULTIBLOCK"
                    and prev_tbl.get("mode") == "WORD_GRID_MULTIBLOCK"
                    and page_no == prev_tbl["page"]
                ):
                    prev_tbl["rows"].extend(rows)
                    prev_tbl["columns"].extend(c for c in columns if c and c not in prev_tbl["columns"])
                    prev_tbl["row_count"] = len(prev_tbl["rows"])
                    prev_tbl["column_count"] = len(prev_tbl["columns"])
                    prev_tbl["markdown"] = pd.DataFrame(prev_tbl["rows"]).to_markdown(index=False)
                    extra_notes = _extract_table_notes(page, snapped_bbox) if snapped_bbox is not None else ""
                    if extra_notes and extra_notes not in prev_tbl.get("comments", ""):
                        prev_tbl["comments"] = f"{prev_tbl.get('comments', '')} {extra_notes}".strip()
                    logger.info(f"Page {page_no}: caption-less block merged into '{prev_tbl['caption']}'.")
                    continue

                if _is_abbreviation_table(page, snapped_bbox, columns, rows):
                    logger.info(f"Skipping Page {page_no} Abbreviations/Nomenclature artifact.")
                    continue

                prev = extracted_tables[-1] if extracted_tables else None
                is_direct_continuation = (
                    prev is not None
                    and page_no == prev["page"] + 1
                    and len(columns) == prev["column_count"]
                )
                if not is_direct_continuation:
                    dbg = _debug_lines_below(page, snapped_bbox) if (page is not None and snapped_bbox) else ""
                    logger.info(
                        f"Skipping Page {page_no} item without a 'Table X' caption. "
                        f"bbox={tuple(round(v, 1) for v in snapped_bbox) if snapped_bbox else None} "
                        f"above: {_debug_lines_above(page, snapped_bbox) if (page is not None and snapped_bbox) else ''} "
                        f"|| below: {dbg}"
                    )
                    continue

            new_idx = len(extracted_tables) + 1
            df_clean = pd.DataFrame(rows)
            notes_text = _extract_table_notes(page, snapped_bbox) if (page is not None and snapped_bbox is not None) else ""

            print("=" * 75)
            print(f"TABLE {new_idx} | PDF Page: {page_no} | Mode: {mode}")
            print(f"Caption : {caption_text}")
            if snapped_bbox:
                print(
                    f"BBox    : x0={snapped_bbox[0]:.1f}, y0={snapped_bbox[1]:.1f}, "
                    f"x1={snapped_bbox[2]:.1f}, y1={snapped_bbox[3]:.1f}"
                )
            print(f"Shape   : {len(df_clean)} rows x {len(columns)} cols")
            print("-" * 75)
            print(df_clean.head(8).to_string(index=False))

            extracted_tables.append({
                "table_index": new_idx,
                "page": page_no,
                "caption": caption_text,
                "row_count": len(df_clean),
                "column_count": len(columns),
                "columns": columns,
                "rows": rows,
                "markdown": df_clean.to_markdown(index=False),
                "mode": mode,
                "comments": notes_text,
            })
            prev_ctx = {"page": page_no, "bbox": snapped_bbox, "table": table}

        # Fallback 1: Recover captioned vector tables missed by Docling (e.g. wide double-column tables)
        _have_numbers = set()
        for _t in extracted_tables:
            _m = TABLE_NUMBER_RE.match((_t.get("caption") or "").strip())
            if _m:
                _have_numbers.add(_m.group(1).upper())
        for p_no, cap_txt, vec_bbox, cols, rows, mode in _recover_missed_vector_tables(
            fitz_doc, claimed_captions, doc, _have_numbers
        ):
            new_idx = len(extracted_tables) + 1
            df_clean = pd.DataFrame(rows)
            notes_text = _extract_table_notes(fitz_doc[p_no - 1], vec_bbox)

            print("=" * 75)
            print(f"TABLE {new_idx} | PDF Page: {p_no} | Mode: {mode}")
            print(f"Caption : {cap_txt}")
            print(
                f"BBox    : x0={vec_bbox[0]:.1f}, y0={vec_bbox[1]:.1f}, "
                f"x1={vec_bbox[2]:.1f}, y1={vec_bbox[3]:.1f}"
            )
            print(f"Shape   : {len(df_clean)} rows x {len(cols)} cols")
            print("-" * 75)
            print(df_clean.head(8).to_string(index=False))

            extracted_tables.append({
                "table_index": new_idx,
                "page": p_no,
                "caption": cap_txt,
                "row_count": len(df_clean),
                "column_count": len(cols),
                "columns": cols,
                "rows": rows,
                "markdown": df_clean.to_markdown(index=False),
                "mode": mode,
                "comments": notes_text,
            })

        # Fallback 2: Targeted OCR for raster figure-embedded tables
        extracted_pages = {t["page"] for t in extracted_tables}
        for p_idx in range(len(fitz_doc)):
            page_no = p_idx + 1
            if page_no in extracted_pages:
                continue
            panel_caption = _extract_figure_panel_caption_from_text(fitz_doc[p_idx])
            if panel_caption:
                logger.info(f"Running targeted OCR on Page {page_no} for figure-embedded table...")
                ocr_tables = _extract_raster_figure_table_with_ocr(fitz_doc, p_idx, panel_caption)
                for columns, rows, cap in ocr_tables:
                    new_idx = len(extracted_tables) + 1
                    df_clean = pd.DataFrame(rows)

                    print("=" * 75)
                    print(f"TABLE {new_idx} | PDF Page: {page_no} | Mode: FIGURE_RASTER_OCR")
                    print(f"Caption : {cap}")
                    print(f"Shape   : {len(df_clean)} rows x {len(columns)} cols")
                    print("-" * 75)
                    print(df_clean.head(8).to_string(index=False))

                    extracted_tables.append({
                        "table_index": new_idx,
                        "page": page_no,
                        "caption": cap,
                        "row_count": len(df_clean),
                        "column_count": len(columns),
                        "columns": columns,
                        "rows": rows,
                        "markdown": df_clean.to_markdown(index=False),
                        "comments": "",
                    })

        extracted_tables.sort(key=lambda t: t["page"])
        extracted_tables = _attach_continuations(extracted_tables)
        extracted_tables = _merge_continuation_tables_in_json(extracted_tables)
        for idx_t, t in enumerate(extracted_tables, start=1):
            t["table_index"] = idx_t
    finally:
        fitz_doc.close()

    return {
        "paper_id": pdf_path.stem,
        "source_file": pdf_path.name,
        "table_count": len(extracted_tables),
        "tables": extracted_tables,
    }