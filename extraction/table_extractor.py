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

logger = logging.getLogger(__name__)

VALID_TABLE_CAPTION_RE = re.compile(r"^\s*Table\s+\d+\b", re.IGNORECASE)
VALID_FIGURE_CAPTION_RE = re.compile(r"^\s*(?:Figure|Fig\.?)\s+\d+\b", re.IGNORECASE)
ACRONYM_TOKEN_RE = re.compile(r"^[A-Z0-9\-/]{2,14}(?:\s+[A-Z0-9\-/]{2,14})*$")
BATCH_OR_COHORT_RE = re.compile(r"^(?:Batch|Cohort|Set|Group|Phase|Stage)\s+\w+$", re.IGNORECASE)
TABULAR_FIGURE_HINT_RE = re.compile(
    r"\b(?:laboratory\s+data|baseline\s+characteristics|clinical\s+characteristics|demographic|mean\s*±|median\s*\(|centile|interquartile)\b",
    re.IGNORECASE,
)

# "95%CI" in a header is a label, not a numeric value.
CI_TOKEN_RE = re.compile(r"95\s*%\s*CI", re.IGNORECASE)
# A label word such as 'PC1', 'MRS', 'Specific' (starts with a letter, or an opening parenthesis then a letter).
WORDLIKE_TOKEN_RE = re.compile(r"^\(?[A-Za-z][A-Za-z0-9\-/()&,.']*$")


def _has_data_numbers(vals: list[str]) -> bool:
    """True if any cell holds a real numeric value ('95%CI' in a header doesn't count)."""
    return any(re.search(r"\b\d+[.,]?\d*\b", CI_TOKEN_RE.sub("", v)) for v in vals)


def _is_banner_text(text: str) -> bool:
    """True if every token is a label word ('PC1', 'MRS'), not a value ('3', '0.31', '[0.25,')."""
    tokens = text.split()
    return bool(tokens) and all(WORDLIKE_TOKEN_RE.match(t) for t in tokens)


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
    """Normalize Unicode ligatures (e.g., ﬁ -> fi) and clean whitespace."""
    return unicodedata.normalize("NFKC", text).strip()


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
        is_top = bx0 >= x0 - 25.0 and bx1 <= x1 + 25.0 and 0 <= (y0 - by1) <= 30.0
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


def _extract_figure_panel_caption_from_text(page: fitz.Page) -> str | None:
    """Extract the specific panel caption (e.g. '(D) Participant laboratory data...') from a Figure legend."""
    full_page_text = re.sub(r"\s+", " ", _normalize_text(page.get_text("text"))).strip()
    fig_match = re.search(
        r"\b((?:Figure|Fig\.?)\s+\d+[.:]?\s+.*?)(?=\s+(?:Table\s+\d+|Figure\s+\d+|Fig\.?\s+\d+|Introduction|Methods|Results|Discussion|Materials\s+and\s+Methods)\b|$)",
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
    """Detect non-table Abbreviations/Nomenclature glossaries on any page."""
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
    """Snap table bounding box to horizontal booktabs rules without clipping headers or swallowing captions."""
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

    return (x0, y0, x1, y1)


def _cluster_words_into_lines(words: list[tuple], y_tolerance: float = 3.2) -> list[list[tuple]]:
    """Group PyMuPDF word tuples into visual horizontal lines sorted top-to-bottom, left-to-right."""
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
    """Determine how many top visual lines belong to the table header block."""
    if len(lines) <= 1:
        return 1

    row0 = assign_fn(lines[0])
    row1 = assign_fn(lines[1])
    row1_non_empty = [v for v in row1 if v]

    # Explicit 2-tier group header check (e.g., ['','Both','','','Female','','','Male','',''] over ['','n','Coef','p',...])
    if row1_non_empty:
        has_data_numbers = _has_data_numbers(row1_non_empty)
        if not has_data_numbers:
            fills_blank_header = any(row0[i] == "" and row1[i] != "" for i in range(1, len(row0)))
            if fills_blank_header:
                return 2

    x0, y0, x1, _ = bbox
    rules = _get_horizontal_rules(page)
    mid_rules = [
        r for r in rules
        if (y0 + 14.0) < r[0] < (y0 + 55.0)
        and (r[2] - r[1]) >= (x1 - x0) * 0.75
    ]
    if mid_rules:
        header_bottom_y = mid_rules[0][0]
        count = sum(
            1 for line in lines
            if (sum((w[1] + w[3]) / 2.0 for w in line) / len(line)) < header_bottom_y
        )
        if 1 <= count <= 4:
            return count

    if not row1_non_empty:
        return 1

    if any("number of" in v.lower() for v in row0) and any(
        v.lower() in {"feature", "features"} for v in row1_non_empty
    ):
        return 2

    if all(v.startswith("(") and v.endswith(")") for v in row1_non_empty):
        return 2

    has_data_numbers = _has_data_numbers(row1_non_empty)
    if not has_data_numbers:
        fills_blank_header = any(row0[i] == "" and row1[i] != "" for i in range(len(row0)))
        wraps_existing_header = all(
            row1[i] == "" or row0[i] != "" for i in range(len(row0))
        )
        if fills_blank_header or wraps_existing_header:
            return 2

    return 1


def _build_hierarchical_rows(
    columns: list[str],
    merged_rows: list[list[str]],
    has_hierarchical_sections: bool,
) -> list[dict]:
    """
    Build JSON row dicts. When a table contains nested section/subgroup headers
    (e.g., Batch 1 -> SDB PC1 MRS -> Model 1), emit full hierarchical keys
    ('Batch 1 :: SDB PC1 MRS :: Model 1 :: Both :: n') directly on data rows.
    """
    num_cols = len(columns)
    if not has_hierarchical_sections:
        return [{columns[i]: row[i] for i in range(num_cols)} for row in merged_rows]

    out_rows: list[dict] = []
    current_section = ""
    current_subgroup = ""

    for row in merged_rows:
        row_label = row[0].strip()
        non_empty_indices = [i for i in range(1, num_cols) if row[i].strip()]

        # Centered section banner: col 0 empty, single text in col 1, rest empty
        if not row_label and non_empty_indices == [1] and not re.search(r"\d", row[1]):
            current_section = row[1].strip()
            current_subgroup = ""
            continue

        # Left-aligned banner row in col 0 with no numeric data in data columns
        if row_label and not non_empty_indices:
            if BATCH_OR_COHORT_RE.match(row_label):
                current_section = row_label
                current_subgroup = ""
            else:
                current_subgroup = row_label
            continue

        prefix_parts = [p for p in (current_section, current_subgroup, row_label) if p]
        row_prefix = " :: ".join(prefix_parts)

        row_dict: dict[str, str] = {}
        for i in range(1, num_cols):
            val = row[i].strip()
            if val == "":
                continue
            col_name = columns[i]
            key = f"{row_prefix} :: {col_name}" if (row_prefix and col_name) else (col_name or row_prefix)
            row_dict[key] = val

        if row_dict:
            out_rows.append(row_dict)

    return out_rows


def _reconstruct_table_from_words(
    page: fitz.Page,
    bbox: tuple[float, float, float, float],
    docling_table,
    doc,
) -> tuple[list[str], list[dict], str]:
    """Reconstruct clean columns and rows using exact PDF word coordinates."""
    x0, y0, x1, y1 = bbox

    raw_words = page.get_text("words")
    table_words = [
        w for w in raw_words
        if w[0] >= x0 - 2.0
        and w[2] <= x1 + 6.0
        and ((w[1] + w[3]) / 2.0) >= y0
        and ((w[1] + w[3]) / 2.0) <= y1
    ]

    if not table_words:
        df = docling_table.export_to_dataframe(doc=doc)
        cols = [_normalize_text(str(c)) for c in df.columns]
        rows = [
            {cols[i]: _normalize_text(str(val)) for i, val in enumerate(row)}
            for row in df.fillna("").values.tolist()
        ]
        return cols, rows, "DOCLING_FALLBACK"

    grid = docling_table.data.grid
    num_cols = docling_table.data.num_cols
    col_x_ranges: list[tuple[float, float]] = []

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
    while lines and VALID_TABLE_CAPTION_RE.match(" ".join(_normalize_text(w[4]) for w in lines[0])):
        lines.pop(0)
    if not lines:
        return [], [], "EMPTY_LINES"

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

    header_line_count = _detect_header_line_count(lines, assign_line_to_cols, page, bbox)
    header_rows = [assign_line_to_cols(lines[i]) for i in range(header_line_count)]

    if header_line_count >= 2:
        for c in range(num_cols):
            if header_rows[0][c].lower() == "number of":
                for adj in (c, c - 1, c + 1):
                    if 0 <= adj < num_cols and header_rows[1][adj].lower() in {"feature", "features"}:
                        header_rows[0][c] = f"{header_rows[0][c]} {header_rows[1][adj]}"
                        header_rows[1][adj] = ""
                        break

        spanned_groups: list[tuple[int, int, str]] = []
        if grid:
            seen_spans: set[tuple[int, int]] = set()
            for r_idx in range(min(2, len(grid))):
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
                                header_rows[0][k]
                                for k in range(cell.start_col_offset_idx, min(num_cols, cell.end_col_offset_idx))
                                if header_rows[0][k]
                            ).strip()
                        if lbl:
                            spanned_groups.append((cell.start_col_offset_idx, min(num_cols, cell.end_col_offset_idx), lbl))

        if spanned_groups:
            for start_c, end_c, grp_label in spanned_groups:
                child_vals = [header_rows[1][k] for k in range(start_c, end_c)]
                if any(child_vals):
                    for k in range(start_c, end_c):
                        header_rows[0][k] = ""
                        if header_rows[1][k]:
                            header_rows[1][k] = f"{grp_label} :: {header_rows[1][k]}"
                        else:
                            header_rows[1][k] = grp_label
        else:
            has_sparse_top_groups = (
                any(header_rows[0][1:])
                and any(header_rows[0][k] == "" and header_rows[1][k] != "" for k in range(1, num_cols))
                and not all(
                    header_rows[1][k].startswith("(") and header_rows[1][k].endswith(")")
                    for k in range(1, num_cols)
                    if header_rows[1][k]
                )
            )
            if has_sparse_top_groups:
                current_grp = ""
                for k in range(1, num_cols):
                    if header_rows[0][k]:
                        current_grp = header_rows[0][k]
                        header_rows[0][k] = ""
                    if current_grp and header_rows[1][k]:
                        header_rows[1][k] = f"{current_grp} :: {header_rows[1][k]}"
                    elif current_grp:
                        header_rows[1][k] = current_grp

    header_cells = [
        " ".join(row[c] for row in header_rows if row[c]).strip()
        for c in range(num_cols)
    ]

    body_lines = lines[header_line_count:]
    raw_rows = [assign_line_to_cols(line) for line in body_lines]

    cleaned_rows: list[list[str]] = []
    for line_idx, row_vals in enumerate(raw_rows):
        line_words = body_lines[line_idx]
        line_x0 = min(w[0] for w in line_words)
        line_x1 = max(w[2] for w in line_words)
        line_center = (line_x0 + line_x1) / 2.0
        table_center = (x0 + x1) / 2.0

        full_text = " ".join(v for v in row_vals if v).strip()

        # Left-aligned wide subheader banner (e.g., 'Sex Specific SDB PC1 MRS' overflowing col 0 into col 1).
        # Digits inside label words ('PC1') are fine; only real values (3, 0.31, '[0.25,') disqualify a banner.
        is_left_wide_subheader = (
            num_cols >= 3
            and row_vals[0] != ""
            and not any(row_vals[2:])
            and _is_banner_text(full_text)
        )
        if is_left_wide_subheader:
            banner_row = [""] * num_cols
            banner_row[0] = full_text
            cleaned_rows.append(banner_row)
            continue

        is_centered_subheader = (
            num_cols >= 3
            and abs(line_center - table_center) < 35.0
            and line_x0 > x0 + 40.0
            and not any(ch.isdigit() for ch in full_text)
        )
        if is_centered_subheader:
            subheader_row = [""] * num_cols
            subheader_row[1] = full_text
            cleaned_rows.append(subheader_row)
            continue

        non_empty_cols = [i for i, v in enumerate(row_vals) if v]
        is_top_aligned_wrap = (
            non_empty_cols == [0]
            and cleaned_rows
            and any(cleaned_rows[-1][1:])
            and (
                row_vals[0][0].islower()
                or row_vals[0].startswith(("(", "Indian/", "receptor"))
            )
        )

        if is_top_aligned_wrap:
            cleaned_rows[-1][0] = f"{cleaned_rows[-1][0]} {row_vals[0]}".strip()
            continue

        cleaned_rows.append(row_vals)

    merged_rows: list[list[str]] = []
    skip_next = False
    for i in range(len(cleaned_rows)):
        if skip_next:
            skip_next = False
            continue

        curr = cleaned_rows[i]
        if i + 1 < len(cleaned_rows):
            nxt = cleaned_rows[i + 1]
            curr_non_empty = [idx for idx, v in enumerate(curr) if v]
            nxt_has_values = any(nxt[1:])
            nxt_col0 = nxt[0]

            if (
                curr_non_empty == [0]
                and nxt_has_values
                and nxt_col0
                and (nxt_col0[0].islower() or nxt_col0.startswith(("(", "Indian/")))
            ):
                combined = [f"{curr[0]} {nxt_col0}".strip()] + nxt[1:]
                merged_rows.append(combined)
                skip_next = True
                continue

        merged_rows.append(curr)

    if num_cols >= 3 and header_cells[0] == "" and header_cells[1] == "" and any(r[1] for r in merged_rows):
        col0_entries = [r[0].strip() for r in merged_rows if r[0].strip()]
        if 1 <= len(col0_entries) <= 2 and all(
            not any(ch.isdigit() for ch in entry) for entry in col0_entries
        ):
            axis_label = " ".join(col0_entries)
            axis_prefix = re.sub(r"\s+method$", "", axis_label, flags=re.IGNORECASE).strip()

            normalized_rows: list[list[str]] = []
            current_subgroup = ""
            for r in merged_rows:
                if r[1].strip():
                    current_subgroup = r[1].strip()
                if not current_subgroup or not any(r[2:]):
                    continue
                normalized_rows.append([current_subgroup] + r[2:])

            if normalized_rows:
                header_cells = [axis_prefix] + header_cells[2:]
                merged_rows = normalized_rows
                num_cols -= 1

    has_hierarchical_sections = (
        header_cells[0] == ""
        and any(
            (r[0].strip() != "" and not any(r[k].strip() for k in range(1, num_cols)))
            for r in merged_rows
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

    row_dicts = _build_hierarchical_rows(columns, merged_rows, has_hierarchical_sections)
    return columns, row_dicts, "WORD_GRID_RECONSTRUCTED"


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

    try:
        for table in doc.tables:
            page_no = table.prov[0].page_no if getattr(table, "prov", None) else None
            caption_text = table.caption_text(doc=doc) if hasattr(table, "caption_text") else ""
            caption_text = _normalize_text(caption_text) if caption_text else None

            if caption_text and "Table " in caption_text and not caption_text.startswith("Table "):
                caption_text = caption_text[caption_text.index("Table "):]

            page = None
            if page_no and getattr(table, "prov", None):
                page = fitz_doc[page_no - 1]
                cap_bbox = None
                if getattr(table, "captions", None):
                    cap_ref = table.captions[0].resolve(doc)
                    if getattr(cap_ref, "prov", None):
                        cap_bbox = cap_ref.prov[0].bbox

                snapped_bbox = _snap_bbox_with_rules(page, table.prov[0].bbox, cap_bbox)
                if not caption_text or not VALID_TABLE_CAPTION_RE.match(caption_text):
                    recovered = _find_side_or_top_caption(page, snapped_bbox)
                    if recovered:
                        caption_text = recovered
                else:
                    caption_text = re.sub(r"\s+Number of features?$", "", caption_text).strip()

                columns, rows, mode = _reconstruct_table_from_words(page, snapped_bbox, table, doc)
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
            if not columns or not rows:
                continue

            has_valid_table_caption = bool(caption_text and VALID_TABLE_CAPTION_RE.match(caption_text))

            if not has_valid_table_caption:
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
                    logger.info(f"Skipping Page {page_no} item without a 'Table X' caption.")
                    continue

            new_idx = len(extracted_tables) + 1
            df_clean = pd.DataFrame(rows)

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
            })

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
                    })

        extracted_tables.sort(key=lambda t: t["page"])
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