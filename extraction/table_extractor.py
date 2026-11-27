import logging
import re
import unicodedata
from pathlib import Path
import fitz
import pandas as pd
from docling.document_converter import DocumentConverter, PdfFormatOption
from docling.datamodel.base_models import InputFormat
from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode

logger = logging.getLogger(__name__)


def build_converter() -> DocumentConverter:
    """Initialize Docling converter configured for accurate table structure extraction."""
    pipeline_options = PdfPipelineOptions()
    pipeline_options.do_table_structure = True
    pipeline_options.table_structure_options.mode = TableFormerMode.ACCURATE
    pipeline_options.do_ocr = False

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
    """Return sorted (y, x0, x1) for horizontal vector lines on a PDF page."""
    rules = []
    for drawing in page.get_drawings():
        rect = drawing.get("rect")
        if not rect:
            continue
        if rect.height <= 3.0 and rect.width >= 40.0:
            rules.append(((rect.y0 + rect.y1) / 2.0, rect.x0, rect.x1))
    rules.sort(key=lambda r: r[0])
    return rules


def _snap_bbox_with_rules(
    page: fitz.Page, docling_bbox, caption_bbox=None
) -> tuple[float, float, float, float]:
    """Snap table bounding box to horizontal booktabs rules to prevent prose bleed."""
    page_h = page.rect.height
    x0, y0, x1, y1 = _to_topleft_bbox(docling_bbox, page_h)

    # Never start above the bottom of the table caption
    if caption_bbox is not None:
        _, _, _, cap_y1 = _to_topleft_bbox(caption_bbox, page_h)
        if y0 < cap_y1:
            y0 = cap_y1 + 1.0

    rules = _get_horizontal_rules(page)
    table_rules = [r for r in rules if r[2] > x0 + 20 and r[1] < x1 - 20]

    top_candidates = [r for r in table_rules if abs(r[0] - y0) <= 18.0]
    if top_candidates:
        y0 = top_candidates[0][0] - 1.0
        x0 = min(x0, top_candidates[0][1] - 2.0)
        x1 = max(x1, top_candidates[0][2] + 2.0)

    bottom_candidates = [r for r in table_rules if y0 + 15.0 < r[0] <= y1 + 12.0]
    if bottom_candidates:
        y1 = bottom_candidates[-1][0] + 1.0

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
        if w[0] >= x0 - 3.0
        and w[2] <= x1 + 3.0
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
                xs_left.append(cx0)
                xs_right.append(cx1)
        if xs_left and xs_right:
            col_x_ranges.append((min(xs_left), max(xs_right)))
        else:
            w_step = (x1 - x0) / max(1, num_cols)
            col_x_ranges.append((x0 + c_idx * w_step, x0 + (c_idx + 1) * w_step))

    split_boundaries = [x0 - 10.0]
    for i in range(len(col_x_ranges) - 1):
        mid = (col_x_ranges[i][1] + col_x_ranges[i + 1][0]) / 2.0
        split_boundaries.append(mid)
    split_boundaries.append(x1 + 10.0)

    lines = _cluster_words_into_lines(table_words, y_tolerance=3.2)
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

    header_cells = assign_line_to_cols(lines[0])
    columns: list[str] = []
    seen = {}
    for h in header_cells:
        if h in seen and h != "":
            seen[h] += 1
            columns.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            columns.append(h)

    raw_rows = [assign_line_to_cols(line) for line in lines[1:]]

    # Pass 1: Normalize centered full-width subheaders and top-aligned wrapped labels
    cleaned_rows: list[list[str]] = []
    for line_idx, row_vals in enumerate(raw_rows):
        line_words = lines[line_idx + 1]
        line_x0 = min(w[0] for w in line_words)
        line_x1 = max(w[2] for w in line_words)
        line_center = (line_x0 + line_x1) / 2.0
        table_center = (x0 + x1) / 2.0

        full_text = " ".join(v for v in row_vals if v).strip()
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
            and (row_vals[0][0].islower() or row_vals[0].startswith(("Indian/", "receptor")))
        )

        if is_top_aligned_wrap:
            cleaned_rows[-1][0] = f"{cleaned_rows[-1][0]} {row_vals[0]}".strip()
            continue

        cleaned_rows.append(row_vals)

    # Pass 2: Merge bottom-aligned wrapped labels
    # (Line 1 has only col 0 text; Line 2 has col 0 continuation + numeric values)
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
                and (nxt_col0[0].islower() or nxt_col0.startswith("Indian/"))
            ):
                combined = [f"{curr[0]} {nxt_col0}".strip()] + nxt[1:]
                merged_rows.append(combined)
                skip_next = True
                continue

        merged_rows.append(curr)

    row_dicts = [{columns[i]: row[i] for i in range(num_cols)} for row in merged_rows]
    return columns, row_dicts, "WORD_GRID_RECONSTRUCTED"


def extract_tables_from_pdf(
    pdf_path: Path, converter: DocumentConverter | None = None
) -> dict:
    """Extract all tables, captions, and page numbers from a single research paper."""
    if converter is None:
        converter = build_converter()

    print(f"\nProcessing PDF: {pdf_path.name}")
    result = converter.convert(pdf_path)
    doc = result.document
    fitz_doc = fitz.open(pdf_path)

    extracted_tables = []

    try:
        for idx, table in enumerate(doc.tables, start=1):
            page_no = table.prov[0].page_no if getattr(table, "prov", None) else None
            caption_text = table.caption_text(doc=doc) if hasattr(table, "caption_text") else ""
            caption_text = _normalize_text(caption_text) if caption_text else None

            if caption_text and "Table " in caption_text and not caption_text.startswith("Table "):
                caption_text = caption_text[caption_text.index("Table "):]

            if page_no and getattr(table, "prov", None):
                page = fitz_doc[page_no - 1]
                cap_bbox = None
                if getattr(table, "captions", None):
                    cap_ref = table.captions[0].resolve(doc)
                    if getattr(cap_ref, "prov", None):
                        cap_bbox = cap_ref.prov[0].bbox

                snapped_bbox = _snap_bbox_with_rules(page, table.prov[0].bbox, cap_bbox)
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

            df_clean = pd.DataFrame(rows, columns=columns)

            print("=" * 75)
            print(f"TABLE {idx} | PDF Page: {page_no} | Mode: {mode}")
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
                "table_index": idx,
                "page": page_no,
                "caption": caption_text,
                "row_count": len(df_clean),
                "column_count": len(columns),
                "columns": columns,
                "rows": rows,
                "markdown": df_clean.to_markdown(index=False),
            })
    finally:
        fitz_doc.close()

    return {
        "paper_id": pdf_path.stem,
        "source_file": pdf_path.name,
        "table_count": len(extracted_tables),
        "tables": extracted_tables,
    }