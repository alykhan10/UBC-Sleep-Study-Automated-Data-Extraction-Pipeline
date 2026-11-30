import json
import re
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

CONTINUATION_RE = re.compile(
    r"^\s*Table\s+(\d+)\s*[\.\:\-]?\s*(?:Cont\.?|Continued)\b",
    re.IGNORECASE,
)
TABLE_NUM_RE = re.compile(r"^\s*Table\s+(\d+)\b", re.IGNORECASE)
BATCH_OR_COHORT_RE = re.compile(r"^(?:Batch|Cohort|Set|Group|Phase|Stage)\s+\w+$", re.IGNORECASE)

STANDARD_ENTITY_COLS = {
    "variables",
    "variable",
    "parameter",
    "parameters",
    "characteristics",
    "characteristic",
    "gene symbol",
}


def _merge_continuation_tables(tables: list[dict]) -> list[dict]:
    """Condense 'Table X. Cont.' fragments into their parent 'Table X' entry and re-index."""
    merged: list[dict] = []

    for tbl in tables:
        caption = (tbl.get("caption") or "").strip()
        cont_match = CONTINUATION_RE.match(caption)

        if cont_match and merged:
            target_num = cont_match.group(1)
            prev_caption = (merged[-1].get("caption") or "").strip()
            prev_match = TABLE_NUM_RE.match(prev_caption)

            if prev_match and prev_match.group(1) == target_num:
                merged[-1]["rows"].extend(tbl.get("rows", []))
                merged[-1]["row_count"] = len(merged[-1]["rows"])
                pages = merged[-1].setdefault("pages", [merged[-1].get("page")])
                if tbl.get("page") and tbl["page"] not in pages:
                    pages.append(tbl["page"])
                continue

        entry = dict(tbl)
        entry["rows"] = list(tbl.get("rows", []))
        entry["pages"] = [tbl["page"]] if tbl.get("page") else []
        merged.append(entry)

    for new_idx, entry in enumerate(merged, start=1):
        entry["table_index"] = new_idx

    return merged


def _normalize_grouped_metric_table(columns: list[str], rows: list[dict]) -> tuple[list[str], list[dict]]:
    """
    Normalize hierarchical tables into clean structure before flattening:
    - Case A/B: Grouped metric tables (e.g., Bayrak_2021 Tables 1-6)
    - Case C: Leaked 'Table N | ...' caption in columns where rows[0] & rows[1] hold the real two-tier headers
    - Case D: Unmerged two-tier group header tables (e.g., ['Column_1', 'Batch 1', 'Column_3', ...])
    Leaves all other tables completely untouched.
    """
    if not columns or not rows:
        return columns, rows

    # Case A: Side-caption leaked into Col 0 (e.g., columns[0] starts with "Table " and columns[1] == "Column_2")
    if len(columns) >= 4 and columns[0].startswith("Table ") and columns[1] == "Column_2":
        c1_key = columns[1]
        c2_key = columns[2]
        rest_keys = columns[3:]

        feat_col_name = "Number of features" if c2_key.lower().startswith("number of") else c2_key
        new_cols = ["Feature selection", feat_col_name] + rest_keys

        cleaned_rows: list[dict] = []
        current_method = ""
        for r in rows:
            m_val = str(r.get(c1_key, "")).strip()
            f_val = str(r.get(c2_key, "")).strip()
            other_vals = [str(r.get(k, "")).strip() for k in rest_keys]

            if not f_val and not any(other_vals):
                continue
            if m_val:
                current_method = m_val
            if not current_method:
                continue

            new_r = {"Feature selection": current_method, feat_col_name: f_val}
            for k in rest_keys:
                new_r[k] = str(r.get(k, "")).strip()
            cleaned_rows.append(new_r)

        if cleaned_rows:
            return new_cols, cleaned_rows

    # Case B: Clean 6-col table where "Number of features" header was clipped into "Column_2"
    if (
        len(columns) == 6
        and columns[0].lower() == "feature selection"
        and columns[1] == "Column_2"
    ):
        new_cols = [columns[0], "Number of features"] + columns[2:]
        new_rows = []
        for r in rows:
            new_r = {
                columns[0]: r.get(columns[0], ""),
                "Number of features": r.get("Column_2", ""),
            }
            for k in columns[2:]:
                new_r[k] = r.get(k, "")
            new_rows.append(new_r)
        return new_cols, new_rows

    # Case C: Top caption 'Table N | ...' swallowed into columns[], pushing 2-tier headers into rows[0] & rows[1]
    if TABLE_NUM_RE.match(columns[0]) and len(rows) >= 3:
        r0_vals = [str(rows[0].get(c, "")).strip() for c in columns]
        r1_vals = [str(rows[1].get(c, "")).strip() for c in columns]
        if (
            any(r0_vals[1:])
            and any(r1_vals[1:])
            and not any(re.search(r"\d", v) for v in r0_vals[1:] + r1_vals[1:])
        ):
            promoted_cols: list[str] = []
            current_group = ""
            seen: dict[str, int] = {}

            for idx in range(len(columns)):
                top_v = r0_vals[idx]
                sub_v = r1_vals[idx]
                if idx == 0:
                    name = sub_v or top_v or "Column_1"
                else:
                    if top_v:
                        current_group = top_v
                    if current_group and sub_v:
                        name = f"{current_group} :: {sub_v}"
                    else:
                        name = sub_v or current_group or f"Column_{idx + 1}"

                if name in seen:
                    seen[name] += 1
                    promoted_cols.append(f"{name}_{seen[name]}")
                else:
                    seen[name] = 0
                    promoted_cols.append(name)

            promoted_rows = [
                {promoted_cols[i]: str(r.get(columns[i], "")).strip() for i in range(len(columns))}
                for r in rows[2:]
            ]
            return promoted_cols, promoted_rows

    # Case D: Two-tier grouped header where row 0 contains sub-column names (no digits in data cells)
    if len(columns) >= 3 and len(rows) >= 2 and any(c.startswith("Column_") for c in columns):
        first_row = rows[0]
        r0_vals = [str(first_row.get(c, "")).strip() for c in columns]
        r0_data_vals = r0_vals[1:]
        if (
            any(r0_data_vals)
            and not any(re.search(r"\d", v) for v in r0_data_vals)
        ):
            promoted_cols = []
            current_group = ""
            seen = {}

            for idx, orig_col in enumerate(columns):
                sub_val = r0_vals[idx]
                if idx == 0:
                    if orig_col.startswith("Column_") or TABLE_NUM_RE.match(orig_col):
                        name = sub_val if sub_val else "Column_1"
                    else:
                        name = orig_col
                else:
                    if not orig_col.startswith("Column_"):
                        current_group = orig_col.strip()
                    if current_group and sub_val:
                        name = f"{current_group} :: {sub_val}"
                    else:
                        name = sub_val or current_group or orig_col

                if name in seen:
                    seen[name] += 1
                    promoted_cols.append(f"{name}_{seen[name]}")
                else:
                    seen[name] = 0
                    promoted_cols.append(name)

            promoted_rows = [
                {promoted_cols[i]: str(r.get(columns[i], "")).strip() for i in range(len(columns))}
                for r in rows[1:]
            ]
            return promoted_cols, promoted_rows

    return columns, rows


def _flatten_table_to_wide_row(table: dict) -> dict[str, str]:
    """
    Flatten a single table into a wide dictionary of
    '[Axis :: ][Section :: ][Subgroup :: ]Row_Label :: Column_Header' -> cell_value pairs,
    with a 'Comments' column placed immediately next to 'Caption'.
    """
    columns = table.get("columns", [])
    rows = table.get("rows", [])
    if not columns or not rows:
        return {}

    pages_str = ", ".join(str(p) for p in table.get("pages", []) if p is not None)
    flat: dict[str, str] = {
        "Table_Index": str(table.get("table_index", "")),
        "Pages": pages_str,
        "Caption": table.get("caption") or "",
        "Comments": str(table.get("comments") or ""),
    }

    # Pass-through when rows already contain pre-flattened hierarchical keys from table_extractor.py
    if columns[0] == "" and rows and not any(k in columns for k in rows[0].keys()):
        seen_keys: dict[str, int] = {}
        for row in rows:
            for k, v in row.items():
                val = str(v).strip()
                if val == "":
                    continue
                if k in seen_keys:
                    seen_keys[k] += 1
                    header = f"{k}_{seen_keys[k]}"
                else:
                    seen_keys[k] = 1
                    header = k
                flat[header] = val
        return flat

    columns, rows = _normalize_grouped_metric_table(columns, rows)

    row_key_col = columns[0]
    value_cols = columns[1:]

    include_axis = (
        bool(row_key_col)
        and not row_key_col.startswith("Column_")
        and not TABLE_NUM_RE.match(row_key_col)
        and row_key_col.strip().lower() not in STANDARD_ENTITY_COLS
    )
    axis_prefix = row_key_col.strip() if include_axis else ""

    current_section = ""
    current_subgroup = ""
    seen_keys = {}

    for row in rows:
        row_label = str(row.get(row_key_col, "")).strip()
        non_empty_vals = {
            col: str(row.get(col, "")).strip()
            for col in value_cols
            if str(row.get(col, "")).strip() != ""
        }

        if (
            not row_label
            and len(non_empty_vals) == 1
            and value_cols
            and value_cols[0] in non_empty_vals
        ):
            current_section = non_empty_vals[value_cols[0]]
            current_subgroup = ""
            continue

        if (
            row_label
            and len(non_empty_vals) == 1
            and value_cols
            and value_cols[0] in non_empty_vals
            and not re.search(r"\d", non_empty_vals[value_cols[0]])
        ):
            current_subgroup = f"{row_label} :: {non_empty_vals[value_cols[0]]}"
            continue

        if row_label and not non_empty_vals:
            if BATCH_OR_COHORT_RE.match(row_label):
                current_section = row_label
                current_subgroup = ""
            else:
                current_subgroup = row_label
            continue

        label_parts = [p for p in (axis_prefix, current_section, current_subgroup, row_label) if p]
        full_row_label = " :: ".join(label_parts) if label_parts else "Row"

        for col in value_cols:
            val = str(row.get(col, "")).strip()
            if val == "":
                continue
            base_header = f"{full_row_label} :: {col}" if col else full_row_label
            if base_header in seen_keys:
                seen_keys[base_header] += 1
                header = f"{base_header}_{seen_keys[base_header]}"
            else:
                seen_keys[base_header] = 1
                header = base_header
            flat[header] = val

    return flat


def _safe_sheet_name(paper_id: str, existing_names: set[str]) -> str:
    """Sanitize and truncate sheet title to Excel's 31-character limit."""
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", paper_id).strip() or "Paper"
    base = cleaned[:31]
    candidate = base
    counter = 2
    while candidate in existing_names:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing_names.add(candidate)
    return candidate


def export_papers_to_excel(json_paths: list[Path], excel_path: Path) -> Path:
    """
    Create a multi-sheet Excel workbook:
    - Sheet 1 ('Index'): Overview table of all papers with clickable links.
    - One sheet per paper:
      - Metadata block (header row + value row, ready for manual paste if metadata extraction is skipped)
      - One wide flattened block per condensed table (Table_Index, Pages, Caption, Comments, ...data...)
    """
    wb = Workbook()
    index_ws = wb.active
    index_ws.title = "Index"

    header_font = Font(bold=True, color="FFFFFF")
    meta_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    table_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    index_fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")

    index_headers = ["Paper_ID", "Sheet_Name", "Title", "Authors", "Year", "DOI", "Condensed_Tables"]
    index_ws.append(index_headers)
    for col_idx in range(1, len(index_headers) + 1):
        cell = index_ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = index_fill

    existing_sheets = {"Index"}

    for json_path in sorted(json_paths):
        with open(json_path, "r", encoding="utf-8") as f:
            payload = json.load(f)

        meta = payload.get("metadata") or {}
        extraction = payload.get("extraction") or payload
        raw_tables = extraction.get("tables", [])
        condensed_tables = _merge_continuation_tables(raw_tables)

        paper_id = meta.get("paper_id") or extraction.get("paper_id") or json_path.stem
        sheet_name = _safe_sheet_name(paper_id, existing_sheets)
        ws = wb.create_sheet(title=sheet_name)

        index_row_num = index_ws.max_row + 1
        index_ws.append([
            paper_id,
            sheet_name,
            meta.get("title") or "",
            meta.get("authors") or "",
            meta.get("year") or "",
            meta.get("doi") or "",
            len(condensed_tables),
        ])
        link_cell = index_ws.cell(row=index_row_num, column=2)
        link_cell.hyperlink = f"#'{sheet_name}'!A1"
        link_cell.font = Font(color="0563C1", underline="single")

        # Block 1: Paper Metadata (Header Row + Values Row)
        meta_fields = ["paper_id", "title", "authors", "year", "doi", "page_count"]
        ws.append(meta_fields)
        for c_idx in range(1, len(meta_fields) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.font = header_font
            cell.fill = meta_fill
        ws.append([
            meta.get("paper_id", paper_id),
            meta.get("title", ""),
            meta.get("authors", ""),
            meta.get("year", ""),
            meta.get("doi", ""),
            meta.get("page_count", ""),
        ])

        # Blocks 2..N: Each Condensed Table (Header Row + Values Row)
        for tbl in condensed_tables:
            ws.append([])
            flat_row = _flatten_table_to_wide_row(tbl)
            if not flat_row:
                continue

            headers = list(flat_row.keys())
            values = list(flat_row.values())

            header_row_idx = ws.max_row + 1
            ws.append(headers)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=header_row_idx, column=c_idx)
                cell.font = header_font
                cell.fill = table_fill
                cell.alignment = Alignment(wrap_text=True)

            ws.append(values)

        for c_idx in range(1, min(10, ws.max_column + 1)):
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = 32 if c_idx in (3, 4) else 24

    for c_idx, width in enumerate([20, 20, 45, 35, 10, 28, 18], start=1):
        index_ws.column_dimensions[get_column_letter(c_idx)].width = width

    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(excel_path)
    return excel_path