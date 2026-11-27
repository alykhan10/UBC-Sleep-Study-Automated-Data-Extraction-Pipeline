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

    # Re-number condensed tables sequentially (1, 2, 3, 4...)
    for new_idx, entry in enumerate(merged, start=1):
        entry["table_index"] = new_idx

    return merged


def _flatten_table_to_wide_row(table: dict) -> dict[str, str]:
    """
    Flatten a single table into a wide dictionary of
    '[Section :: ]Row_Label :: Column_Header' -> cell_value pairs.
    """
    columns = table.get("columns", [])
    rows = table.get("rows", [])
    if not columns or not rows:
        return {}

    row_key_col = columns[0]
    value_cols = columns[1:]

    pages_str = ", ".join(str(p) for p in table.get("pages", []) if p is not None)
    flat: dict[str, str] = {
        "Table_Index": str(table.get("table_index", "")),
        "Pages": pages_str,
        "Caption": table.get("caption") or "",
    }

    current_section = ""
    current_subgroup = ""
    seen_keys: dict[str, int] = {}

    for row in rows:
        row_label = str(row.get(row_key_col, "")).strip()
        non_empty_vals = {
            col: str(row.get(col, "")).strip()
            for col in value_cols
            if str(row.get(col, "")).strip() != ""
        }

        # Case 1: Centered section banner (col 0 is empty, single text in col 1, rest empty)
        if not row_label and len(non_empty_vals) == 1 and value_cols[0] in non_empty_vals:
            current_section = non_empty_vals[value_cols[0]]
            current_subgroup = ""
            continue

        # Case 2: Category subheader in col 0 with no numeric values (e.g., "Race", "Draw Period (n (%))")
        if row_label and not non_empty_vals:
            current_subgroup = row_label
            continue

        # Build hierarchical row identifier
        label_parts = [p for p in (current_section, current_subgroup, row_label) if p]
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
          * Metadata block (header row + value row)
          * One wide flattened block per condensed table (header row + value row)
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

        meta = payload.get("metadata", {})
        raw_tables = payload.get("extraction", {}).get("tables", [])
        condensed_tables = _merge_continuation_tables(raw_tables)

        paper_id = meta.get("paper_id") or json_path.stem
        sheet_name = _safe_sheet_name(paper_id, existing_sheets)
        ws = wb.create_sheet(title=sheet_name)

        # Add row to Index sheet with hyperlink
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

        # --------------------------------------------------------
        # Block 1: Paper Metadata (Header Row + Values Row)
        # --------------------------------------------------------
        meta_fields = ["paper_id", "title", "authors", "year", "doi", "page_count"]
        ws.append(meta_fields)
        for c_idx in range(1, len(meta_fields) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.font = header_font
            cell.fill = meta_fill
        ws.append([meta.get(k, "") for k in meta_fields])

        # --------------------------------------------------------
        # Blocks 2..N: Each Condensed Table (Header Row + Values Row)
        # --------------------------------------------------------
        for tbl in condensed_tables:
            ws.append([])  # Blank separator row for readability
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

        # Auto-adjust first few columns for clean initial display
        for c_idx in range(1, min(10, ws.max_column + 1)):
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = 26

    for c_idx, width in enumerate([20, 20, 45, 35, 10, 28, 18], start=1):
        index_ws.column_dimensions[get_column_letter(c_idx)].width = width

    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(excel_path)
    return excel_path