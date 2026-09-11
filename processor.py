import io
from typing import Any, Dict, List, Optional, Tuple
import openpyxl
from openpyxl.utils import column_index_from_string
import pandas as pd


def normalize_value(val: Any) -> str:
    """Sanitize and standardize cell values for key comparison."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    return str(val).strip().upper()


def make_composite_key(po: Any, style: Any) -> str:
    """Generate normalized composite key: PO_STYLE."""
    clean_po = normalize_value(po)
    clean_style = normalize_value(style)
    if not clean_po and not clean_style:
        return ""
    return f"{clean_po}_{clean_style}"


def parse_numeric_cell(val: Any) -> Any:
    """Parse numeric values (e.g., Unit Cost) so Excel formulas can compute."""
    if val is None:
        return None
    val_str = str(val).strip()
    if not val_str:
        return ""
    try:
        f = float(val_str)
        return int(f) if f.is_integer() else f
    except (ValueError, TypeError):
        return val_str


def build_lookup_table_from_csv(
    file_b_bytes: bytes,
    start_row: int = 2,
    col_po: str = "Y",
    col_style: str = "AB",
    col_ac: str = "AC",
    col_ad: str = "AD",
    col_al: str = "AL",
) -> Tuple[Dict[str, Dict[str, Any]], int]:
    """Read File B (CSV) into memory and construct a fast lookup map."""
    df_b = pd.read_csv(
        io.BytesIO(file_b_bytes),
        header=None,
        dtype=str,
        keep_default_na=False,
        encoding_errors="replace",
    )

    # Convert 1-based Excel column letters to 0-based DataFrame indices
    col_po_idx = column_index_from_string(col_po.upper()) - 1
    col_style_idx = column_index_from_string(col_style.upper()) - 1
    col_ac_idx = column_index_from_string(col_ac.upper()) - 1
    col_ad_idx = column_index_from_string(col_ad.upper()) - 1
    col_al_idx = column_index_from_string(col_al.upper()) - 1

    lookup: Dict[str, Dict[str, Any]] = {}
    duplicates_count = 0

    # Start row is 1-based (row 2 in CSV corresponds to index 1)
    data_df = df_b.iloc[start_row - 1 :]
    max_idx = max(col_po_idx, col_style_idx, col_ac_idx, col_ad_idx, col_al_idx)

    for _, row in data_df.iterrows():
        if len(row) <= max_idx:
            continue

        po_val = row[col_po_idx]
        style_val = row[col_style_idx]
        key = make_composite_key(po_val, style_val)

        if not key:
            continue

        if key in lookup:
            duplicates_count += 1
            continue  # Keep the first occurrence

        lookup[key] = {
            "val_ac": str(row[col_ac_idx]).strip() if row[col_ac_idx] else "",
            "val_ad": str(row[col_ad_idx]).strip() if row[col_ad_idx] else "",
            "val_al": parse_numeric_cell(row[col_al_idx]),
        }

    return lookup, duplicates_count


def process_and_update_workbook(
    file_a_bytes: bytes,
    file_b_bytes: bytes,
    file_a_name: str,
    start_row_a: int = 3,
    start_row_b: int = 2,
    col_a_po: str = "I",
    col_a_style: str = "J",
    col_a_dest_k: str = "K",
    col_a_dest_l: str = "L",
    col_a_dest_f: str = "F",
    col_b_po: str = "Y",
    col_b_style: str = "AB",
    col_b_ac: str = "AC",
    col_b_ad: str = "AD",
    col_b_al: str = "AL",
    sheet_name_a: Optional[str] = None,
) -> Tuple[io.BytesIO, Dict[str, int], List[Dict[str, Any]]]:
    """Updates File A using File B (CSV) data and returns the modified file buffer."""
    lookup_table, duplicates_in_b = build_lookup_table_from_csv(
        file_b_bytes=file_b_bytes,
        start_row=start_row_b,
        col_po=col_b_po,
        col_style=col_b_style,
        col_ac=col_b_ac,
        col_ad=col_b_ad,
        col_al=col_b_al,
    )

    # Preserve macros if File A is an xlsm file
    is_xlsm = file_a_name.lower().endswith(".xlsm")
    wb_a = openpyxl.load_workbook(
        io.BytesIO(file_a_bytes), keep_vba=is_xlsm, data_only=False
    )

    if sheet_name_a and sheet_name_a in wb_a.sheetnames:
        ws_a = wb_a[sheet_name_a]
    elif "Sheet1" in wb_a.sheetnames:
        ws_a = wb_a["Sheet1"]
    else:
        ws_a = wb_a.active

    col_a_po_idx = column_index_from_string(col_a_po.upper())
    col_a_style_idx = column_index_from_string(col_a_style.upper())
    col_k_idx = column_index_from_string(col_a_dest_k.upper())
    col_l_idx = column_index_from_string(col_a_dest_l.upper())
    col_f_idx = column_index_from_string(col_a_dest_f.upper())

    total_checked = 0
    matched_count = 0
    unmatched_records: List[Dict[str, Any]] = []

    consecutive_empty_count = 0
    max_consecutive_empty = 25

    for row_idx in range(start_row_a, ws_a.max_row + 1):
        po_cell_val = ws_a.cell(row=row_idx, column=col_a_po_idx).value
        style_cell_val = ws_a.cell(row=row_idx, column=col_a_style_idx).value
        key = make_composite_key(po_cell_val, style_cell_val)

        if not key:
            consecutive_empty_count += 1
            if consecutive_empty_count >= max_consecutive_empty:
                break
            continue

        consecutive_empty_count = 0
        total_checked += 1

        if key in lookup_table:
            matched_count += 1
            match_data = lookup_table[key]

            ws_a.cell(row=row_idx, column=col_k_idx, value=match_data["val_ac"])
            ws_a.cell(row=row_idx, column=col_l_idx, value=match_data["val_ad"])
            ws_a.cell(row=row_idx, column=col_f_idx, value=match_data["val_al"])
        else:
            unmatched_records.append(
                {
                    "Row": row_idx,
                    "Customer PO#": str(po_cell_val) if po_cell_val is not None else "",
                    "Style#": str(style_cell_val) if style_cell_val is not None else "",
                }
            )

    output_stream = io.BytesIO()
    wb_a.save(output_stream)
    output_stream.seek(0)
    wb_a.close()

    metrics = {
        "total_checked": total_checked,
        "matched": matched_count,
        "unmatched": len(unmatched_records),
        "file_b_duplicates_skipped": duplicates_in_b,
    }

    return output_stream, metrics, unmatched_records