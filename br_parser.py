"""br_parser.py - Parsers for Business Review Slide Maker source files.

Handles:
1. Room Attendant Productivity ('MONTHLY SCHEDULE - HOUSEKEEPING', .xlsx or .csv)
2. Guest Laundry MoM / YTD ('GUEST LAUNDRY 2026', .xlsx or .csv)
3. Full Income Statement extraction for Slide 2 & Slide 3 P&L tables
"""
import io
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd


MONTH_ABBR_ORDER = [
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
]


def _to_float(val: Any) -> Optional[float]:
    """Convert cell/CSV text (including formatted numbers/percentages) to float."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        if pd.isna(val):
            return None
        return float(val)
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "-", ""}:
        return None
    s = s.replace("Rp", "").replace("IDR", "").replace("%", "").strip()
    # Handle accounting parentheses e.g. (1,234)
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    # Remove thousands commas when clearly standard comma-separated thousands
    if "," in s and "." in s:
        s = s.replace(",", "")
    elif "," in s:
        # Either "1,752,909" or Indonesian decimal "22,6"
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2) and len(parts[0]) <= 3:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        num = float(s)
        return -num if neg else num
    except ValueError:
        return None


def _read_tabular_rows(source: Any, preferred_sheet_keywords: Tuple[str, ...] = ()) -> List[List[Any]]:
    """Read raw rows from an uploaded file or filesystem path (.csv or .xlsx)."""
    filename = ""
    raw_bytes: Optional[bytes] = None

    if isinstance(source, (str, os.PathLike)):
        filename = str(source)
        with open(source, "rb") as fh:
            raw_bytes = fh.read()
    elif hasattr(source, "getvalue"):
        filename = getattr(source, "name", "") or ""
        raw_bytes = source.getvalue()
    elif hasattr(source, "read"):
        filename = getattr(source, "name", "") or ""
        if hasattr(source, "seek"):
            source.seek(0)
        raw_bytes = source.read()
    else:
        raise ValueError("Unsupported input source for Business Review parser.")

    ext = os.path.splitext(filename.lower())[1]
    if ext == ".csv":
        text = raw_bytes.decode("utf-8-sig", errors="replace")
        import csv
        reader = csv.reader(io.StringIO(text))
        return [list(row) for row in reader]

    # Default / .xlsx
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    target_ws = wb.active
    if preferred_sheet_keywords:
        for sname in wb.sheetnames:
            up = sname.upper()
            if any(kw in up for kw in preferred_sheet_keywords):
                target_ws = wb[sname]
                break
    rows = []
    for row in target_ws.iter_rows(values_only=True):
        rows.append(list(row))
    return rows


def parse_ra_productivity(source: Any) -> Dict[str, Any]:
    """Parse Room Attendant Productivity from MONTHLY SCHEDULE - HOUSEKEEPING.

    Supports both:
    - Vertical summary block: columns Date, Day, RA, Credit, R.Avail, OCC, RS
    - Horizontal top schedule block: rows RA, Credit, R.Avail, OCC, RS across days 1..31
    """
    rows = _read_tabular_rows(source, preferred_sheet_keywords=("SCHEDULE", "HOUSEKEEPING", "RA", "PRODUCTIVITY"))

    # 1. Try vertical summary block first (Date, Day, RA, Credit, R.Avail, OCC, RS)
    daily_records: List[Dict[str, Any]] = []
    header_idx = None
    col_map: Dict[str, int] = {}

    for idx, row in enumerate(rows):
        norm = [str(c).strip().lower() if c is not None else "" for c in row]
        if "date" in norm and "ra" in norm and "credit" in norm and ("rs" in norm or "r.avail" in norm):
            header_idx = idx
            for c_idx, val in enumerate(norm):
                if val in ("date", "tgl", "tanggal"):
                    col_map["Date"] = c_idx
                elif val == "day":
                    col_map["Day"] = c_idx
                elif val == "ra":
                    col_map["RA"] = c_idx
                elif val == "credit":
                    col_map["Credit"] = c_idx
                elif val in ("r.avail", "r avail", "ravail", "room avail"):
                    col_map["R_Avail"] = c_idx
                elif val == "occ":
                    col_map["OCC"] = c_idx
                elif val == "rs":
                    col_map["RS"] = c_idx
            break

    if header_idx is not None and {"Date", "RA", "RS"}.issubset(col_map.keys()):
        for row in rows[header_idx + 1:]:
            if col_map["Date"] >= len(row):
                continue
            dt_val = _to_float(row[col_map["Date"]])
            if dt_val is None or not (1 <= dt_val <= 31):
                if daily_records:
                    break
                continue
            ra_val = _to_float(row[col_map["RA"]]) if col_map["RA"] < len(row) else None
            rs_val = _to_float(row[col_map["RS"]]) if col_map["RS"] < len(row) else None
            credit_val = _to_float(row[col_map["Credit"]]) if "Credit" in col_map and col_map["Credit"] < len(row) else None
            if credit_val is None and ra_val and rs_val is not None:
                credit_val = rs_val / ra_val
            ravail_val = _to_float(row[col_map["R_Avail"]]) if "R_Avail" in col_map and col_map["R_Avail"] < len(row) else None
            occ_val = _to_float(row[col_map["OCC"]]) if "OCC" in col_map and col_map["OCC"] < len(row) else None
            day_str = str(row[col_map["Day"]]).strip() if "Day" in col_map and col_map["Day"] < len(row) and row[col_map["Day"]] is not None else ""
            daily_records.append({
                "Date": int(round(dt_val)),
                "Day": day_str,
                "RA": int(round(ra_val)) if ra_val is not None else 0,
                "Credit": round(float(credit_val), 2) if credit_val is not None else 0.0,
                "R_Avail": int(round(ravail_val)) if ravail_val is not None else 0,
                "OCC": round(float(occ_val), 2) if occ_val is not None else 0.0,
                "RS": int(round(rs_val)) if rs_val is not None else 0,
            })

    # 2. Fallback: parse horizontal top block (rows labeled RA, Credit, R.Avail, OCC, RS)
    if not daily_records:
        metric_rows: Dict[str, List[Any]] = {}
        day_numbers_row: Optional[Tuple[int, int]] = None  # (row_idx, start_col)
        day_names_row: Optional[List[Any]] = None

        for idx, row in enumerate(rows[:60]):
            for c_idx in range(min(6, len(row))):
                cell = str(row[c_idx]).strip().lower() if row[c_idx] is not None else ""
                if cell in ("ra", "credit", "r.avail", "occ", "rs"):
                    metric_rows[cell] = row
            # Find day-number row (1, 2, 3, ...)
            norm = [str(c).strip() if c is not None else "" for c in row]
            for c_idx in range(max(0, len(norm) - 2)):
                if norm[c_idx:c_idx + 3] == ["1", "2", "3"]:
                    day_numbers_row = (idx, c_idx)
                    if idx + 1 < len(rows):
                        day_names_row = rows[idx + 1]
                    break

        if metric_rows and day_numbers_row is not None:
            r_idx, start_col = day_numbers_row
            num_row = rows[r_idx]
            for offset in range(31):
                c = start_col + offset
                if c >= len(num_row):
                    break
                d_num = _to_float(num_row[c])
                if d_num is None or not (1 <= d_num <= 31):
                    break
                ra_v = _to_float(metric_rows["ra"][c]) if "ra" in metric_rows and c < len(metric_rows["ra"]) else None
                cr_v = _to_float(metric_rows["credit"][c]) if "credit" in metric_rows and c < len(metric_rows["credit"]) else None
                av_v = _to_float(metric_rows["r.avail"][c]) if "r.avail" in metric_rows and c < len(metric_rows["r.avail"]) else None
                oc_v = _to_float(metric_rows["occ"][c]) if "occ" in metric_rows and c < len(metric_rows["occ"]) else None
                rs_v = _to_float(metric_rows["rs"][c]) if "rs" in metric_rows and c < len(metric_rows["rs"]) else None
                if cr_v is None and ra_v and rs_v is not None:
                    cr_v = rs_v / ra_v
                day_str = ""
                if day_names_row is not None and c < len(day_names_row) and day_names_row[c] is not None:
                    day_str = str(day_names_row[c]).strip()
                if ra_v is None and rs_v is None:
                    continue
                daily_records.append({
                    "Date": int(round(d_num)),
                    "Day": day_str,
                    "RA": int(round(ra_v)) if ra_v is not None else 0,
                    "Credit": round(float(cr_v), 2) if cr_v is not None else 0.0,
                    "R_Avail": int(round(av_v)) if av_v is not None else 0,
                    "OCC": round(float(oc_v), 2) if oc_v is not None else 0.0,
                    "RS": int(round(rs_v)) if rs_v is not None else 0,
                })

    if not daily_records:
        raise ValueError(
            "Tidak menemukan tabel Room Attendant Productivity "
            "(kolom Date, Day, RA, Credit, R.Avail, OCC, RS)."
        )

    df = pd.DataFrame(daily_records).sort_values("Date").reset_index(drop=True)
    valid_credits = df.loc[df["Credit"] > 0, "Credit"]
    avg_credit = round(float(valid_credits.mean()), 1) if not valid_credits.empty else 0.0
    total_rs = int(df["RS"].sum())
    avg_occ = round(float(df["OCC"].mean()), 2) if not df.empty else 0.0

    return {
        "daily_df": df,
        "avg_credit": avg_credit,
        "total_rs": total_rs,
        "avg_occ": avg_occ,
        "days_count": len(df),
    }


def parse_guest_laundry_mom(source: Any) -> Dict[str, Any]:
    """Parse GUEST LAUNDRY 2026 monthly table (Budget, Revenue, Cost, Variance, Cost %, Revenue % Budget)."""
    rows = _read_tabular_rows(source, preferred_sheet_keywords=("LAUNDRY", "GUEST", "MOM"))

    header_idx = None
    col_map: Dict[str, int] = {}
    for idx, row in enumerate(rows):
        norm = [re.sub(r"\s+", " ", str(c).strip().upper()) if c is not None else "" for c in row]
        if "MONTH" in norm and "BUDGET" in norm and "REVENUE" in norm and "COST" in norm:
            header_idx = idx
            for c_idx, val in enumerate(norm):
                if val == "NO":
                    col_map["NO"] = c_idx
                elif val == "MONTH":
                    col_map["MONTH"] = c_idx
                elif val == "BUDGET":
                    col_map["BUDGET"] = c_idx
                elif val == "REVENUE":
                    col_map["REVENUE"] = c_idx
                elif val == "COST":
                    col_map["COST"] = c_idx
            break

    if header_idx is None:
        raise ValueError(
            "Tidak menemukan header tabel Guest Laundry (NO, MONTH, BUDGET, REVENUE, COST)."
        )

    monthly_rows: List[Dict[str, Any]] = []
    for row in rows[header_idx + 1:]:
        if col_map["MONTH"] >= len(row):
            continue
        month_raw = row[col_map["MONTH"]]
        if month_raw is None:
            continue
        month_code = str(month_raw).strip().upper()[:3]
        if "TOTAL" in str(month_raw).strip().upper() or month_code not in MONTH_ABBR_ORDER:
            continue

        budget = _to_float(row[col_map["BUDGET"]]) if col_map["BUDGET"] < len(row) else 0.0
        revenue = _to_float(row[col_map["REVENUE"]]) if col_map["REVENUE"] < len(row) else 0.0
        cost = _to_float(row[col_map["COST"]]) if col_map["COST"] < len(row) else 0.0

        budget = float(budget or 0.0)
        revenue = float(revenue or 0.0)
        cost = float(cost or 0.0)

        # Stop or skip future empty months where all 3 metrics are zero unless NO is explicitly populated with data
        if budget == 0.0 and revenue == 0.0 and cost == 0.0:
            continue

        variance = revenue - budget
        cost_pct = (cost / revenue * 100.0) if revenue > 0 else 0.0
        rev_pct_budget = (revenue / budget * 100.0) if budget > 0 else 0.0
        no_val = _to_float(row[col_map["NO"]]) if "NO" in col_map and col_map["NO"] < len(row) else None

        monthly_rows.append({
            "NO": int(round(no_val)) if no_val is not None else (MONTH_ABBR_ORDER.index(month_code) + 1),
            "MONTH": month_code,
            "BUDGET": budget,
            "REVENUE": revenue,
            "COST": cost,
            "VARIANCE": variance,
            "COST_PCT": round(cost_pct, 2),
            "REV_PCT_BUDGET": round(rev_pct_budget, 2),
        })

    if not monthly_rows:
        raise ValueError("Tidak ada baris bulanan yang valid di file Guest Laundry.")

    df = pd.DataFrame(monthly_rows)
    tot_budget = float(df["BUDGET"].sum())
    tot_revenue = float(df["REVENUE"].sum())
    tot_cost = float(df["COST"].sum())
    tot_var = tot_revenue - tot_budget
    tot_cost_pct = round((tot_cost / tot_revenue * 100.0) if tot_revenue > 0 else 0.0, 2)
    tot_rev_pct = round((tot_revenue / tot_budget * 100.0) if tot_budget > 0 else 0.0, 2)

    return {
        "monthly_df": df,
        "ytd": {
            "BUDGET": tot_budget,
            "REVENUE": tot_revenue,
            "COST": tot_cost,
            "VARIANCE": tot_var,
            "COST_PCT": tot_cost_pct,
            "REV_PCT_BUDGET": tot_rev_pct,
        },
    }


def _detect_is_columns(ws) -> Dict[str, int]:
    """Detect Actual, Budget, Variance and Ratio column indices (1-based) in an IS worksheet."""
    cols = {
        "actual": 3,
        "actual_ratio": 9,
        "budget": 11,
        "budget_ratio": 13,
        "variance": 15,
        "variance_ratio": 17,
    }
    for row_idx in range(1, min(18, ws.max_row + 1)):
        row_vals = [
            re.sub(r"\s+", " ", str(ws.cell(row_idx, c).value).strip().upper())
            if ws.cell(row_idx, c).value is not None else ""
            for c in range(1, min(25, ws.max_column + 1))
        ]
        if any("ACTUAL" in v for v in row_vals) and any("BUDGET" in v for v in row_vals):
            act_col = next((i + 1 for i, v in enumerate(row_vals) if "ACTUAL" in v), None)
            bud_col = next((i + 1 for i, v in enumerate(row_vals) if "BUDGET" in v), None)
            var_col = next((i + 1 for i, v in enumerate(row_vals) if "VARIANCE" in v), None)
            ratios = [i + 1 for i, v in enumerate(row_vals) if "RATIO" in v or v == "%"]
            if act_col:
                cols["actual"] = act_col
                r_after_act = [r for r in ratios if r > act_col and (not bud_col or r < bud_col)]
                if r_after_act:
                    cols["actual_ratio"] = r_after_act[0]
            if bud_col:
                cols["budget"] = bud_col
                r_after_bud = [r for r in ratios if r > bud_col and (not var_col or r < var_col)]
                if r_after_bud:
                    cols["budget_ratio"] = r_after_bud[0]
            if var_col:
                cols["variance"] = var_col
                r_after_var = [r for r in ratios if r > var_col]
                if r_after_var:
                    cols["variance_ratio"] = r_after_var[0]
            break
    return cols


def parse_income_statement_for_br(is_path: str) -> Dict[str, pd.DataFrame]:
    """Parse complete Room Division & Laundry Dept P&L rows (including subtotals) for Slides 2 & 3."""
    wb = openpyxl.load_workbook(is_path, data_only=True)
    target_sheets = [s for s in wb.sheetnames if "ROOM" in s.upper() or "LAUNDRY" in s.upper()]
    if not target_sheets:
        target_sheets = [wb.sheetnames[0]]

    room_rows: List[Dict[str, Any]] = []
    laundry_rows: List[Dict[str, Any]] = []

    for sname in target_sheets:
        ws = wb[sname]
        is_laundry = "LAUNDRY" in sname.upper()
        bucket = laundry_rows if is_laundry else room_rows
        cols = _detect_is_columns(ws)

        in_hk_section = is_laundry  # Laundry sheet keeps all sections; Room Div filters to HK + totals
        has_hk_markers = False
        all_room_fallback: List[Dict[str, Any]] = []

        for row_idx in range(1, ws.max_row + 1):
            col1 = ws.cell(row_idx, 1).value
            desc = str(col1).strip() if col1 is not None else ""
            if re.sub(r"\s+", " ", desc).lower() == "paper suplies":
                desc = "Paper Supplies"

            actual_v = _to_float(ws.cell(row_idx, cols["actual"]).value)
            ratio_actual_v = _to_float(ws.cell(row_idx, cols["actual_ratio"]).value)
            budget_v = _to_float(ws.cell(row_idx, cols["budget"]).value)
            ratio_budget_v = _to_float(ws.cell(row_idx, cols["budget_ratio"]).value)
            var_amt_v = _to_float(ws.cell(row_idx, cols["variance"]).value)
            var_pct_v = _to_float(ws.cell(row_idx, cols["variance_ratio"]).value)

            low = desc.lower()
            is_section_header = bool(desc) and any(
                k in low
                for k in (
                    "payroll & rel. exp",
                    "other expenses",
                    "sales & income",
                    "cost of good sold",
                )
            ) and actual_v is None

            is_total = bool(desc) and any(
                k in low
                for k in (
                    "total payroll",
                    "total other",
                    "total room",
                    "total sales",
                    "total cost",
                    "total laundry",
                    "profit/loss",
                )
            )

            # Capture blank-label HK Payroll subtotal row right inside HK Payroll block
            is_blank_subtotal = (not desc) and in_hk_section and (actual_v is not None and budget_v is not None)

            if not desc and not is_blank_subtotal:
                continue
            if actual_v is None and budget_v is None and not is_section_header and not is_total:
                continue

            # Track HK vs FO sections on Room Division sheet
            if not is_laundry:
                if "payroll & rel. exp" in low and "hk" in low and actual_v is None:
                    in_hk_section = True
                    has_hk_markers = True
                elif "other expenses hk" in low and actual_v is None:
                    in_hk_section = True
                    has_hk_markers = True
                elif is_section_header:
                    in_hk_section = False

            act = float(actual_v or 0.0)
            bud = float(budget_v or 0.0)
            var_amt = float(var_amt_v) if var_amt_v is not None else (act - bud)
            var_pct = float(var_pct_v) if var_pct_v is not None else ((var_amt / bud * 100.0) if bud != 0 else 0.0)

            rec = {
                "Description": desc,
                "Actual": act,
                "Actual_Ratio": float(ratio_actual_v or 0.0),
                "Budget": bud,
                "Budget_Ratio": float(ratio_budget_v or 0.0),
                "Variance": var_amt,
                "Variance_Ratio": var_pct,
                "Is_Header": is_section_header,
                "Is_Total": is_total or is_blank_subtotal,
            }

            if is_laundry:
                bucket.append(rec)
            else:
                if desc:
                    all_room_fallback.append(rec)
                is_room_div_summary = any(
                    k in low
                    for k in (
                        "total payroll & rel. exp. room div",
                        "total other expenses hk",
                        "total other expenses room div",
                        "total room div. expense",
                        "room division profit/loss",
                    )
                )
                if in_hk_section or is_room_div_summary:
                    bucket.append(rec)
                if is_blank_subtotal or "total other expenses hk" in low:
                    in_hk_section = False

        if not is_laundry and not has_hk_markers and all_room_fallback:
            room_rows.extend(all_room_fallback)

    return {
        "room_division": pd.DataFrame(room_rows),
        "laundry_dept": pd.DataFrame(laundry_rows),
    }
