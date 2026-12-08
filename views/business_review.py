"""Business Review Slide Maker view."""
import calendar
import importlib
import os
import tempfile
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st

importlib.invalidate_caches()

import br_exporter
import br_parser
import matcher
import parser
import room_cost
import ui_components
import data.storage as _data_storage
from data.months import (
    cached_reconcile_month,
    discover_month_folders,
    get_default_data_dir,
    month_key_from_label,
    sorted_month_folders,
)
if not hasattr(_data_storage, "load_all_business_review_sections"):
    importlib.reload(_data_storage)
from data.storage import load_all_business_review_sections, save_business_review_section
from ui.formatting import format_idr
from ui.security import safe_filename, sanitize_html, validate_upload_size


def _prev_month_key(month_key: str) -> str:
    year, month = (int(x) for x in month_key.split("-"))
    if month == 1:
        return f"{year - 1}-12"
    return f"{year}-{month - 1:02d}"


def _label_from_month_key(month_key: str) -> str:
    year, month = (int(x) for x in month_key.split("-"))
    return f"{calendar.month_name[month]} {year}"


def _short_yy_from_label(label: str) -> str:
    parts = label.strip().split()
    if len(parts) >= 2 and len(parts[-1]) == 4 and parts[-1].isdigit():
        return f"{parts[0]} {parts[-1][2:]}"
    return label


def _month_abbr_from_key(month_key: str) -> str:
    month_num = int(month_key.split("-")[1])
    return calendar.month_abbr[month_num].upper()


def _load_month_reconciled(folder_path: Optional[str], month_label: str) -> Tuple[Optional[dict], Dict[str, pd.DataFrame]]:
    """Load reconciled expenses + full Business Review IS tables for a local month folder."""
    if not folder_path or not os.path.isdir(folder_path):
        return None, {"room_division": pd.DataFrame(), "laundry_dept": pd.DataFrame()}
    files = parser.find_month_files(folder_path)
    if not files.get("dtb"):
        return None, {"room_division": pd.DataFrame(), "laundry_dept": pd.DataFrame()}
    is_path = files.get("is_mtd")
    cons_path = files.get("consumption")
    reconciled = cached_reconcile_month(files["dtb"], is_path, cons_path, month_label)
    is_tables = (
        br_parser.parse_income_statement_for_br(is_path)
        if is_path and os.path.exists(is_path)
        else {"room_division": pd.DataFrame(), "laundry_dept": pd.DataFrame()}
    )
    return reconciled, is_tables


def _reconcile_uploaded_month(dtb_up, is_up, cons_up, month_label: str) -> Tuple[Optional[dict], Dict[str, pd.DataFrame]]:
    """Reconcile uploaded Excel files for a month."""
    if dtb_up is None:
        return None, {"room_division": pd.DataFrame(), "laundry_dept": pd.DataFrame()}
    with tempfile.TemporaryDirectory() as tmpdir:
        dtb_p = os.path.join(tmpdir, safe_filename(dtb_up.name, "dtb.xlsx"))
        with open(dtb_p, "wb") as f:
            f.write(dtb_up.getvalue())
        dtb_df = parser.parse_detail_trial_balance(dtb_p)

        is_df = pd.DataFrame()
        is_tables = {"room_division": pd.DataFrame(), "laundry_dept": pd.DataFrame()}
        if is_up is not None:
            is_p = os.path.join(tmpdir, safe_filename(is_up.name, "is.xlsx"))
            with open(is_p, "wb") as f:
                f.write(is_up.getvalue())
            is_df = parser.parse_income_statement(is_p)
            is_tables = br_parser.parse_income_statement_for_br(is_p)

        cons_df = pd.DataFrame()
        if cons_up is not None:
            cons_p = os.path.join(tmpdir, safe_filename(cons_up.name, "cons.xlsx"))
            with open(cons_p, "wb") as f:
                f.write(cons_up.getvalue())
            cons_df = parser.parse_consumption_report(cons_p)

        reconciled = matcher.reconcile_monthly_expenses(dtb_df, is_df, cons_df)
        return reconciled, is_tables


def _prefer_nonzero(saved_val: Any, auto_val: float) -> float:
    """Use saved value when explicitly non-zero; otherwise fall back to auto-computed value."""
    try:
        s_num = float(saved_val) if saved_val is not None else 0.0
    except (TypeError, ValueError):
        s_num = 0.0
    if s_num > 0:
        return s_num
    return float(auto_val or 0.0)


def _extract_sr_metrics(
    reconciled: Optional[dict],
    occ_pct: float,
    occ_rooms: float,
) -> Dict[str, Any]:
    """Extract Guest Supplies Top 10, SR Other Supplies, and category totals (SR vouchers only)."""
    cat_totals = {
        "Guest Supplies": 0.0,
        "Cleaning Supplies": 0.0,
        "Paper Supplies": 0.0,
        "Printing & Stationery": 0.0,
    }
    top10_gs: List[Dict[str, Any]] = []
    other_items: List[Dict[str, Any]] = []

    if reconciled is not None:
        trxs = reconciled.get("transactions", pd.DataFrame())
        if not trxs.empty and "Voucher_Ref" in trxs.columns:
            # Store Requisition (SR) items come from GDC/OUT or HK/IN store vouchers.
            # Filtering to SR vouchers keeps Printing & Stationery consistent with Slide 7
            # (excludes non-SR vendor invoices like laptops or photocopier leases).
            sr_mask = trxs["Voucher_Ref"].astype(str).str.contains(r"GDC/OUT|HK/IN", case=False, na=False)
            sr_trxs = trxs[sr_mask] if sr_mask.any() else trxs
            sr_items = sr_trxs.groupby(["Category", "Item_Name"], as_index=False).agg(
                Total_Qty=("Qty", "sum"),
                Unit=("Unit", lambda u: next((str(x) for x in u if str(x).strip() and str(x) != "nan"), "")),
                Avg_Unit_Price=("Unit_Price", "mean"),
                Total_Amount=("Amount", "sum"),
            )
        else:
            sr_items = reconciled.get("item_summary", pd.DataFrame())

        if not sr_items.empty:
            for _, row in sr_items.iterrows():
                cname = str(row.get("Category", "")).strip().lower()
                amt = float(row.get("Total_Amount", 0.0) or 0.0)
                if "guest" in cname and "suppl" in cname:
                    cat_totals["Guest Supplies"] += amt
                elif "cleaning" in cname and "suppl" in cname:
                    cat_totals["Cleaning Supplies"] += amt
                elif "paper" in cname and ("suppl" in cname or "supl" in cname):
                    cat_totals["Paper Supplies"] += amt
                elif "printing" in cname or "stationery" in cname:
                    cat_totals["Printing & Stationery"] += amt

            gs_mask = sr_items["Category"].str.lower().str.contains("guest", na=False)
            gs_items = sr_items[gs_mask].sort_values("Total_Amount", ascending=False).head(10)
            top10_gs = gs_items.to_dict(orient="records")

            other_mask = sr_items["Category"].str.lower().str.contains("cleaning|paper|printing|stationery", na=False)
            other_df = sr_items[other_mask].copy()
            if not other_df.empty:
                order_map = {"cleaning": 1, "paper": 2, "printing": 3, "stationery": 3}
                other_df["_ord"] = other_df["Category"].str.lower().apply(
                    lambda c: next((v for k, v in order_map.items() if k in c), 9)
                )
                other_df = other_df.sort_values(["_ord", "Total_Amount"], ascending=[True, False]).drop(columns=["_ord"])
                other_items = other_df.to_dict(orient="records")

    gs_total = cat_totals["Guest Supplies"]
    cpr = (gs_total / occ_rooms) if occ_rooms > 0 else 0.0
    return {
        "stats": {
            "occ_pct": float(occ_pct),
            "occ_rooms": float(occ_rooms),
            "cost_per_room": float(cpr),
            "total_sr": float(gs_total),
        },
        "top10_gs": top10_gs,
        "other_items": other_items,
        "cat_totals": cat_totals,
    }


def _extract_over_budget_rows(reconciled: Optional[dict]) -> List[Dict[str, Any]]:
    if reconciled is None:
        return []
    cat_df = reconciled.get("category_summary", pd.DataFrame())
    item_df = reconciled.get("item_summary", pd.DataFrame())
    if cat_df.empty:
        return []

    over_cats = cat_df[cat_df["Status"] == "Over Budget"].sort_values("Variance_IDR", ascending=False)
    rows: List[Dict[str, Any]] = []
    for _, c_row in over_cats.iterrows():
        cat_name = str(c_row["Category"])
        cat_actual = float(c_row.get("Actual", 0.0) or 0.0)
        rows.append({"row_type": "category", "Item_Name": cat_name})

        if not item_df.empty:
            sub = item_df[item_df["Category"] == cat_name].sort_values("Total_Amount", ascending=False)
            for _, it in sub.iterrows():
                rows.append({
                    "row_type": "item",
                    "Item_Name": str(it.get("Item_Name", "")),
                    "Qty": float(it.get("Total_Qty", 0.0) or 0.0),
                    "Unit": str(it.get("Unit", "")),
                    "Avg_Price": float(it.get("Avg_Unit_Price", 0.0) or 0.0),
                    "Total_Spend": float(it.get("Total_Amount", 0.0) or 0.0),
                })
        rows.append({"row_type": "subtotal", "Total_Spend": cat_actual})
    return rows


def _extract_hk_breakdown_items(room_div_df: pd.DataFrame, reconciled: Optional[dict]) -> List[Tuple[str, float]]:
    if room_div_df is not None and not room_div_df.empty:
        rows = room_div_df[
            (~room_div_df["Is_Header"]) & (~room_div_df["Is_Total"]) & (room_div_df["Actual"] > 0)
        ]
        if not rows.empty:
            return [(str(r["Description"]), float(r["Actual"])) for _, r in rows.iterrows()]
    if reconciled is not None:
        cat_df = reconciled.get("category_summary", pd.DataFrame())
        if not cat_df.empty:
            return [(str(r["Category"]), float(r["Actual"])) for _, r in cat_df.iterrows() if float(r["Actual"]) > 0]
    return []


def _default_room_occ(month_key: str, ra_df: Optional[pd.DataFrame] = None) -> Tuple[float, float]:
    """Resolve Occupancy % and Occupied Rooms from RA schedule or saved daily room costs."""
    if ra_df is not None and not ra_df.empty:
        return round(float(ra_df["OCC"].mean()), 2), float(ra_df["RS"].sum())
    try:
        daily = room_cost.load_daily_room_costs(month_key)
        if not daily.empty:
            occ_vals = daily["Occupancy"].dropna()
            occ = round(float(occ_vals.mean()), 2) if not occ_vals.empty else 0.0
            rs = float(daily["Room_Nights"].dropna().sum())
            return occ, rs
    except Exception:
        pass
    return 0.0, 0.0


def render_business_review() -> None:
    """Render the Business Review Slide Maker workspace."""
    st.markdown('<div class="main-header">📊 Business Review Slide Maker</div>', unsafe_allow_html=True)
    st.caption(
        "Susun presentasi Housekeeping Business Review (14 slide format Santika) dari data bulanan, "
        "jadwal Room Attendant, Guest Laundry MoM, dan input manual tersimpan."
    )

    base_dir = st.session_state.get("selected_data_dir", get_default_data_dir())
    folders = discover_month_folders(base_dir) if os.path.exists(base_dir) else {}
    sorted_folders = sorted_month_folders(folders)

    # Sidebar Period & Source Setup
    st.sidebar.markdown("### 📅 Periode Business Review")
    if sorted_folders:
        month_labels = [lbl for lbl, _, _ in sorted_folders]
        default_idx = len(month_labels) - 1
        cur_choice = st.sidebar.selectbox("Bulan Laporan (Current)", options=month_labels, index=default_idx)
        cur_folder = folders.get(cur_choice)
        cur_key = month_key_from_label(cur_choice) or datetime.now().strftime("%Y-%m")

        prev_options = ["(Upload Manual / Kosong)"] + [lbl for lbl in month_labels if lbl != cur_choice]
        # Prefer immediately preceding folder if present
        default_prev_idx = 0
        expected_prev_key = _prev_month_key(cur_key)
        for i, lbl in enumerate(prev_options):
            if month_key_from_label(lbl) == expected_prev_key:
                default_prev_idx = i
                break
        prev_choice = st.sidebar.selectbox("Bulan Pembanding (Previous)", options=prev_options, index=default_prev_idx)
        prev_folder = folders.get(prev_choice) if prev_choice in folders else None
        prev_label = _label_from_month_key(expected_prev_key) if prev_choice not in folders else prev_choice
        prev_key = month_key_from_label(prev_label) or expected_prev_key
    else:
        today = datetime.now()
        month_keys = [
            f"{(today.year if today.month - i > 0 else today.year - 1)}-{(today.month - i - 1) % 12 + 1:02d}"
            for i in range(12)
        ]
        cur_key = st.sidebar.selectbox("Bulan Laporan (YYYY-MM)", options=month_keys, index=0)
        cur_choice = _label_from_month_key(cur_key)
        cur_folder = None
        prev_key = _prev_month_key(cur_key)
        prev_label = _label_from_month_key(prev_key)
        prev_folder = None

    saved = load_all_business_review_sections(cur_key)

    # Load auto data from local month folders (or allow manual upload override)
    cur_reconciled, cur_is_tables = _load_month_reconciled(cur_folder, cur_choice)
    prev_reconciled, _ = _load_month_reconciled(prev_folder, prev_label)

    # Tabs
    tab_sources, tab_comp, tab_linen, tab_pa, tab_export = st.tabs([
        "1. Sumber Data & Upload",
        "2. Komparasi & Laundry (Slide 5-9)",
        "3. Inventory Linen (Slide 11)",
        "4. Public Area & Action Plan (Slide 12-13)",
        "5. Preview & Export PPTX",
    ])

    # ------------------------------------------------------------------
    # TAB 1: Data Sources & Uploaders
    # ------------------------------------------------------------------
    with tab_sources:
        st.markdown("#### Sumber Data Utama")
        c_left, c_right = st.columns(2)
        with c_left:
            if cur_reconciled is not None:
                st.success(f"Folder **{sanitize_html(cur_choice)}** termuat otomatis ({len(cur_reconciled['transactions'])} transaksi).")
            else:
                st.warning(f"Folder lokal **{sanitize_html(cur_choice)}** tidak ditemukan / belum punya DTB. Anda bisa upload manual di bawah.")
                with st.expander("Upload Manual Workbook Bulan Laporan", expanded=True):
                    up_dtb = st.file_uploader("Detail Trial Balance (.xlsx)", type=["xlsx"], key=f"br_dtb_{cur_key}")
                    up_is = st.file_uploader("Income Statement Dept (.xlsx)", type=["xlsx"], key=f"br_is_{cur_key}")
                    up_cons = st.file_uploader("Consumption Report (.xlsx)", type=["xlsx"], key=f"br_cons_{cur_key}")
                    if up_dtb is not None:
                        validate_upload_size(up_dtb)
                        cur_reconciled, cur_is_tables = _reconcile_uploaded_month(up_dtb, up_is, up_cons, cur_choice)
                        st.success("Workbook bulan laporan berhasil diproses.")

        with c_right:
            if prev_reconciled is not None:
                st.info(f"Pembanding **{sanitize_html(prev_label)}** termuat otomatis ({len(prev_reconciled['transactions'])} transaksi).")
            else:
                st.caption(f"Data pembanding **{sanitize_html(prev_label)}** belum termuat dari folder lokal.")
                with st.expander("Upload Manual Workbook Bulan Pembanding (Opsional)"):
                    p_dtb = st.file_uploader("Detail Trial Balance Prev (.xlsx)", type=["xlsx"], key=f"br_pdtb_{cur_key}")
                    p_is = st.file_uploader("Income Statement Prev (.xlsx)", type=["xlsx"], key=f"br_pis_{cur_key}")
                    p_cons = st.file_uploader("Consumption Prev (.xlsx)", type=["xlsx"], key=f"br_pcons_{cur_key}")
                    if p_dtb is not None:
                        validate_upload_size(p_dtb)
                        prev_reconciled, _ = _reconcile_uploaded_month(p_dtb, p_is, p_cons, prev_label)
                        st.success("Workbook pembanding berhasil diproses.")

        st.divider()
        st.markdown("#### Upload File Tambahan (Room Attendant & Guest Laundry)")
        u1, u2 = st.columns(2)

        with u1:
            st.markdown("**Room Attendant Productivity (`MONTHLY SCHEDULE - HOUSEKEEPING`)**")
            ra_file = st.file_uploader(
                "Upload Schedule HK (.xlsx / .csv)",
                type=["xlsx", "csv"],
                key=f"br_ra_up_{cur_key}",
                help="Mendukung format tabel vertikal (Date, Day, RA, Credit, R.Avail, OCC, RS) maupun header horizontal jadwal.",
            )
            if ra_file is not None:
                try:
                    validate_upload_size(ra_file)
                    parsed_ra = br_parser.parse_ra_productivity(ra_file)
                    ra_payload = {
                        "rows": parsed_ra["daily_df"].to_dict(orient="records"),
                        "avg_credit": parsed_ra["avg_credit"],
                        "total_rs": parsed_ra["total_rs"],
                        "avg_occ": parsed_ra["avg_occ"],
                    }
                    save_business_review_section(cur_key, "ra_productivity", ra_payload)
                    saved["ra_productivity"] = ra_payload
                    st.success(
                        f"RA Productivity tersimpan: {parsed_ra['days_count']} hari, "
                        f"Avg Credit = {parsed_ra['avg_credit']:.1f} room/day/RA."
                    )
                except Exception as exc:
                    st.error(f"Gagal membaca RA Productivity: {exc}")
            elif "ra_productivity" in saved:
                ra_saved = saved["ra_productivity"]
                st.caption(
                    f"Data tersimpan: {len(ra_saved.get('rows', []))} hari | "
                    f"Avg Credit: {ra_saved.get('avg_credit', 0):.1f} room/day/RA"
                )

        with u2:
            st.markdown("**Guest Laundry MoM & YTD (`GUEST LAUNDRY 2026`)**")
            gl_file = st.file_uploader(
                "Upload Guest Laundry (.xlsx / .csv)",
                type=["xlsx", "csv"],
                key=f"br_gl_up_{cur_key}",
                help="Kolom: NO, MONTH, BUDGET, REVENUE, COST, VARIANCE, COST %, REVENUE % BUDGET.",
            )
            if gl_file is not None:
                try:
                    validate_upload_size(gl_file)
                    parsed_gl = br_parser.parse_guest_laundry_mom(gl_file)
                    gl_payload = {
                        "rows": parsed_gl["monthly_df"].to_dict(orient="records"),
                        "ytd": parsed_gl["ytd"],
                    }
                    save_business_review_section(cur_key, "laundry_mom", gl_payload)
                    saved["laundry_mom"] = gl_payload
                    st.success(
                        f"Guest Laundry MoM tersimpan: {len(gl_payload['rows'])} bulan, "
                        f"YTD Revenue = {format_idr(parsed_gl['ytd']['REVENUE'])}."
                    )
                except Exception as exc:
                    st.error(f"Gagal membaca Guest Laundry MoM: {exc}")
            elif "laundry_mom" in saved:
                gl_saved = saved["laundry_mom"]
                st.caption(
                    f"Data tersimpan: {len(gl_saved.get('rows', []))} bulan | "
                    f"YTD Revenue: {format_idr(gl_saved.get('ytd', {}).get('REVENUE', 0))}"
                )

    # Resolve RA Productivity & Guest Laundry MoM data from saved state
    ra_saved = saved.get("ra_productivity", {})
    ra_df = pd.DataFrame(ra_saved.get("rows", []))
    avg_credit_cur = float(ra_saved.get("avg_credit", 0.0) or 0.0)

    gl_saved = saved.get("laundry_mom", {})
    gl_df = pd.DataFrame(gl_saved.get("rows", []))
    gl_ytd = gl_saved.get("ytd", {})

    # Extract current & prev month Guest Laundry figures from Guest Laundry MoM if available
    cur_abbr = _month_abbr_from_key(cur_key)
    prev_abbr = _month_abbr_from_key(prev_key)
    auto_l_rev = auto_l_bud = auto_l_cost = auto_l_prev_rev = 0.0
    if not gl_df.empty and "MONTH" in gl_df.columns:
        cur_match = gl_df[gl_df["MONTH"] == cur_abbr]
        if not cur_match.empty:
            auto_l_rev = float(cur_match.iloc[0]["REVENUE"])
            auto_l_bud = float(cur_match.iloc[0]["BUDGET"])
            auto_l_cost = float(cur_match.iloc[0]["COST"])
        prev_match = gl_df[gl_df["MONTH"] == prev_abbr]
        if not prev_match.empty:
            auto_l_prev_rev = float(prev_match.iloc[0]["REVENUE"])

    # Default Occupancy, Occupied Rooms & Previous RA Credit
    # Prefer Room Cost / DSR database first for occupancy & occupied rooms because
    # DSR matches official Night Audit totals; fall back to RA schedule when DSR is empty.
    auto_cur_occ, auto_cur_rooms = _default_room_occ(cur_key, None)
    if auto_cur_rooms <= 0 and not ra_df.empty:
        auto_cur_occ, auto_cur_rooms = _default_room_occ(cur_key, ra_df)

    prev_saved = load_all_business_review_sections(prev_key)
    prev_ra_saved = prev_saved.get("ra_productivity", {})
    prev_ra_df = pd.DataFrame(prev_ra_saved.get("rows", []))
    auto_prev_ra_avg = float(prev_ra_saved.get("avg_credit", 0.0) or 0.0)
    auto_prev_occ, auto_prev_rooms = _default_room_occ(prev_key, None)
    if auto_prev_rooms <= 0 and not prev_ra_df.empty:
        auto_prev_occ, auto_prev_rooms = _default_room_occ(prev_key, prev_ra_df)

    # Also check Income Statement Laundry Dept for budget cost if available
    is_laundry_df = cur_is_tables.get("laundry_dept", pd.DataFrame())
    auto_l_cost_bud: Optional[float] = None
    if not is_laundry_df.empty:
        sales_row = is_laundry_df[is_laundry_df["Description"].str.lower().str.contains("guest laundry|total sales", na=False)]
        if not sales_row.empty:
            if auto_l_rev <= 0:
                auto_l_rev = float(sales_row.iloc[0]["Actual"])
            if auto_l_bud <= 0:
                auto_l_bud = float(sales_row.iloc[0]["Budget"])
        cost_row = is_laundry_df[is_laundry_df["Description"].str.lower().str.contains("total cost|total laundry", na=False)]
        if not cost_row.empty:
            if auto_l_cost <= 0:
                auto_l_cost = float(cost_row.iloc[0]["Actual"])
            if float(cost_row.iloc[0]["Budget"]) > 0:
                auto_l_cost_bud = float(cost_row.iloc[0]["Budget"])

    comp_saved = saved.get("comparatives", {})

    # ------------------------------------------------------------------
    # TAB 2: Comparatives & Laundry Overrides
    # ------------------------------------------------------------------
    with tab_comp:
        st.markdown("#### Pengaturan Cover, Occupancy & Komparasi (Slide 1, 5, 6, 8, 9)")
        with st.form(key=f"br_comp_form_{cur_key}"):
            hotel_name = st.text_input("Nama Hotel (Slide 1 Cover)", value=comp_saved.get("hotel_name", "Hotel Santika Depok"))

            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown(f"**Bulan Laporan: {cur_choice}**")
                cur_occ_pct = st.number_input(
                    "Occupancy % (Current)", min_value=0.0, max_value=100.0, step=0.01,
                    value=_prefer_nonzero(comp_saved.get("cur_occ_pct"), auto_cur_occ),
                )
                cur_occ_rooms = st.number_input(
                    "Occupied Rooms (Current)", min_value=0, step=1,
                    value=int(_prefer_nonzero(comp_saved.get("cur_occ_rooms"), auto_cur_rooms)),
                )
            with col_b:
                st.markdown(f"**Bulan Pembanding: {prev_label}**")
                prev_occ_pct = st.number_input(
                    "Occupancy % (Previous)", min_value=0.0, max_value=100.0, step=0.01,
                    value=_prefer_nonzero(comp_saved.get("prev_occ_pct"), auto_prev_occ),
                )
                prev_occ_rooms = st.number_input(
                    "Occupied Rooms (Previous)", min_value=0, step=1,
                    value=int(_prefer_nonzero(comp_saved.get("prev_occ_rooms"), auto_prev_rooms)),
                )
                prev_ra_avg = st.number_input(
                    "Avg RA Productivity Bulan Lalu (ROOM/DAY/RA)", min_value=0.0, step=0.1,
                    value=_prefer_nonzero(comp_saved.get("prev_ra_avg"), auto_prev_ra_avg),
                )

            st.divider()
            st.markdown("**Guest Laundry Summary (Slide 9)**")
            g1, g2, g3 = st.columns(3)
            with g1:
                l_cur_rev = st.number_input("Revenue Bulan Ini (Rp)", min_value=0.0, step=10000.0, value=_prefer_nonzero(comp_saved.get("laundry_cur_rev"), auto_l_rev))
                l_cur_bud = st.number_input("Budget Bulan Ini (Rp)", min_value=0.0, step=10000.0, value=_prefer_nonzero(comp_saved.get("laundry_cur_bud"), auto_l_bud))
            with g2:
                l_cur_cost = st.number_input("Cost Laundry Bulan Ini (Rp)", min_value=0.0, step=10000.0, value=_prefer_nonzero(comp_saved.get("laundry_cur_cost"), auto_l_cost))
                l_prev_rev = st.number_input("Revenue Bulan Lalu (Rp)", min_value=0.0, step=10000.0, value=_prefer_nonzero(comp_saved.get("laundry_last_month_rev"), auto_l_prev_rev))
            with g3:
                l_ly_rev = st.number_input(
                    "Revenue Tahun Lalu / Last Year (Rp)", min_value=0.0, step=10000.0,
                    value=float(comp_saved.get("laundry_last_year_rev", 0.0)),
                    help="Dipakai untuk Variance Last Year di Slide 9.",
                )

            default_insight = comp_saved.get("laundry_insight", "")
            if not default_insight and l_cur_rev > 0 and l_cur_bud > 0:
                vb_pct = (l_cur_rev - l_cur_bud) / l_cur_bud * 100.0
                vlm_pct = ((l_cur_rev - l_prev_rev) / l_prev_rev * 100.0) if l_prev_rev > 0 else 0.0
                bud_dir = "above" if vb_pct >= 0 else "below"
                lm_dir = "rose" if vlm_pct >= 0 else "declined"
                default_insight = (
                    f"{cur_choice} laundry revenue was {abs(vb_pct):.2f}% {bud_dir} budget "
                    f"and {lm_dir} {abs(vlm_pct):.2f}% vs last month."
                )

            l_insight = st.text_area("Kalimat Insight Guest Laundry (Slide 9)", value=default_insight, height=80)

            if st.form_submit_button("💾 Simpan Komparasi & Laundry", type="primary"):
                comp_payload = {
                    "hotel_name": hotel_name.strip() or "Hotel Santika Depok",
                    "cur_occ_pct": float(cur_occ_pct),
                    "cur_occ_rooms": int(cur_occ_rooms),
                    "prev_occ_pct": float(prev_occ_pct),
                    "prev_occ_rooms": int(prev_occ_rooms),
                    "prev_ra_avg": float(prev_ra_avg),
                    "laundry_cur_rev": float(l_cur_rev),
                    "laundry_cur_bud": float(l_cur_bud),
                    "laundry_cur_cost": float(l_cur_cost),
                    "laundry_last_month_rev": float(l_prev_rev),
                    "laundry_last_year_rev": float(l_ly_rev),
                    "laundry_insight": l_insight.strip(),
                }
                save_business_review_section(cur_key, "comparatives", comp_payload)
                saved["comparatives"] = comp_payload
                comp_saved = comp_payload
                st.success("Data komparasi & Guest Laundry berhasil disimpan.")

    # ------------------------------------------------------------------
    # TAB 3: Inventory Linen (Slide 11)
    # ------------------------------------------------------------------
    with tab_linen:
        st.markdown("#### Inventory Linen (Slide 11 — Input Manual)")
        st.caption(
            "Masukkan angka hitungan fisik per lokasi (Rooms, Pantry, Linen Kotor, Store, Spoting, OO, dll). "
            "Kolom Ideal Par, Stock On Hand, Variance, Need To Order, Remarks, dan Asumsi Cost dihitung otomatis."
        )
        col_copy, _ = st.columns([1, 3])
        with col_copy:
            if st.button("📋 Salin Inventory dari Bulan Lalu", key=f"copy_linen_{cur_key}"):
                prev_sections = load_all_business_review_sections(prev_key)
                if prev_sections.get("inventory_linen"):
                    save_business_review_section(cur_key, "inventory_linen", prev_sections["inventory_linen"])
                    saved["inventory_linen"] = prev_sections["inventory_linen"]
                    st.success(f"Berhasil menyalin data Inventory Linen dari {prev_label}.")
                    st.rerun()
                else:
                    st.warning(f"Belum ada data Inventory Linen tersimpan di {prev_label}.")

        linen_raw = pd.DataFrame(saved.get("inventory_linen") or br_exporter.DEFAULT_LINEN_ITEMS)
        edited_linen = st.data_editor(
            linen_raw,
            num_rows="dynamic",
            use_container_width=True,
            key=f"br_linen_editor_{cur_key}",
        )
        calc_linen = br_exporter.recalculate_linen_df(edited_linen)
        with st.expander("Preview Hasil Kalkulasi Inventory Linen", expanded=False):
            st.dataframe(
                calc_linen[["No", "Item Name", "Ideal Par", "Stock On Hand", "Variance", "Par Stock On Hand", "Need To Order", "Remarks", "Asumsi Cost"]],
                use_container_width=True,
                hide_index=True,
            )

        if st.button("💾 Simpan Inventory Linen", type="primary", key=f"save_linen_{cur_key}"):
            records = edited_linen.fillna("").to_dict(orient="records")
            save_business_review_section(cur_key, "inventory_linen", records)
            saved["inventory_linen"] = records
            st.success("Inventory Linen berhasil disimpan ke database lokal.")

    # ------------------------------------------------------------------
    # TAB 4: Public Area Project & Action Plan (Slide 12 & 13)
    # ------------------------------------------------------------------
    with tab_pa:
        st.markdown("#### Public Area Project (Slide 12)")
        pa_raw = pd.DataFrame(saved.get("public_area") or br_exporter.DEFAULT_PA_PROJECTS)
        edited_pa = st.data_editor(
            pa_raw,
            num_rows="dynamic",
            use_container_width=True,
            key=f"br_pa_editor_{cur_key}",
        )

        st.divider()
        st.markdown("#### Realization Housekeeping & Action Plan (Slide 13)")
        c_r, c_a = st.columns(2)
        with c_r:
            st.markdown("**Realization Housekeeping**")
            real_raw = pd.DataFrame(saved.get("realization") or br_exporter.DEFAULT_REALIZATION_ITEMS)
            edited_real = st.data_editor(
                real_raw,
                num_rows="dynamic",
                use_container_width=True,
                key=f"br_real_editor_{cur_key}",
            )
        with c_a:
            st.markdown("**Action Plan Bulan Berikutnya**")
            plan_raw = pd.DataFrame(saved.get("action_plan") or br_exporter.DEFAULT_ACTION_PLAN_ITEMS)
            edited_plan = st.data_editor(
                plan_raw,
                num_rows="dynamic",
                use_container_width=True,
                key=f"br_plan_editor_{cur_key}",
            )

        if st.button("💾 Simpan Public Area & Action Plan", type="primary", key=f"save_pa_ap_{cur_key}"):
            pa_rec = edited_pa.fillna("").to_dict(orient="records")
            real_rec = edited_real.fillna("").to_dict(orient="records")
            plan_rec = edited_plan.fillna("").to_dict(orient="records")
            save_business_review_section(cur_key, "public_area", pa_rec)
            save_business_review_section(cur_key, "realization", real_rec)
            save_business_review_section(cur_key, "action_plan", plan_rec)
            saved["public_area"] = pa_rec
            saved["realization"] = real_rec
            saved["action_plan"] = plan_rec
            st.success("Public Area Project & Action Plan berhasil disimpan.")

    # ------------------------------------------------------------------
    # TAB 5: Preview & Export PPTX
    # ------------------------------------------------------------------
    with tab_export:
        eff_cur_occ = _prefer_nonzero(comp_saved.get("cur_occ_pct"), auto_cur_occ)
        eff_cur_rooms = _prefer_nonzero(comp_saved.get("cur_occ_rooms"), auto_cur_rooms)
        eff_prev_occ = _prefer_nonzero(comp_saved.get("prev_occ_pct"), auto_prev_occ)
        eff_prev_rooms = _prefer_nonzero(comp_saved.get("prev_occ_rooms"), auto_prev_rooms)
        eff_prev_ra = _prefer_nonzero(comp_saved.get("prev_ra_avg"), auto_prev_ra_avg)

        eff_rev = _prefer_nonzero(comp_saved.get("laundry_cur_rev"), auto_l_rev)
        eff_bud = _prefer_nonzero(comp_saved.get("laundry_cur_bud"), auto_l_bud)
        eff_cost = _prefer_nonzero(comp_saved.get("laundry_cur_cost"), auto_l_cost)
        eff_lm = _prefer_nonzero(comp_saved.get("laundry_last_month_rev"), auto_l_prev_rev)
        eff_ly = float(comp_saved.get("laundry_last_year_rev", 0.0) or 0.0)

        cur_sr = _extract_sr_metrics(cur_reconciled, eff_cur_occ, eff_cur_rooms)
        prev_sr = _extract_sr_metrics(prev_reconciled, eff_prev_occ, eff_prev_rooms)
        over_budget_rows = _extract_over_budget_rows(cur_reconciled)
        hk_breakdown = _extract_hk_breakdown_items(cur_is_tables.get("room_division", pd.DataFrame()), cur_reconciled)

        ui_components.render_kpi_row([
            {"label": "OCCUPANCY", "value": f"{eff_cur_occ:.2f}%", "delta": f"{int(eff_cur_rooms):,} rooms", "delta_tone": "neutral"},
            {"label": "GUEST SUPPLIES SR", "value": format_idr(cur_sr["stats"]["total_sr"]), "delta": f"CPOR {format_idr(cur_sr['stats']['cost_per_room'])}", "delta_tone": "neutral"},
            {"label": "AVG RA PRODUCTIVITY", "value": f"{avg_credit_cur:.1f}", "delta": f"Prev {eff_prev_ra:.1f} room/day", "delta_tone": "neutral"},
            {"label": "GUEST LAUNDRY REV", "value": format_idr(eff_rev), "delta": f"YTD {format_idr(gl_ytd.get('REVENUE', 0.0))}", "delta_tone": "neutral"},
        ])

        st.markdown("#### Kesiapan 14 Slide")
        slide_status = [
            {"Slide": 1, "Judul": "Cover (Housekeeping Business Review)", "Status": "Siap"},
            {"Slide": 2, "Judul": "Other Expenses HK (Room Div. P&L)", "Status": "Siap" if not cur_is_tables["room_division"].empty else "Perlu Income Statement"},
            {"Slide": 3, "Judul": "Other Expenses HK (Laundry & Donut)", "Status": "Siap" if hk_breakdown else "Minimal"},
            {"Slide": 4, "Judul": "Over Budget Breakdown", "Status": "Siap" if over_budget_rows else "Kosong / On Track"},
            {"Slide": 5, "Judul": "Guest Supplies MOM Summary", "Status": "Siap" if cur_reconciled is not None else "Perlu Data Bulan Ini"},
            {"Slide": 6, "Judul": "Top 10 Guest Supplies MOM", "Status": "Siap" if cur_sr["top10_gs"] else "Perlu Data SR/Consumption"},
            {"Slide": 7, "Judul": "SR Other Supplies & SR Summary", "Status": "Siap" if cur_reconciled is not None else "Perlu Data Bulan Ini"},
            {"Slide": 8, "Judul": "Room Attendant Productivity", "Status": "Siap" if not ra_df.empty else "Belum Upload Schedule HK"},
            {"Slide": 9, "Judul": "Guest Laundry Summary", "Status": "Siap" if eff_rev > 0 else "Isi di Tab 2 / Upload"},
            {"Slide": 10, "Judul": "Guest Laundry MOM + Chart", "Status": "Siap" if not gl_df.empty else "Belum Upload Guest Laundry"},
            {"Slide": 11, "Judul": "Inventory Linen", "Status": "Tersimpan" if "inventory_linen" in saved else "Default Template (Edit di Tab 3)"},
            {"Slide": 12, "Judul": "Public Area Project", "Status": "Tersimpan" if "public_area" in saved else "Default Template (Edit di Tab 4)"},
            {"Slide": 13, "Judul": "Action Plan", "Status": "Tersimpan" if "action_plan" in saved else "Default Template (Edit di Tab 4)"},
            {"Slide": 14, "Judul": "Thank You (Closing)", "Status": "Siap"},
        ]
        st.dataframe(pd.DataFrame(slide_status), use_container_width=True, hide_index=True)

        # Fallback Laundry Dept P&L table for Slide 3 if Income Statement didn't include a Laundry sheet
        eff_laundry_is_df = cur_is_tables["laundry_dept"]
        if (eff_laundry_is_df is None or eff_laundry_is_df.empty) and eff_rev > 0:
            bud_c = float(auto_l_cost_bud) if auto_l_cost_bud else round(eff_bud * 0.33)
            eff_laundry_is_df = pd.DataFrame([
                {"Description": "Sales & Income Laundry Dept.", "Actual": 0, "Actual_Ratio": 0, "Budget": 0, "Budget_Ratio": 0, "Variance": 0, "Variance_Ratio": 0, "Is_Header": True, "Is_Total": False},
                {"Description": "Guest Laundry", "Actual": eff_rev, "Actual_Ratio": 100.0, "Budget": eff_bud, "Budget_Ratio": 100.0, "Variance": eff_rev - eff_bud, "Variance_Ratio": ((eff_rev - eff_bud) / eff_bud * 100.0) if eff_bud else 0.0, "Is_Header": False, "Is_Total": False},
                {"Description": "Total Cost of Laundry & Valet", "Actual": eff_cost, "Actual_Ratio": (eff_cost / eff_rev * 100.0) if eff_rev else 0.0, "Budget": bud_c, "Budget_Ratio": (bud_c / eff_bud * 100.0) if eff_bud else 33.0, "Variance": eff_cost - bud_c, "Variance_Ratio": ((eff_cost - bud_c) / bud_c * 100.0) if bud_c else 0.0, "Is_Header": False, "Is_Total": True},
                {"Description": "LAUNDRY & VALET PROFIT/LOSS", "Actual": eff_rev - eff_cost, "Actual_Ratio": (100.0 - (eff_cost / eff_rev * 100.0)) if eff_rev else 0.0, "Budget": eff_bud - bud_c, "Budget_Ratio": (100.0 - (bud_c / eff_bud * 100.0)) if eff_bud else 67.0, "Variance": (eff_rev - eff_cost) - (eff_bud - bud_c), "Variance_Ratio": (((eff_rev - eff_cost) - (eff_bud - bud_c)) / (eff_bud - bud_c) * 100.0) if (eff_bud - bud_c) else 0.0, "Is_Header": False, "Is_Total": True},
            ])

        eff_insight = comp_saved.get("laundry_insight", "")
        if not eff_insight and eff_rev > 0 and eff_bud > 0:
            vb_pct = (eff_rev - eff_bud) / eff_bud * 100.0
            vlm_pct = ((eff_rev - eff_lm) / eff_lm * 100.0) if eff_lm > 0 else 0.0
            bud_dir = "above" if vb_pct >= 0 else "below"
            lm_dir = "rose" if vlm_pct >= 0 else "declined"
            eff_insight = f"{cur_choice} laundry revenue was {abs(vb_pct):.2f}% {bud_dir} budget and {lm_dir} {abs(vlm_pct):.2f}% vs last month."

        payload = {
            "hotel_name": comp_saved.get("hotel_name", "Hotel Santika Depok"),
            "cur_month_label": cur_choice,
            "prev_month_label": prev_label,
            "room_division_df": cur_is_tables["room_division"],
            "laundry_is_df": eff_laundry_is_df,
            "hk_breakdown_items": hk_breakdown,
            "over_budget_rows": over_budget_rows,
            "cur_gs_stats": cur_sr["stats"],
            "prev_gs_stats": prev_sr["stats"],
            "cur_top10_gs": cur_sr["top10_gs"],
            "prev_top10_gs": prev_sr["top10_gs"],
            "sr_other_items": cur_sr["other_items"],
            "sr_category_totals": cur_sr["cat_totals"],
            "ra_df": ra_df,
            "avg_credit_cur": avg_credit_cur,
            "avg_credit_prev": eff_prev_ra,
            "laundry_cur_rev": eff_rev,
            "laundry_cur_bud": eff_bud,
            "laundry_cur_cost": eff_cost,
            "laundry_cur_cost_bud": auto_l_cost_bud,
            "laundry_last_month_rev": eff_lm,
            "laundry_last_year_rev": eff_ly,
            "laundry_insight": eff_insight,
            "laundry_mom_df": gl_df,
            "laundry_ytd": gl_ytd,
            "linen_df": edited_linen,
            "pa_df": edited_pa,
            "realization_df": edited_real,
            "action_plan_df": edited_plan,
        }

        pptx_bytes = br_exporter.generate_business_review_pptx(payload)
        out_filename = safe_filename(f"BR {_short_yy_from_label(cur_choice)} - HK.pptx", "Business_Review.pptx")
        st.download_button(
            label=f"📥 Download {out_filename}",
            data=pptx_bytes,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary",
        )
