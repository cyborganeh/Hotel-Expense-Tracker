"""Monthly Expense Tracker view."""
import os
import re
import tempfile

import numpy as np
import pandas as pd
import streamlit as st

import parser
import matcher
import exporter
import ui_components
import room_cost
from data.calculator import (
    calculate_per_room_metrics,
    calculate_per_room_trend,
    calculate_cpor,
    detect_usage_spikes,
)
from ui.formatting import format_idr, format_pct, show_validation_banner
from data.months import (
    get_default_data_dir,
    discover_month_folders,
    cached_reconcile_month,
    combine_month_datasets,
    month_key_from_label,
    sorted_month_folders,
)
from ui.security import (
    sanitize_html,
    sanitize_excel_value,
    safe_filename,
    validate_upload_size,
    safe_extract_zip,
    validate_data_dir,
    SecurityError,
    MAX_ZIP_UPLOAD_SIZE,
)


def _get_month_folders():
    """Return discovered month folders and a flag for local folder existence."""
    base_dir = st.session_state.get("selected_data_dir", get_default_data_dir())
    has_local = os.path.exists(base_dir)
    folders = discover_month_folders(base_dir)
    return base_dir, has_local, folders


def _sidebar_data_dir(base_dir: str, has_local: bool, folders: dict) -> tuple:
    """Render data folder input and update discovered folders."""
    with st.sidebar.expander("📁 Data Folder", expanded=False):
        st.sidebar.markdown("### 📁 Data Folder")
        user_data_dir = st.sidebar.text_input(
            "Folder with month data",
            value=base_dir,
            help="Set the parent folder containing month folders such as 8.AGUSTUS/ and 7.JULY/."
        )
        if user_data_dir:
            data_dir_error = validate_data_dir(user_data_dir)
            if data_dir_error:
                st.sidebar.error(data_dir_error)
            else:
                st.session_state.selected_data_dir = user_data_dir
                base_dir = user_data_dir
                folders = discover_month_folders(base_dir)
                has_local = os.path.exists(base_dir)

        if not has_local:
            st.sidebar.warning(f"No local data folder found at: {base_dir}")
            st.sidebar.caption("Set a valid folder with 8.AGUSTUS/ and 7.JULY/.")
    return base_dir, has_local, folders


@st.cache_data(show_spinner=False)
def _cached_separated_excel(reconciled_data: dict, selected_month_name: str) -> bytes:
    """Cache separated Excel generation across Streamlit reruns for identical datasets."""
    return exporter.create_separated_excel(reconciled_data, selected_month_name)


def _default_month_selection(folders: dict) -> list[str]:
    """Default to the latest chronological month that has a DTB file."""
    ordered = sorted_month_folders(folders)
    if not ordered:
        return []
    for label, path, _ in reversed(ordered):
        if parser.find_month_files(path).get("dtb"):
            return [label]
    return [ordered[-1][0]]


def _load_selected_months(folders: dict) -> tuple:
    """Load data from selected local month folders."""
    ordered_labels = [lbl for lbl, _, _ in sorted_month_folders(folders)] or list(folders.keys())
    selected_months = st.sidebar.multiselect(
        "Choose Month(s) to Load",
        options=ordered_labels,
        default=_default_month_selection(folders),
    )
    if not selected_months:
        st.sidebar.warning(
            "No month folder selected. Pick at least one, or switch "
            "Data Source to Upload Custom Excel Files."
        )
        return None, ""

    month_data_dict = {}
    validation_messages = []
    for m_choice in selected_months:
        m_dir = folders[m_choice]
        m_label = parser.infer_month_label(m_choice)
        if not os.path.exists(m_dir):
            validation_messages.append(f"Folder not found for {m_label}: {m_dir}")
            continue
        files = parser.find_month_files(m_dir)
        if not files['dtb']:
            validation_messages.append(f"Detail Trial Balance not found for {m_label}; skipped.")
            continue
        with st.spinner(f"Parsing {m_label}..."):
            dtb_path = files['dtb']
            is_path = files['is_mtd']
            cons_path = files['consumption']
            cached_data = cached_reconcile_month(dtb_path, is_path, cons_path, m_label)
            month_data_dict[m_label] = cached_data
    if validation_messages:
        show_validation_banner(validation_messages)
    if month_data_dict:
        return combine_month_datasets(month_data_dict)
    st.sidebar.warning("No valid month data could be loaded from the selected folders.")
    return None, ""


def _load_uploaded_files() -> tuple:
    """Load data from uploaded Excel files (single or multiple months)."""
    if "uploaded_months" not in st.session_state:
        st.session_state.uploaded_months = {}
    if "upload_counter" not in st.session_state:
        st.session_state.upload_counter = 0

    # Display currently loaded months with delete buttons
    if st.session_state.uploaded_months:
        st.sidebar.markdown("### 📁 Loaded Month Datasets")
        for m_key in list(st.session_state.uploaded_months.keys()):
            c1, c2 = st.sidebar.columns([4, 1])
            c1.write(f"• **{m_key}**")
            if c2.button("❌", key=f"del_{m_key}"):
                del st.session_state.uploaded_months[m_key]
                st.rerun()
        if st.sidebar.button("🗑️ Clear All Loaded Months", type="secondary", width="stretch"):
            st.session_state.uploaded_months = {}
            st.rerun()
        st.sidebar.divider()

    st.sidebar.markdown("### ➕ Add Month Files")
    st.sidebar.caption("Start with the DTB. The other two files are optional and only refine the reconciliation.")

    dtb_file = st.sidebar.file_uploader(
        "1. Detail Trial Balance (DTB) — required",
        type=["xlsx"],
        key=f"dtb_{st.session_state.upload_counter}",
        help="Required. Lists every expense line for the month; the base for reconciliation.",
    )
    is_file = st.sidebar.file_uploader(
        "2. Income Statement Dept (MTD) — optional",
        type=["xlsx"],
        key=f"is_{st.session_state.upload_counter}",
        help="Optional. MTD = month-to-date totals per department; cross-checks the DTB.",
    )
    cons_file = st.sidebar.file_uploader(
        "3. Consumption Report — optional",
        type=["xlsx"],
        key=f"cons_{st.session_state.upload_counter}",
        help="Optional. Adds usage quantities for guest and cleaning supplies.",
    )

    default_month_label = f"Month {len(st.session_state.uploaded_months) + 1}"
    selected_month_label = st.sidebar.text_input("Month Label (e.g. July 2026, Agustus 2026)", default_month_label)

    if st.sidebar.button("➕ Add This Month to Dashboard", type="primary", width="stretch"):
        validation_messages = []
        for uploaded in [dtb_file, is_file, cons_file]:
            if uploaded:
                try:
                    validate_upload_size(uploaded)
                except SecurityError as exc:
                    validation_messages.append(str(exc))
        if not dtb_file:
            validation_messages.append(
                "Detail Trial Balance (DTB) is required — upload it first; "
                "the Income Statement and Consumption Report are optional."
            )
        if selected_month_label in st.session_state.uploaded_months:
            validation_messages.append(f"Month label '{selected_month_label}' already exists — rename it to add another month.")

        for uploaded_file in [dtb_file, is_file, cons_file]:
            if uploaded_file and (".." in uploaded_file.name or "/" in uploaded_file.name or "\\" in uploaded_file.name):
                validation_messages.append(f"Invalid filename detected: {uploaded_file.name}. Filenames cannot contain path separators or '..'.")

        if validation_messages:
            show_validation_banner(validation_messages, level="error")
        else:
            with st.spinner(f"Processing {selected_month_label}..."):
                dtb_path = is_path = cons_path = None
                try:
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as f_dtb:
                        f_dtb.write(dtb_file.read())
                        dtb_path = f_dtb.name

                    is_path = None
                    if is_file:
                        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as f_is:
                            f_is.write(is_file.read())
                            is_path = f_is.name

                    cons_path = None
                    if cons_file:
                        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as f_cons:
                            f_cons.write(cons_file.read())
                            cons_path = f_cons.name

                    dtb_df = parser.parse_detail_trial_balance(dtb_path)
                    is_df = parser.parse_income_statement(is_path) if is_path else pd.DataFrame()
                    cons_df = parser.parse_consumption_report(cons_path) if cons_path else pd.DataFrame()
                    parsed_m_data = matcher.reconcile_monthly_expenses(dtb_df, is_df, cons_df)

                    st.session_state.uploaded_months[selected_month_label] = parsed_m_data
                    st.session_state.upload_counter += 1

                    st.toast(f"Added {selected_month_label} successfully!")
                    st.rerun()
                finally:
                    for p in (dtb_path, is_path, cons_path):
                        if p and os.path.exists(p):
                            try:
                                os.unlink(p)
                            except Exception:
                                pass

    if st.session_state.uploaded_months:
        return combine_month_datasets(st.session_state.uploaded_months)
    return None, ""


def _iter_dirs_deepest_first(root: str) -> list:
    """Return every directory under root, deepest first.

    Deepest-first means a real month folder wins over a wrapper folder that
    merely contains it.
    """
    dirs = [root]
    for current, subdirs, _ in os.walk(root):
        dirs.extend(os.path.join(current, sub) for sub in subdirs)
    dirs.sort(key=lambda path: path.count(os.sep), reverse=True)
    return dirs

def _load_zip_months() -> tuple:
    """Load data from one or more ZIP archives of month folders."""
    zip_files = st.sidebar.file_uploader(
        "Upload ZIP of month folders",
        type=["zip"],
        accept_multiple_files=True,
        help=(
            f"Max {MAX_ZIP_UPLOAD_SIZE // (1024 * 1024)} MB per ZIP. Upload one ZIP per month, "
            "or a single ZIP holding several month folders."
        ),
    )
    if not zip_files:
        return None, ""

    with tempfile.TemporaryDirectory() as tmpdir:
        month_data = {}
        seen_dtb = set()
        for idx, zip_file in enumerate(zip_files):
            # Each archive gets its own subdir so same-named month folders cannot collide.
            archive_dir = os.path.join(tmpdir, f"archive_{idx}")
            os.makedirs(archive_dir, exist_ok=True)
            try:
                validate_upload_size(zip_file, max_size=MAX_ZIP_UPLOAD_SIZE)
                safe_extract_zip(zip_file, archive_dir)
            except SecurityError as exc:
                st.error(f"{zip_file.name}: {exc}")
                continue
            except Exception as exc:  # corrupt or non-ZIP payload
                st.error(f"{zip_file.name}: could not read ZIP ({exc}).")
                continue

            archive_months = 0
            for month_dir in _iter_dirs_deepest_first(archive_dir):
                files = parser.find_month_files(month_dir)
                dtb_path = files['dtb']
                if not dtb_path:
                    continue
                real_dtb = os.path.realpath(dtb_path)
                if real_dtb in seen_dtb:
                    continue
                raw_label = os.path.basename(month_dir) or zip_file.name
                month_label = parser.infer_month_label(raw_label, default=raw_label)
                if month_label in month_data:
                    st.warning(f"Duplicate month '{month_label}' in {zip_file.name}, skipping.")
                    continue
                seen_dtb.add(real_dtb)
                with st.spinner(f"Processing {month_label}..."):
                    dtb_df = parser.parse_detail_trial_balance(dtb_path)
                    is_df = parser.parse_income_statement(files['is_mtd']) if files['is_mtd'] else pd.DataFrame()
                    cons_df = parser.parse_consumption_report(files['consumption']) if files['consumption'] else pd.DataFrame()
                    month_data[month_label] = matcher.reconcile_monthly_expenses(dtb_df, is_df, cons_df)
                archive_months += 1

            if not archive_months:
                st.warning(
                    f"{zip_file.name}: no Detail Trial Balance found. "
                    "Put each month's .xlsx files in its own folder inside the ZIP."
                )

        if month_data:
            st.sidebar.caption(f"Loaded {len(month_data)} month(s): {', '.join(month_data)}")
            return combine_month_datasets(month_data)
    return None, ""


def _render_summary(metrics, cat_df, top_items):
    """Render the 'what matters this month' landing summary."""
    budget_pct = (metrics['total_spent'] / metrics['total_budget'] * 100) if metrics['total_budget'] > 0 else 0
    ui_components.render_kpi_row([
        {'label': 'TOTAL SPENT', 'value': format_idr(metrics['total_spent']), 'delta': None, 'show_arrow': False},
        {'label': 'TOTAL BUDGET', 'value': format_idr(metrics['total_budget']), 'delta': None, 'show_arrow': False},
        {'label': 'NET VARIANCE', 'value': format_idr(metrics['variance_idr']),
         'delta': f"{metrics['variance_pct']:+.1f}% vs budget",
         'delta_tone': 'pos' if metrics['variance_idr'] <= 0 else 'neg', 'show_arrow': False},
        {'label': 'BUDGET UTILIZATION', 'value': f"{budget_pct:.1f}%",
         'delta': 'share of budget consumed', 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'RECONCILED TRANSACTIONS', 'value': f"{metrics['transaction_count']:,}",
         'delta': 'ledger entries classified', 'delta_tone': 'neutral', 'show_arrow': False},
    ])

    st.markdown("#### ⚠️ Over-Budget Categories")
    if cat_df is None or cat_df.empty:
        ui_components.render_empty_state("No category data available.")
        return
    over_bgt = cat_df[cat_df['Status'] == 'Over Budget']
    if over_bgt.empty:
        st.success("✅ Tidak ada kategori yang melebihi anggaran bulan ini.")
    else:
        st.warning(f"⚠️ {len(over_bgt)} kategori melebihi anggaran. Fokus di sini dulu.")
        for _, row in over_bgt.head(5).iterrows():
            st.error(
                f"**{row['Category']}** — Actual {format_idr(row['Actual'])} vs "
                f"Budget {format_idr(row['Budget'])} → **Over {format_idr(row['Variance_IDR'])} "
                f"(+{row['Variance_Pct']:.1f}%)**"
            )

    st.markdown("#### 🏆 Top 5 Cost Drivers")
    if top_items is not None and not top_items.empty:
        top5 = top_items.head(5)[['Item_Name', 'Category', 'Total_Amount']].copy()
        top5['Total_Amount'] = top5['Total_Amount'].apply(format_idr)
        st.dataframe(top5, width="stretch", hide_index=True)
    else:
        ui_components.render_empty_state("No cost-driver data available.")


def _render_executive_dashboard(cat_df, top_items):
    """Render Executive Dashboard tab."""
    if cat_df is None or cat_df.empty:
        ui_components.render_empty_state(
            "No reconciled category data is available yet.",
            "Upload or select valid month files to populate the dashboard.",
        )
        if top_items is not None and not top_items.empty:
            st.subheader("Top Cost Drivers")
            top_10 = top_items.head(10).sort_values(by="Total_Amount", ascending=True)
            fig_cost = ui_components.themed_bar(
                top_10,
                x="Total_Amount",
                y="Item_Name",
                color="Category",
                orientation="h",
                labels={"Total_Amount": "Amount (IDR)", "Item_Name": "Expense Item / Vendor"},
                height=400,
                value_tickformat=',',
            )
            st.plotly_chart(fig_cost, width="stretch")
        return

    col_left, col_right = st.columns([1, 1])

    with col_left:
        st.subheader("Spend by Category")
        fig_pie = ui_components.themed_share_bar(cat_df, values="Actual", names="Category")
        st.plotly_chart(fig_pie, width="stretch")

    with col_right:
        st.subheader("Budget vs. Actual · Top 8")
        top_cats = cat_df.head(8).sort_values(by="Actual", ascending=True)
        fig_bar = ui_components.themed_comparison_bar(
            top_cats['Category'].tolist(),
            [
                {'name': 'Budget', 'values': top_cats['Budget'].tolist()},
                {'name': 'Actual', 'values': top_cats['Actual'].tolist()},
            ],
            orientation='h',
            height=360,
            legend_horizontal=True,
        )
        st.plotly_chart(fig_bar, width="stretch")

    st.divider()

    st.subheader("Top 10 Largest Cost Drivers Across Hotel")
    if top_items is not None and not top_items.empty:
        top_10 = top_items.head(10).sort_values(by="Total_Amount", ascending=True)
        fig_cost = ui_components.themed_bar(
            top_10,
            x="Total_Amount",
            y="Item_Name",
            color="Category",
            orientation="h",
            labels={"Total_Amount": "Amount (IDR)", "Item_Name": "Expense Item / Vendor"},
            height=400,
            value_tickformat=',',
        )
        st.plotly_chart(fig_cost, width="stretch")
    else:
        ui_components.render_empty_state(
            "No cost-driver data is available for the selected period."
        )


def _render_item_consumption(trx_df, item_df):
    """Render Item Consumption & Repeated Orders tab."""
    st.subheader("📦 Item Consumption & Repeated Orders Summary")
    st.markdown(
        "Track monthly cumulative quantities, average unit prices, and total spend per item "
        "across recurring orders (e.g. **Cleo 330ml mineral water**, **Toilet Tissue**, **Slippers**, **Soap**, **Garbage Bags**)."
    )

    c_filter_col1, c_filter_col2 = st.columns([2, 3])

    available_cats = sorted(item_df['Category'].unique().tolist()) if not item_df.empty else []
    cat_choices = ["All Supplies Categories", "All Categories"] + available_cats
    seen = set()
    cat_choices = [x for x in cat_choices if not (x in seen or seen.add(x))]

    with c_filter_col1:
        sel_item_cat = st.selectbox("Select Expense Category", cat_choices)
    with c_filter_col2:
        item_search = st.text_input("🔍 Search Item Name (e.g. Cleo, Tissue, Slipper, Soap)", "")

    filtered_items = item_df.copy() if not item_df.empty else pd.DataFrame()
    if not filtered_items.empty:
        if sel_item_cat == "All Supplies Categories":
            filtered_items = filtered_items[filtered_items['Category'].isin([
                'Guest Supplies', 'Paper Supplies', 'Cleaning Supplies', 'Printing & Stationery,Photo Copy, Postage & Stamp'
            ])]
        elif sel_item_cat != "All Categories":
            filtered_items = filtered_items[filtered_items['Category'] == sel_item_cat]

        if item_search:
            filtered_items = filtered_items[filtered_items['Item_Name'].str.lower().str.contains(re.escape(item_search.lower()), na=False)]

    if not filtered_items.empty:
        total_items_spend = filtered_items['Total_Amount'].sum()
        total_items_qty = filtered_items['Total_Qty'].sum()
        total_orders_count = filtered_items['Order_Count'].sum()
        unique_items_cnt = len(filtered_items)

        ui_components.render_kpi_row([
            {'label': 'TOTAL SPEND', 'value': format_idr(total_items_spend), 'delta': None, 'show_arrow': False},
            {'label': 'TOTAL UNITS / QUANTITIES', 'value': f"{total_items_qty:,.0f} units", 'delta': None, 'show_arrow': False},
            {'label': 'TOTAL REPEATED ORDERS', 'value': str(total_orders_count), 'delta': 'deliveries', 'delta_tone': 'neutral', 'show_arrow': True},
            {'label': 'UNIQUE ITEMS TRACKED', 'value': str(unique_items_cnt), 'delta': 'items', 'delta_tone': 'neutral', 'show_arrow': True},
        ])

        st.markdown("#### Item Totals Table (Quantities & Total Cost)")
        display_item_df = filtered_items[[
            'Category', 'Item_Name', 'Total_Qty', 'Unit',
            'Avg_Unit_Price', 'Total_Amount', 'Pct_Of_Category', 'Order_Count', 'First_Date', 'Last_Date'
        ]].copy()

        display_item_df['Total_Quantity'] = display_item_df.apply(
            lambda r: f"{r['Total_Qty']:,.0f} {r['Unit']}".strip(), axis=1
        )
        display_item_df['Avg_Unit_Price'] = display_item_df['Avg_Unit_Price'].apply(format_idr)
        display_item_df['Total_Amount'] = display_item_df['Total_Amount'].apply(format_idr)
        display_item_df['Pct_Of_Category'] = display_item_df['Pct_Of_Category'].apply(format_pct)
        display_item_df['Delivery_Period'] = display_item_df.apply(
            lambda r: f"{r['First_Date']} ~ {r['Last_Date']}" if r['First_Date'] != r['Last_Date'] else str(r['First_Date']),
            axis=1
        )

        table_view = display_item_df[[
            'Category', 'Item_Name', 'Total_Quantity', 'Avg_Unit_Price',
            'Total_Amount', 'Pct_Of_Category', 'Order_Count', 'Delivery_Period'
        ]]

        st.dataframe(
            table_view,
            width="stretch",
            height=380,
            column_config={
                "Category": st.column_config.TextColumn("Category", width="medium"),
                "Item_Name": st.column_config.TextColumn("Item / Product Name", width="large"),
                "Total_Quantity": st.column_config.TextColumn("Total Quantity", width="medium"),
                "Avg_Unit_Price": st.column_config.TextColumn("Avg Unit Price", width="small"),
                "Total_Amount": st.column_config.TextColumn("Total Spend (IDR)", width="medium"),
                "Pct_Of_Category": st.column_config.TextColumn("% of Category", width="small"),
                "Order_Count": st.column_config.NumberColumn("Orders", width="small"),
                "Delivery_Period": st.column_config.TextColumn("Delivery Period", width="medium"),
            }
        )

        st.divider()

        st.markdown("#### 🔬 Item Inspector: Delivery & Order History")
        item_options = filtered_items['Item_Name'].unique().tolist()
        default_idx = next((i for i, name in enumerate(item_options) if "cleo" in name.lower()), 0)
        selected_item_name = st.selectbox(
            "Select an item to view its complete delivery timeline and voucher log:",
            item_options,
            index=default_idx
        )

        item_trxs = trx_df[trx_df['Item_Name'] == selected_item_name].sort_values(by='Date')

        if not item_trxs.empty:
            item_tot_qty = item_trxs['Qty'].sum()
            item_unit = item_trxs['Unit'].iloc[0] or 'units'
            item_tot_cost = item_trxs['Amount'].sum()
            item_avg_cost = item_trxs['Unit_Price'].mean()

            ui_components.render_kpi_row([
                {'label': f'TOTAL {selected_item_name.upper()}', 'value': f"{item_tot_qty:,.0f} {item_unit}", 'delta': None, 'show_arrow': False},
                {'label': 'TOTAL MONTH SPEND', 'value': format_idr(item_tot_cost), 'delta': None, 'show_arrow': False},
                {'label': 'AVG UNIT PRICE', 'value': format_idr(item_avg_cost), 'delta': None, 'show_arrow': False},
                {'label': 'TOTAL DELIVERIES / VOUCHERS', 'value': str(len(item_trxs)), 'delta': 'times', 'delta_tone': 'neutral', 'show_arrow': True},
            ])

            fig_timeline = ui_components.themed_bar(
                item_trxs,
                x='Date',
                y='Qty',
                hover_data=['Amount', 'Voucher_Ref', 'Unit_Price'],
                title=f"Delivery Timeline for {selected_item_name} ({item_unit})",
                labels={'Qty': f"Quantity Delivered ({item_unit})", 'Date': "Order / Issuing Date"},
                height=280,
                margin_top=35,
            )
            st.plotly_chart(fig_timeline, width="stretch")

            st.markdown(f"**Individual Order Vouchers for {selected_item_name}:**")
            voucher_view = item_trxs[['Date', 'Voucher_Ref', 'Qty', 'Unit', 'Unit_Price', 'Amount', 'JRNL', 'Raw_Description']].copy()
            voucher_view['Unit_Price'] = voucher_view['Unit_Price'].apply(format_idr)
            voucher_view['Amount'] = voucher_view['Amount'].apply(format_idr)
            st.dataframe(voucher_view, width="stretch")

        item_csv = filtered_items.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Download Item Totals Summary (CSV)",
            data=item_csv,
            file_name=f"Item_Totals_{sel_item_cat.replace(' ', '_')}.csv",
            mime="text/csv"
        )
    else:
        ui_components.render_empty_state("No items match the selected criteria.")


def _render_transaction_drilldown(trx_df):
    """Render Transaction Drilldown tab."""
    st.subheader("Detailed Spending Explorer")
    st.markdown("Inspect every individual transaction, vendor voucher, item quantity, and line amount.")

    fcol1, fcol2, fcol3 = st.columns([2, 2, 2])
    with fcol1:
        all_cats = ["All Categories"] + sorted(trx_df['Category'].unique().tolist())
        selected_cat = st.selectbox("Filter by Category", all_cats)
    with fcol2:
        search_query = st.text_input("🔍 Search Item / Vendor / Voucher", "")
    with fcol3:
        sort_by = st.selectbox("Sort By", ["Amount (High to Low)", "Amount (Low to High)", "Date (Latest)", "Item Name"])

    filtered_df = trx_df.copy()
    if selected_cat != "All Categories":
        filtered_df = filtered_df[filtered_df['Category'] == selected_cat]

    if search_query:
        q = re.escape(search_query.lower())
        filtered_df = filtered_df[
            filtered_df['Item_Name'].str.lower().str.contains(q, na=False) |
            filtered_df['Partner_Vendor'].str.lower().str.contains(q, na=False) |
            filtered_df['Voucher_Ref'].str.lower().str.contains(q, na=False) |
            filtered_df['Raw_Description'].str.lower().str.contains(q, na=False)
        ]

    if sort_by == "Amount (High to Low)":
        filtered_df = filtered_df.sort_values(by="Amount", ascending=False)
    elif sort_by == "Amount (Low to High)":
        filtered_df = filtered_df.sort_values(by="Amount", ascending=True)
    elif sort_by == "Date (Latest)":
        filtered_df = filtered_df.sort_values(by="Date", ascending=False)
    elif sort_by == "Item Name":
        filtered_df = filtered_df.sort_values(by="Item_Name", ascending=True)

    st.caption(f"Showing {len(filtered_df)} transactions totaling **{format_idr(filtered_df['Amount'].sum())}**")

    display_df = filtered_df[[
        'Date', 'Category', 'Item_Name', 'Partner_Vendor',
        'Qty', 'Unit', 'Unit_Price', 'Amount', 'Voucher_Ref', 'JRNL'
    ]].copy()
    display_df['Unit_Price'] = display_df['Unit_Price'].apply(lambda v: f"Rp {v:,.0f}")
    display_df['Amount'] = display_df['Amount'].apply(lambda v: f"Rp {v:,.0f}")

    st.dataframe(
        display_df,
        width="stretch",
        height=480,
        column_config={
            "Date": st.column_config.TextColumn("Date", width="small"),
            "Category": st.column_config.TextColumn("Category", width="medium"),
            "Item_Name": st.column_config.TextColumn("Item / Service Description", width="large"),
            "Partner_Vendor": st.column_config.TextColumn("Vendor / Partner", width="medium"),
            "Qty": st.column_config.NumberColumn("Qty", format="%.0f"),
            "Unit": st.column_config.TextColumn("Unit", width="small"),
            "Unit_Price": st.column_config.TextColumn("Unit Price", width="small"),
            "Amount": st.column_config.TextColumn("Total Amount", width="medium"),
            "Voucher_Ref": st.column_config.TextColumn("Ref / Voucher", width="medium"),
        }
    )

    csv_slice = filtered_df.to_csv(index=False).encode('utf-8')
    st.download_button(
        label="Download Filtered Results (CSV)",
        data=csv_slice,
        file_name=f"Filtered_Expenses_{selected_cat.replace(' ', '_')}.csv",
        mime="text/csv"
    )


def _render_budget_variance(cat_df):
    """Render Budget vs Actual Variance tab."""
    st.subheader("Budget vs. Actual Variance Analysis")
    st.markdown("Identify budget overruns and operational savings at a glance.")

    if cat_df is None or cat_df.empty:
        ui_components.render_empty_state("No category variance data is available for this period.")
        return

    over_bgt = cat_df[cat_df['Status'] == 'Over Budget']
    if not over_bgt.empty:
        st.warning(f"⚠️ **Attention:** {len(over_bgt)} categories exceeded their budget allocation this month!")
        cols = st.columns(min(len(over_bgt), 3))
        for i, (_, row) in enumerate(over_bgt.iterrows()):
            with cols[i % len(cols)]:
                st.error(f"**{row['Category']}**\n\nActual: {format_idr(row['Actual'])}\n\nBudget: {format_idr(row['Budget'])}\n\n**Over by {format_idr(row['Variance_IDR'])} (+{row['Variance_Pct']:.1f}%)**")

    var_display = cat_df[[
        'Category', 'Group', 'Budget', 'Actual', 'Variance_IDR', 'Variance_Pct', 'Status', 'Top_Item', 'Transaction_Count'
    ]].copy()

    var_display['Budget'] = var_display['Budget'].apply(format_idr)
    var_display['Actual'] = var_display['Actual'].apply(format_idr)
    var_display['Variance_IDR'] = var_display['Variance_IDR'].apply(format_idr)
    var_display['Variance_Pct'] = var_display['Variance_Pct'].apply(format_pct)

    st.dataframe(
        var_display,
        width="stretch",
        height=450,
        column_config={
            "Category": st.column_config.TextColumn("Expense Category", width="large"),
            "Group": st.column_config.TextColumn("Group", width="small"),
            "Budget": st.column_config.TextColumn("Budget (IDR)"),
            "Actual": st.column_config.TextColumn("Actual (IDR)"),
            "Variance_IDR": st.column_config.TextColumn("Variance (IDR)"),
            "Variance_Pct": st.column_config.TextColumn("Variance (%)"),
            "Status": st.column_config.TextColumn("Status", width="small"),
            "Top_Item": st.column_config.TextColumn("Top Cost Item", width="large"),
            "Transaction_Count": st.column_config.NumberColumn("Txns", width="small"),
        }
    )


def _render_mom_comparison(folders: dict, selected_month_name: str, reconciled_data: dict):
    """Render Month-over-Month Comparison tab.

    Compares the selected month (or, when nothing is selected, the latest
    chronological month) against the immediately preceding month — never an
    arbitrary pair further back in time.
    """
    st.subheader("Month-over-Month Spending Comparison")
    sorted_months = sorted_month_folders(folders)  # (label, path, key) chronological

    mom_current_label = mom_current_dir = None
    mom_previous_label = mom_previous_dir = None
    mom_current_name = mom_previous_name = None

    if len(sorted_months) >= 2:
        labels = [label for label, _, _ in sorted_months]
        sel_idx = next((i for i, label in enumerate(labels) if label == selected_month_name), -1)
        cur_idx = sel_idx if sel_idx >= 1 else len(sorted_months) - 1
        prev_idx = cur_idx - 1
        mom_current_label, mom_current_dir, _ = sorted_months[cur_idx]
        mom_previous_label, mom_previous_dir, _ = sorted_months[prev_idx]
        mom_current_name = parser.infer_month_label(mom_current_label)
        mom_previous_name = parser.infer_month_label(mom_previous_label)
        st.markdown(
            f"Track expense shifts between **{mom_current_name}** "
            f"and **{mom_previous_name}**."
        )
    else:
        ui_components.render_empty_state("Not enough month folders configured for MoM comparison.")

    if mom_current_dir and mom_previous_dir:
        mom_current_files = parser.find_month_files(mom_current_dir)
        mom_previous_files = parser.find_month_files(mom_previous_dir)

        if not mom_previous_files['dtb']:
            ui_components.render_empty_state("Previous month data not found for MoM comparison.")
        else:
            if selected_month_name == mom_current_name and reconciled_data is not None:
                cur_rec = reconciled_data
            elif mom_current_files['dtb']:
                cur_rec = cached_reconcile_month(
                    mom_current_files['dtb'],
                    mom_current_files['is_mtd'],
                    mom_current_files['consumption'],
                    mom_current_name,
                )
            else:
                cur_rec = reconciled_data

            with st.spinner("Calculating MoM trends..."):
                j_rec = cached_reconcile_month(
                    mom_previous_files['dtb'],
                    mom_previous_files['is_mtd'],
                    mom_previous_files['consumption'],
                    mom_previous_name,
                )

            if cur_rec['metrics']['transaction_count'] == 0 or j_rec['metrics']['transaction_count'] == 0:
                ui_components.render_empty_state("Previous month data not found for MoM comparison.")
            else:
                cur_col = "Cur_Actual"
                prev_col = "Prev_Actual"
                a_cat = cur_rec['category_summary'][['Category', 'Actual']].rename(columns={'Actual': cur_col})
                j_cat = j_rec['category_summary'][['Category', 'Actual']].rename(columns={'Actual': prev_col})

                mom_df = pd.merge(a_cat, j_cat, on="Category", how="outer").fillna(0.0)
                mom_df['MoM_Diff'] = mom_df[cur_col] - mom_df[prev_col]
                mom_df['MoM_Pct'] = (mom_df['MoM_Diff'] / mom_df[prev_col] * 100.0).replace([np.inf, -np.inf], 0.0).fillna(0.0)
                mom_df = mom_df.sort_values(by=cur_col, ascending=False)

                prev_total = j_rec['metrics']['total_spent']
                net_mom = cur_rec['metrics']['total_spent'] - prev_total
                net_mom_pct = (net_mom / prev_total * 100.0) if prev_total > 0 else 0
                ui_components.render_kpi_row([
                    {'label': (mom_current_name + ' Total').upper(), 'value': format_idr(cur_rec['metrics']['total_spent']), 'delta': None, 'show_arrow': False},
                    {'label': ((mom_previous_name or "Previous Month") + ' Total').upper(), 'value': format_idr(prev_total), 'delta': None, 'show_arrow': False},
                    {'label': 'MOM SPENDING SHIFT', 'value': format_idr(net_mom),
                     'delta': f"{net_mom_pct:+.1f}% vs previous month",
                     'delta_tone': 'neg' if net_mom > 0 else 'pos', 'show_arrow': False},
                ])

                st.markdown("#### Top Categories Comparison")
                mom_top = mom_df.head(8)
                fig_mom = ui_components.themed_comparison_bar(
                    mom_top['Category'].tolist(),
                    [
                        {'name': mom_previous_name, 'values': mom_top[prev_col].tolist()},
                        {'name': mom_current_name, 'values': mom_top[cur_col].tolist()},
                    ],
                    orientation='v',
                    height=380,
                )
                st.plotly_chart(fig_mom, width="stretch")

                mom_display = mom_df.copy()
                mom_display[cur_col] = mom_display[cur_col].apply(format_idr)
                mom_display[prev_col] = mom_display[prev_col].apply(format_idr)
                mom_display['MoM_Diff'] = mom_display['MoM_Diff'].apply(format_idr)
                mom_display['MoM_Pct'] = mom_display['MoM_Pct'].apply(format_pct)

                st.dataframe(
                    mom_display,
                    width="stretch",
                    height=350,
                    column_config={
                        "Category": st.column_config.TextColumn("Expense Category", width="large"),
                        prev_col: st.column_config.TextColumn(mom_previous_name),
                        cur_col: st.column_config.TextColumn(mom_current_name),
                        "MoM_Diff": st.column_config.TextColumn("MoM Change (IDR)"),
                        "MoM_Pct": st.column_config.TextColumn("MoM Change (%)"),
                    }
                )


def _load_room_nights(month_label: str) -> int:
    """Return saved room nights for a month label, or 0 when unavailable."""
    month_key = month_key_from_label(month_label)
    if not month_key:
        return 0
    try:
        daily = room_cost.load_daily_room_costs(month_key)
    except ValueError:
        return 0
    if daily.empty:
        return 0
    return int(pd.to_numeric(daily["Room_Nights"], errors="coerce").sum())


def _render_per_room_ratios(cat_df, item_df, selected_month_name: str, folders: dict):
    """Render per-room normalization tab (spend and item usage per room sold)."""
    st.subheader("Per-Room Ratios (Occupancy-Normalized)")
    st.markdown(
        "Raw monthly spend is not comparable across months with different occupancy. "
        "Enter room sold and occupancy to normalize spend and item usage per occupied room."
    )

    month_key = month_key_from_label(selected_month_name)
    saved_daily = pd.DataFrame()
    if month_key:
        try:
            saved_daily = room_cost.load_daily_room_costs(month_key)
        except ValueError:
            saved_daily = pd.DataFrame()

    saved_room_nights = int(saved_daily["Room_Nights"].sum()) if not saved_daily.empty else 0
    saved_occupancy = (
        float(saved_daily["Occupancy"].mean())
        if not saved_daily.empty and saved_daily["Occupancy"].notna().any()
        else 0.0
    )

    col1, col2 = st.columns(2)
    with col1:
        room_nights = st.number_input(
            "Room Sold (room nights)",
            min_value=0,
            value=saved_room_nights,
            step=1,
            key=f"per_room_nights_{selected_month_name}",
            help="Prefilled from saved daily room costs when available.",
        )
    with col2:
        occupancy = st.number_input(
            "Occupancy (%)",
            min_value=0.0,
            max_value=100.0,
            value=round(saved_occupancy, 2),
            step=0.1,
            format="%.2f",
            key=f"per_room_occupancy_{selected_month_name}",
        )

    if room_nights <= 0:
        ui_components.render_empty_state(
            "Enter room sold to calculate per-room ratios.",
            "Room sold is the denominator for every ratio on this tab.",
        )
        return

    cat_ratio, item_ratio = calculate_per_room_metrics(cat_df, item_df, room_nights)
    total_actual = float(cat_ratio["Actual"].sum()) if not cat_ratio.empty else 0.0
    total_budget = float(cat_ratio["Budget"].sum()) if not cat_ratio.empty else 0.0
    total_variance = total_actual - total_budget
    budget_per_room = total_budget / room_nights
    actual_per_room = total_actual / room_nights

    cpor = calculate_cpor(total_actual, saved_daily)

    ui_components.render_kpi_row([
        {'label': 'ROOM SOLD', 'value': f"{room_nights:,}",
         'delta': f"Occupancy {occupancy:.2f}%", 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'SPEND / ROOM', 'value': format_idr(actual_per_room),
         'delta': 'All reconciled categories', 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'BUDGET / ROOM (TARGET)', 'value': format_idr(budget_per_room),
         'delta': 'Budget normalized by room sold', 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'VARIANCE / ROOM', 'value': format_idr(total_variance / room_nights),
         'delta': 'Positive means over budget per room',
         'delta_tone': 'neg' if total_variance > 0 else 'pos', 'show_arrow': False},
    ])

    st.markdown("#### Cost per Occupied Room (CPOR)")
    st.caption(
        "Ledger spend already includes SR consumption. Utilities and linen are added "
        "from saved daily room costs, so this is the full cost of one occupied room."
    )
    if pd.isna(cpor["Cost_Per_Room"]):
        ui_components.render_empty_state(
            "Utilities and linen are not saved for this month yet.",
            "Upload energy and laundry reports in the SR Separator to complete CPOR.",
        )
    else:
        ui_components.render_kpi_row([
            {'label': 'CPOR (TOTAL)', 'value': format_idr(cpor["Cost_Per_Room"]),
             'delta': 'Ledger + utilities + linen per room',
             'delta_tone': 'neutral', 'show_arrow': False},
            {'label': 'LEDGER / ROOM', 'value': format_idr(cpor["Ledger_Per_Room"]),
             'delta': 'Includes SR consumption', 'delta_tone': 'neutral', 'show_arrow': False},
            {'label': 'UTILITIES / ROOM', 'value': format_idr(cpor["Utilities_Per_Room"]),
             'delta': 'Water + electricity', 'delta_tone': 'neutral', 'show_arrow': False},
            {'label': 'LINEN / ROOM', 'value': format_idr(cpor["Linen_Per_Room"]),
             'delta': 'Linen laundry', 'delta_tone': 'neutral', 'show_arrow': False},
        ])

    if cat_ratio.empty:
        ui_components.render_empty_state("No category data available for per-room ratios.")
        return

    st.markdown("#### Category Cost per Room Sold")
    cat_display = cat_ratio[[
        'Category', 'Actual', 'Actual_Per_Room', 'Budget_Per_Room',
        'Variance_Per_Room', 'Status'
    ]].copy()
    cat_display = cat_display.sort_values(by='Actual_Per_Room', ascending=False)
    cat_display['Actual'] = cat_display['Actual'].apply(format_idr)
    for column in ['Actual_Per_Room', 'Budget_Per_Room', 'Variance_Per_Room']:
        cat_display[column] = cat_display[column].apply(format_idr)
    st.dataframe(
        cat_display,
        width="stretch",
        height=380,
        hide_index=True,
        column_config={
            "Category": st.column_config.TextColumn("Expense Category", width="large"),
            "Actual": st.column_config.TextColumn("Actual (IDR)"),
            "Actual_Per_Room": st.column_config.TextColumn("Actual / Room"),
            "Budget_Per_Room": st.column_config.TextColumn("Budget / Room"),
            "Variance_Per_Room": st.column_config.TextColumn("Variance / Room"),
            "Status": st.column_config.TextColumn("Status", width="small"),
        },
    )

    st.markdown("#### Item Usage per 100 Rooms")
    st.caption(
        "Usage intensity per 100 occupied rooms. Use this to spot items consumed faster "
        "than occupancy explains — the usual driver of over-budget supplies."
    )
    if item_ratio.empty:
        ui_components.render_empty_state("No item-level data available for usage ratios.")
        return

    item_display = item_ratio[[
        'Category', 'Item_Name', 'Unit', 'Total_Qty',
        'Qty_Per_100_Rooms', 'Cost_Per_Room', 'Total_Amount'
    ]].copy()
    item_display = item_display.sort_values(by='Qty_Per_100_Rooms', ascending=False)
    item_display['Total_Qty'] = item_display['Total_Qty'].apply(lambda v: f"{v:,.0f}")
    item_display['Qty_Per_100_Rooms'] = item_display['Qty_Per_100_Rooms'].apply(lambda v: f"{v:,.2f}")
    item_display['Cost_Per_Room'] = item_display['Cost_Per_Room'].apply(format_idr)
    item_display['Total_Amount'] = item_display['Total_Amount'].apply(format_idr)
    st.dataframe(
        item_display,
        width="stretch",
        height=420,
        hide_index=True,
        column_config={
            "Category": st.column_config.TextColumn("Category", width="medium"),
            "Item_Name": st.column_config.TextColumn("Item / Service", width="large"),
            "Unit": st.column_config.TextColumn("Unit", width="small"),
            "Total_Qty": st.column_config.TextColumn("Total Qty"),
            "Qty_Per_100_Rooms": st.column_config.TextColumn("Qty / 100 Rooms"),
            "Cost_Per_Room": st.column_config.TextColumn("Cost / Room"),
            "Total_Amount": st.column_config.TextColumn("Total Spend (IDR)"),
        },
    )

    csv_bytes = item_ratio.to_csv(index=False).encode('utf-8')
    st.download_button(
        label="📥 Download Per-Room Ratios (CSV)",
        data=csv_bytes,
        file_name=f"Per_Room_Ratios_{selected_month_name.replace(' ', '_')}.csv",
        mime="text/csv",
    )

    _render_per_room_trend(folders, selected_month_name, cat_df, item_df, room_nights)


def _render_per_room_trend(folders, selected_month_name, cat_df, item_df, room_nights):
    """Render cross-month per-room trend and usage-spike alerts."""
    st.divider()
    st.markdown("#### Per-Room Trend Across Months")
    st.caption(
        "Compares months on a per-room basis so occupancy swings do not distort the trend. "
        "Months without saved room sold are excluded."
    )

    ordered = sorted_month_folders(folders)
    if len(ordered) < 2:
        ui_components.render_empty_state(
            "At least two month folders are needed for a trend.",
            "Add month folders with DTB files to the data directory.",
        )
        return

    monthly_inputs = []
    item_frames = []
    room_nights_by_month = {}
    for label, path, _ in ordered:
        files = parser.find_month_files(path)
        if not files["dtb"]:
            continue
        nights = _load_room_nights(label)
        if nights <= 0:
            continue
        if label == selected_month_name:
            month_cat, month_item = cat_df, item_df
        else:
            with st.spinner(f"Loading {label}..."):
                month_data = cached_reconcile_month(
                    files["dtb"], files["is_mtd"], files["consumption"], label
                )
            month_cat = month_data["category_summary"]
            month_item = month_data["item_summary"]
        monthly_inputs.append((label, month_cat, nights))
        item_frames.append((label, month_item))
        room_nights_by_month[label] = nights

    if len(monthly_inputs) < 2:
        ui_components.render_empty_state(
            "Not enough months have saved room sold for a trend.",
            "Save room sold per month in the SR Separator first.",
        )
        return

    trend_df = calculate_per_room_trend(monthly_inputs)
    latest = trend_df.iloc[-1]
    previous = trend_df.iloc[-2]
    delta_per_room = latest["Actual_Per_Room"] - previous["Actual_Per_Room"]
    delta_pct = (
        delta_per_room / previous["Actual_Per_Room"] * 100.0
        if previous["Actual_Per_Room"] > 0 else 0.0
    )
    ui_components.render_kpi_row([
        {'label': f'{latest["Month"].upper()} SPEND / ROOM', 'value': format_idr(latest["Actual_Per_Room"]),
         'delta': f"{delta_pct:+.1f}% vs {previous['Month']}",
         'delta_tone': 'neg' if delta_per_room > 0 else 'pos', 'show_arrow': False},
        {'label': f'{previous["Month"].upper()} SPEND / ROOM', 'value': format_idr(previous["Actual_Per_Room"]),
         'delta': f"{int(previous['Room_Nights']):,} room sold", 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'TARGET / ROOM', 'value': format_idr(latest["Budget_Per_Room"]),
         'delta': 'Latest month budget per room', 'delta_tone': 'neutral', 'show_arrow': False},
        {'label': 'GAP TO TARGET', 'value': format_idr(latest["Variance_Per_Room"]),
         'delta': 'Positive means above target',
         'delta_tone': 'neg' if latest["Variance_Per_Room"] > 0 else 'pos', 'show_arrow': False},
    ])

    fig_trend = ui_components.themed_comparison_bar(
        trend_df["Month"].tolist(),
        [
            {'name': 'Actual / Room', 'values': trend_df["Actual_Per_Room"].tolist()},
            {'name': 'Budget / Room', 'values': trend_df["Budget_Per_Room"].tolist()},
        ],
        orientation='v',
        height=340,
    )
    st.plotly_chart(fig_trend, width="stretch")

    trend_display = trend_df.copy()
    for column in ["Actual", "Budget", "Variance_IDR", "Actual_Per_Room", "Budget_Per_Room", "Variance_Per_Room"]:
        trend_display[column] = trend_display[column].apply(format_idr)
    st.dataframe(trend_display, width="stretch", hide_index=True)

    st.markdown("#### Usage Spike Alerts")
    st.caption(
        "Items whose usage per 100 rooms rose at least 25% above their trailing "
        "3-month average. These are the items to question in the business review."
    )
    spikes = detect_usage_spikes(item_frames, room_nights_by_month)
    if spikes.empty:
        st.success("No item usage spikes detected against the trailing average.")
        return

    spike_display = spikes.copy()
    spike_display["Latest_Qty_Per_100"] = spike_display["Latest_Qty_Per_100"].apply(lambda v: f"{v:,.2f}")
    spike_display["Baseline_Qty_Per_100"] = spike_display["Baseline_Qty_Per_100"].apply(lambda v: f"{v:,.2f}")
    spike_display["Change_Pct"] = spike_display["Change_Pct"].apply(lambda v: f"{v:+.1f}%")
    st.dataframe(
        spike_display,
        width="stretch",
        hide_index=True,
        column_config={
            "Category": st.column_config.TextColumn("Category", width="medium"),
            "Item_Name": st.column_config.TextColumn("Item / Service", width="large"),
            "Unit": st.column_config.TextColumn("Unit", width="small"),
            "Latest_Month": st.column_config.TextColumn("Month", width="small"),
            "Latest_Qty_Per_100": st.column_config.TextColumn("Qty / 100 Rooms"),
            "Baseline_Qty_Per_100": st.column_config.TextColumn("Trailing Avg"),
            "Change_Pct": st.column_config.TextColumn("Change"),
            "Status": st.column_config.TextColumn("Status", width="small"),
        },
    )
    st.download_button(
        label="📥 Download Usage Spike Alerts (CSV)",
        data=spikes.to_csv(index=False).encode('utf-8'),
        file_name=f"Usage_Spikes_{selected_month_name.replace(' ', '_')}.csv",
        mime="text/csv",
    )


def _render_export(
    reconciled_data: dict,
    selected_month_name: str,
    trx_df: pd.DataFrame,
    excel_bytes: bytes | None = None,
) -> bytes:
    """Render Separated Excel & Export tab; return generated Excel bytes."""
    st.subheader("Separated Excel Workbooks & Downloads")
    st.markdown("""
    The application automatically divides and structures the complex financial data into dedicated sheets:
    - 📑 **Executive Summary**: High-level KPIs, budget vs actual variance, and over/under budget badges.
    - 📑 **All Transactions**: Master filterable transaction journal with item names, vendors, and vouchers.
    - 📑 **Guest Supplies**: Itemized issuing for drinking water (Cleo), amenities, slippers, toothbrush, soap, etc.
    - 📑 **Outsourcing & Laundry**: Vendor breakdowns for Cleaning Service (PT PJT), Bonvivo, and Drop N Go.
    - 📑 **Cleaning Supplies**: Cleaning chemicals, air freshener contracts, hand gloves, garbage bags.
    - 📑 **Paper Supplies**: Toilet rolls, facial tissue, laundry packaging bags.
    - 📑 **Payroll & SC**: Basic salary, daily worker compensation, and service charge distribution.
    - 📑 **Media & Utilities**: Internet connectivity (Maxindo), Indovision Cable TV, Telkom.
    """)

    st.divider()

    if excel_bytes is None:
        excel_bytes = _cached_separated_excel(reconciled_data, selected_month_name)
    safe_month = safe_filename(selected_month_name, default="Month")

    st.download_button(
        label=f"📥 Download Full Separated Excel ({selected_month_name})",
        data=excel_bytes,
        file_name=f"Separated_Expenses_{safe_month.replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

    st.markdown("#### Individual Category Quick Exports (CSV)")
    c1, c2, c3 = st.columns(3)
    with c1:
        gs_csv = trx_df[trx_df['Category'] == 'Guest Supplies'].to_csv(index=False).encode('utf-8')
        st.download_button("Download Guest Supplies (CSV)", gs_csv, "Guest_Supplies.csv", "text/csv")
    with c2:
        out_csv = trx_df[trx_df['Category'].isin(['Outsourcing Utilities', 'Laundry & Dry Cleaning'])].to_csv(index=False).encode('utf-8')
        st.download_button("Download Outsourcing & Laundry (CSV)", out_csv, "Outsourcing_Laundry.csv", "text/csv")
    with c3:
        clean_csv = trx_df[trx_df['Category'].isin(['Cleaning Supplies', 'Paper Supplies'])].to_csv(index=False).encode('utf-8')
        st.download_button("Download Cleaning & Paper (CSV)", clean_csv, "Cleaning_Paper.csv", "text/csv")

    return excel_bytes


def render_monthly_tracker() -> None:
    """Render the Monthly Expense Tracker UI."""
    base_dir, has_local, folders = _get_month_folders()
    base_dir, has_local, folders = _sidebar_data_dir(base_dir, has_local, folders)

    data_source = st.sidebar.radio(
        "Select Data Source",
        ["Select Month Folder", "Upload Custom Excel Files", "Upload Multiple Months"],
        index=0 if has_local else 1,
        help="Start with Select Month Folder if your Excel files already sit in month folders; otherwise upload them.",
    )

    reconciled_data = None
    selected_month_name = ""

    if data_source == "Select Month Folder":
        result = _load_selected_months(folders)
        reconciled_data, selected_month_name = result if result[0] is not None else (None, "")
    elif data_source == "Upload Custom Excel Files":
        result = _load_uploaded_files()
        reconciled_data, selected_month_name = result if result[0] is not None else (None, "")
    elif data_source == "Upload Multiple Months":
        result = _load_zip_months()
        reconciled_data, selected_month_name = result if result[0] is not None else (None, "")

    if not reconciled_data:
        st.markdown('<div class="main-header">Hotel Expense Separator & Spending Tracker</div>', unsafe_allow_html=True)
        st.markdown('<div class="sub-header">Hotel • Room Division & Housekeeping</div>', unsafe_allow_html=True)
        if data_source == "Select Month Folder" and not folders:
            ui_components.render_empty_state(
                f"No month folders found in {base_dir}.",
                "Add folders named like 8.AGUSTUS/ or 7.JULY/ to that path, or switch "
                "Select Data Source in the sidebar to Upload Custom Excel Files.",
            )
        else:
            ui_components.render_empty_state(
                "No data loaded yet.",
                "Pick a month folder in the sidebar, or switch Select Data Source to upload Excel files.",
            )
        return

    metrics = reconciled_data['metrics']
    cat_df = reconciled_data['category_summary']
    trx_df = reconciled_data['transactions']
    top_items = reconciled_data['top_cost_drivers']
    item_df = reconciled_data.get('item_summary', pd.DataFrame())

    excel_bytes = _cached_separated_excel(reconciled_data, selected_month_name)
    with st.sidebar.expander("📥 Quick Export", expanded=False):
        st.sidebar.markdown("### 📥 Quick Export")
        safe_month = safe_filename(selected_month_name, default="Month")
        st.sidebar.download_button(
            label="Download Separated Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"Separated_Expenses_{safe_month.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            type="primary"
        )

    st.markdown('<div class="main-header">Hotel Expense Separator & Spending Tracker</div>', unsafe_allow_html=True)
    safe_month = sanitize_html(selected_month_name)
    st.markdown(f'<div class="sub-header">Hotel • Room Division & Housekeeping • Period: <b>{safe_month}</b></div>', unsafe_allow_html=True)

    tab_sum, tab_dash, tab_items, tab_drill, tab_bgt, tab_ratio, tab_mom, tab_export = st.tabs([
        "📌 Ringkasan Bulan Ini",
        "📊 Executive Dashboard",
        "📦 Item Totals & Quantities",
        "🔍 Transaction Drilldown",
        "⚖️ Budget vs Actual Variance",
        "🏨 Per-Room Ratios",
        "📈 Month-over-Month Comparison",
        "📂 Separated Excel & Export"
    ])

    with tab_sum:
        _render_summary(metrics, cat_df, top_items)

    with tab_dash:
        _render_executive_dashboard(cat_df, top_items)

    with tab_items:
        _render_item_consumption(trx_df, item_df)

    with tab_drill:
        _render_transaction_drilldown(trx_df)

    with tab_bgt:
        _render_budget_variance(cat_df)

    with tab_ratio:
        _render_per_room_ratios(cat_df, item_df, selected_month_name, folders)

    with tab_mom:
        _render_mom_comparison(folders, selected_month_name, reconciled_data)

    with tab_export:
        _render_export(reconciled_data, selected_month_name, trx_df, excel_bytes=excel_bytes)
