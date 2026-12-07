"""Fill the housekeeping team's shared morning briefing workbook."""

from copy import copy
from datetime import datetime
from io import BytesIO
from pathlib import Path
import posixpath
import re
import warnings
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

import pandas as pd
import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from ui.security import sanitize_excel_value

TEMPLATE_PATH = Path(__file__).resolve().parent / "templates" / "HK MB TEMPLATE.xlsx"

# Dashboard palette for the generated 'Briefing' sheet.
_NAVY = "1F2A44"
_ACCENT = "2F6DB5"
_CARD = "F4F6FA"
_SOFT = "EAF1FA"
_BORDER = "D7DEE8"
_MUTED = "6B7684"


def _date_text(value) -> str:
    return pd.Timestamp(value).strftime("%Y-%m-%d")


def _safe_text(value) -> str:
    if value is None or pd.isna(value):
        return ""
    return sanitize_excel_value(value)


def _number(value):
    parsed = pd.to_numeric(value, errors="coerce")
    return None if pd.isna(parsed) else float(parsed)


def _ensure_day_rows(worksheet, days_in_month: int) -> int:
    last_row = 4 + days_in_month
    while worksheet.max_row < last_row:
        source_row = worksheet.max_row
        target_row = source_row + 1
        for column in range(1, worksheet.max_column + 1):
            source = worksheet.cell(source_row, column)
            target = worksheet.cell(target_row, column)
            if source.has_style:
                target._style = copy(source._style)
            if isinstance(source.value, str) and source.value.startswith("="):
                target.value = Translator(source.value, origin=source.coordinate).translate_formula(target.coordinate)
        if worksheet.row_dimensions[source_row].height:
            worksheet.row_dimensions[target_row].height = worksheet.row_dimensions[source_row].height
    return last_row


def _preserve_extension_xml(template_bytes: bytes, workbook_bytes: bytes) -> bytes:
    """Restore unsupported worksheet extension nodes that openpyxl cannot retain."""
    extension_pattern = re.compile(rb"<extLst(?:\s[^>]*)?>.*?</extLst>", re.DOTALL)
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"

    def worksheet_paths(archive: ZipFile) -> dict[str, str]:
        workbook_xml = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships_xml = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        relationships = {
            relation.attrib["Id"]: relation.attrib["Target"]
            for relation in relationships_xml.findall(f"{{{package_rel_ns}}}Relationship")
        }
        result = {}
        for sheet in workbook_xml.findall(f"{{{main_ns}}}sheets/{{{main_ns}}}sheet"):
            target = relationships[sheet.attrib[f"{{{rel_ns}}}id"]]
            path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            result[sheet.attrib["name"]] = path
        return result

    source = ZipFile(BytesIO(template_bytes))
    generated = ZipFile(BytesIO(workbook_bytes))
    source_paths = worksheet_paths(source)
    generated_paths = {path: title for title, path in worksheet_paths(generated).items()}
    result = BytesIO()
    with source, generated, ZipFile(result, "w", ZIP_DEFLATED) as output:
        for item in generated.infolist():
            contents = generated.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                sheet_title = generated_paths.get(item.filename)
                source_path = source_paths.get(sheet_title)
                original_xml = source.read(source_path) if source_path else b""
                original_extensions = extension_pattern.findall(original_xml)
                if original_extensions and not extension_pattern.search(contents):
                    contents = contents.replace(
                        b"</worksheet>", b"".join(original_extensions) + b"</worksheet>", 1
                    )
            output.writestr(item, contents)
    return result.getvalue()


def create_morning_briefing_template(
    month: str,
    sr_data: pd.DataFrame | None = None,
    daily_cost_data: pd.DataFrame | None = None,
    manual_data_by_date: dict | None = None,
    guest_laundry_data: pd.DataFrame | None = None,
    sr_budget: float | None = None,
) -> bytes:
    """Fill the user's workbook without adding or rearranging workbook content."""
    try:
        month_start = datetime.strptime(month, "%Y-%m").date()
    except (TypeError, ValueError) as exc:
        raise ValueError("Month must use YYYY-MM format.") from exc

    from calendar import monthrange

    days_in_month = monthrange(month_start.year, month_start.month)[1]
    yesterday = (datetime.now().date() - pd.Timedelta(days=1))
    briefing_date = yesterday if yesterday.strftime("%Y-%m") == month else month_start.replace(day=days_in_month)
    operation_date = (pd.Timestamp(briefing_date) + pd.Timedelta(days=1)).date()
    briefing_key = _date_text(briefing_date)
    operation_key = _date_text(operation_date)
    manual_data_by_date = manual_data_by_date or {}
    briefing_data = manual_data_by_date.get(briefing_key, {}) or {}
    operation_data = manual_data_by_date.get(operation_key, {}) or {}

    template_bytes = TEMPLATE_PATH.read_bytes()
    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message="Conditional Formatting extension is not supported and will be removed",
            category=UserWarning,
        )
        workbook = openpyxl.load_workbook(BytesIO(template_bytes))
    expected_sheets = [
        "Briefing", "SR Total MTD", "Daily Linen Cost MTD", "Guest Laundry MTD",
        "Daily PA", "PA Matrix", "Room Cost MTD",
    ]
    if workbook.sheetnames != expected_sheets:
        raise ValueError("The shared morning briefing template has an unexpected sheet layout.")

    last_room_cost_row = 4 + days_in_month
    summary = {
        "month": month,
        "briefing_date": briefing_date,
        "last_room_cost_row": last_room_cost_row,
        "mtd_room_cost_row": 4 + briefing_date.day,
        "staff_count": None,
        "incharge": _safe_text(operation_data.get("Staff_Incharge")),
        "remark": _safe_text(operation_data.get("Remarks")),
        "rooms_text": "",
        "ra_rows": [],
        "pa_rows": [],
        "sr_budget": _number(sr_budget),
        "sr_last_row": None,
    }

    sr_sheet = workbook["SR Total MTD"]
    sr_sheet["A2"] = f"Morning Briefing | {month} | Masukkan satu baris per voucher atau item SR; total MTD dihitung otomatis."
    for row in range(5, sr_sheet.max_row + 1):
        for column in range(1, 5):
            sr_sheet.cell(row, column).value = None
    if sr_data is not None and not sr_data.empty and {"Date", "Total"}.issubset(sr_data.columns):
        sr_dates = pd.to_datetime(sr_data["Date"], errors="coerce", format="mixed")
        month_sr = sr_data.loc[sr_dates.dt.strftime("%Y-%m") == month]
        for row, (_, entry) in zip(range(5, sr_sheet.max_row + 1), month_sr.iterrows()):
            date_value = pd.to_datetime(entry["Date"], errors="coerce", format="mixed")
            if pd.notna(date_value):
                sr_sheet.cell(row, 1, date_value.to_pydatetime())
            sr_sheet.cell(row, 2, _safe_text(entry.get("SR_Number")))
            sr_sheet.cell(row, 3, _safe_text(entry.get("Category")))
            sr_sheet.cell(row, 4, _number(entry.get("Total")))
    summary["sr_last_row"] = sr_sheet.max_row

    saved_rows = {}
    if daily_cost_data is not None and not daily_cost_data.empty and "Date" in daily_cost_data.columns:
        saved_dates = pd.to_datetime(daily_cost_data["Date"], errors="coerce", format="mixed")
        for _, entry in daily_cost_data.loc[saved_dates.dt.strftime("%Y-%m") == month].iterrows():
            parsed_date = pd.to_datetime(entry["Date"], errors="coerce", format="mixed")
            if pd.notna(parsed_date):
                saved_rows[parsed_date.date().isoformat()] = entry
    room_cost = workbook["Room Cost MTD"]
    room_cost["A2"] = f"Morning Briefing | {month} | Isi occupancy, room nights, air, listrik, dan linen; SR dan total dihitung otomatis."
    linen_sheet = workbook["Daily Linen Cost MTD"]
    linen_sheet["A2"] = f"Morning Briefing | {month} | Masukkan biaya linen harian; total MTD dihitung otomatis."
    laundry_sheet = workbook["Guest Laundry MTD"]
    laundry_sheet["A2"] = f"Morning Briefing | {month} | Masukkan biaya Drop N Go harian; biaya per room dan total MTD dihitung otomatis."
    laundry_sheet["B4"] = "Rooms"
    imported_laundry_rows = {}
    if guest_laundry_data is not None and not guest_laundry_data.empty and "Date" in guest_laundry_data.columns:
        laundry_dates = pd.to_datetime(guest_laundry_data["Date"], errors="coerce", format="mixed")
        for _, entry in guest_laundry_data.loc[laundry_dates.dt.strftime("%Y-%m") == month].iterrows():
            parsed_date = pd.to_datetime(entry["Date"], errors="coerce", format="mixed")
            if pd.notna(parsed_date):
                imported_laundry_rows[parsed_date.strftime("%Y-%m-%d")] = entry

    _ensure_day_rows(room_cost, days_in_month)
    _ensure_day_rows(linen_sheet, days_in_month)
    _ensure_day_rows(laundry_sheet, days_in_month)
    last_room_cost_row = 4 + days_in_month
    for row in range(5, room_cost.max_row + 1):
        for column in (2, 3, 5, 6, 7):
            room_cost.cell(row, column).value = None
        if row > last_room_cost_row:
            room_cost.cell(row, 1).value = None
    for row in range(5, linen_sheet.max_row + 1):
        linen_sheet.cell(row, 2).value = None
        if row > last_room_cost_row:
            linen_sheet.cell(row, 1).value = None
    for row in range(5, laundry_sheet.max_row + 1):
        for column in (2, 3):
            laundry_sheet.cell(row, column).value = None
        if row > last_room_cost_row:
            laundry_sheet.cell(row, 1).value = None

    for day in range(days_in_month):
        current_date = month_start.replace(day=day + 1)
        date_key = current_date.isoformat()
        row = day + 5
        linen_row = day + 5
        laundry_row = day + 5
        room_cost.cell(row, 1, current_date)
        room_cost.cell(row, 4, f'=IFERROR(C{row}*SUM(\'SR Total MTD\'!$D$5:$D${sr_sheet.max_row})/SUM($C$5:$C${last_room_cost_row}),0)')
        room_cost.cell(row, 8, f'=IF(COUNTA(C{row},E{row}:G{row})=0,"",SUM(D{row}:G{row}))')
        room_cost.cell(row, 9, f'=IFERROR(H{row}/C{row},"")')
        linen_sheet.cell(linen_row, 1, current_date)
        linen_sheet.cell(linen_row, 3, f'=SUM($B$5:B{linen_row})')
        laundry_sheet.cell(laundry_row, 1, current_date)
        laundry_sheet.cell(laundry_row, 4, f'=IFERROR(C{laundry_row}/B{laundry_row},"")')
        laundry_sheet.cell(laundry_row, 5, f'=SUM($C$5:C{laundry_row})')
        saved = saved_rows.get(current_date.isoformat())
        if saved is not None:
            for key, column in (("Occupancy", 2), ("Room_Nights", 3), ("Water", 5), ("Electricity", 6), ("Linen_Laundry", 7)):
                value = _number(saved.get(key))
                if value is not None:
                    room_cost.cell(row, column, value / 100 if key == "Occupancy" else value)
                    if key == "Linen_Laundry":
                        linen_sheet.cell(linen_row, 2, value)

        imported_laundry = imported_laundry_rows.get(date_key)
        if imported_laundry is not None:
            laundry_sheet.cell(laundry_row, 2, _number(imported_laundry.get("Room_Nights")))
            laundry_sheet.cell(laundry_row, 3, _number(imported_laundry.get("Guest_Laundry_Cost")))
            if date_key == briefing_key:
                room_numbers = [
                    room.strip()
                    for room in _safe_text(imported_laundry.get("Room_Numbers")).split(",")
                    if room.strip()
                ]
                summary["rooms_text"] = "\n".join(
                    ", ".join(room_numbers[index:index + 3])
                    for index in range(0, len(room_numbers), 3)
                )
        else:
            laundry_data = manual_data_by_date.get(date_key, {}) or {}
            laundry_entries = laundry_data.get("Entries", pd.DataFrame())
            if not laundry_entries.empty and "Entry_Type" in laundry_entries:
                matching_laundry = laundry_entries.loc[laundry_entries["Entry_Type"] == "guest_laundry"]
                if not matching_laundry.empty:
                    laundry_entry = matching_laundry.iloc[-1]
                    laundry_sheet.cell(laundry_row, 2, _number(laundry_entry.get("Qty")))
                    laundry_sheet.cell(laundry_row, 3, _number(laundry_entry.get("Total")))

    ra_records = []
    for report_date, report_data in ((briefing_date, briefing_data), (operation_date, operation_data)):
        entries = report_data.get("Entries", pd.DataFrame())
        if not entries.empty and "Entry_Type" in entries:
            ra_records.extend((report_date, entry) for _, entry in entries.loc[entries["Entry_Type"] == "ra"].iterrows())

    # Dashboard 'PROJECT RA | HARI INI': Staff, Activity, Section, Credit/Notes.
    operation_ra = [entry for report_date, entry in ra_records if report_date == operation_date]
    for entry in operation_ra:
        credit = _number(entry.get("Room_Credit"))
        credit_text = f"{int(credit)} Room" if credit is not None and credit == int(credit) else (f"{credit} Room" if credit is not None else "")
        notes = _safe_text(entry.get("Notes"))
        summary["ra_rows"].append((
            _safe_text(entry.get("Staff_Name")),
            _safe_text(entry.get("Description")),
            _safe_text(entry.get("Section")),
            " — ".join(filter(None, [credit_text, notes])),
        ))
    unique_staff = {_safe_text(entry.get("Staff_Name")) for _, entry in ra_records if _safe_text(entry.get("Staff_Name"))}
    summary["staff_count"] = len(unique_staff) if unique_staff else None

    project_entries = operation_data.get("Entries", pd.DataFrame())
    if not project_entries.empty and "Entry_Type" in project_entries:
        project_entries = project_entries.loc[project_entries["Entry_Type"] == "project_pa"]
    for _, entry in project_entries.iterrows():
        summary["pa_rows"].append((
            _safe_text(entry.get("Area")),
            _safe_text(entry.get("Description")),
            _safe_text(entry.get("Unit")),
            _safe_text(entry.get("Notes")),
        ))

    checklist = workbook["PA Matrix"]
    checklist["D2"] = datetime(month_start.year, month_start.month, 1)
    checklist["D2"].number_format = "mmmm yyyy"
    for row in range(4, checklist.max_row + 1):
        for column in range(4, min(35, checklist.max_column + 1)):
            checklist.cell(row, column).value = None

    # Replace the template's already-filled 'Briefing' sheet with a generated
    # dashboard so the printed page stays consistent for every month.
    _build_briefing_dashboard(workbook, summary)


    output = BytesIO()
    workbook.save(output)
    return _preserve_extension_xml(template_bytes, output.getvalue())


def _build_briefing_dashboard(workbook, summary: dict) -> None:
    """Build the 'Briefing' sheet as a two-panel operational dashboard.

    Mirrors the approved redesign:
      - top KPI band (rows 5-7)
      - left panel:  1. Room Cost, 2. Drop N Go Laundry, 3. SR Budget, 4. Remark
      - right panel: 5. Manpower / Section, 6. Project RA, 7. Public Area
    """
    ws = workbook["Briefing"]

    # Reset the sheet.
    for merge_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merge_range))
    for row in ws.iter_rows():
        for cell in row:
            cell.value = None
            cell.style = "Normal"
    ws.print_area = None

    # Palette (approved redesign)
    NAVY = "1B365D"
    TEAL = "0F766E"
    MINT = "F0FDFA"
    AMBER = "FFFBEB"
    ZEBRA = "F8FAFC"
    TOTAL_FILL = "E2E8F0"
    WHITE = "FFFFFF"

    # Data anchors
    last_row = summary["last_room_cost_row"]          # 4 + days_in_month
    mtd_row = summary["mtd_room_cost_row"]
    sr_last_row = summary["sr_last_row"] or last_row
    budget = summary["sr_budget"]

    def room_index(col):
        # INDEX/LOOKUP over a Room Cost MTD column for the date in B6.
        return (
            f"INDEX('Room Cost MTD'!${col}$5:${col}${last_row},"
            f"MATCH($B$6,'Room Cost MTD'!$A$5:$A${last_row},0))"
        )

    def laundry_index(col):
        return (
            f"INDEX('Guest Laundry MTD'!${col}$5:${col}${last_row},"
            f"MATCH($B$6,'Guest Laundry MTD'!$A$5:$A${last_row},0))"
        )

    def put(r, c, value, font=None, fill=None, align=None, fmt=None, wrap=False, border=False):
        cell = ws.cell(r, c, value)
        if font:
            cell.font = font
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)
        if align:
            cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
        if fmt:
            cell.number_format = fmt
        if border:
            edge = Side(style="thin", color="D9E2EC")
            cell.border = Border(left=edge, right=edge, top=edge, bottom=edge)
        return cell

    def merge(r1, c1, r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

    # Fonts
    title_font = Font(size=14, bold=True, color=WHITE)
    sub_font = Font(size=10, color="D9E2EC")
    sec_font = Font(size=11, bold=True, color=WHITE)
    hdr_font = Font(size=9, bold=True, color=WHITE)
    lbl_font = Font(size=9, bold=True, color=NAVY)
    val_font = Font(size=12, bold=True, color=NAVY)
    body_font = Font(size=10, color="1F2937")
    total_font = Font(size=10, bold=True, color=NAVY)

    # ---- Title bar (rows 2-3) ----
    merge(2, 2, 2, 9)
    put(2, 2, "MORNING BRIEFING — HOUSEKEEPING OPERATIONAL SUMMARY", title_font, NAVY, "left")
    merge(3, 2, 3, 9)
    put(3, 2, f"Daily Operational Summary  |  Periode: {summary['month']}", sub_font, NAVY, "left")

    # ---- KPI band (rows 5-7) ----
    for r in (5, 6, 7):
        for c in (2, 3, 4, 6, 7, 8, 9):
            put(r, c, None, fill=MINT, border=True)
    put(5, 2, "TANGGAL DATA (KEMARIN)", lbl_font, MINT, "center")
    put(5, 3, "TANGGAL OPERASIONAL", lbl_font, MINT, "center")
    put(5, 4, "OCCUPANCY SEMALAM", lbl_font, MINT, "center")
    merge(5, 6, 5, 7)
    put(5, 6, "ROOM SOLD (SEMALAM)", lbl_font, MINT, "center")
    merge(5, 8, 5, 9)
    put(5, 8, "UTILISASI SR BUDGET (MTD)", lbl_font, MINT, "center")

    put(6, 2, summary["briefing_date"], val_font, AMBER, "center", fmt="dd mmm yyyy")
    put(6, 3, "=B6+1", val_font, MINT, "center", fmt="dd mmm yyyy")
    put(6, 4, f"=IFERROR({room_index('B')},\"\")", val_font, MINT, "center", fmt="0.00%")
    merge(6, 6, 6, 7)
    put(6, 6, f"=IFERROR({room_index('C')},\"\")", val_font, MINT, "center", fmt="#,##0")
    merge(6, 8, 6, 9)
    put(6, 8, "=IFERROR(D25,\"\")", val_font, MINT, "center", fmt="0.0%")

    put(7, 2, "Input tanggal acuan", Font(size=9, color="334155"), MINT, "center")
    put(7, 3, "Otomatis (+1 hari)", Font(size=9, color="334155"), MINT, "center")
    put(7, 4, "Room Cost MTD", Font(size=9, color="334155"), MINT, "center")
    merge(7, 6, 7, 7)
    put(7, 6, "Kamar terjual kemarin", Font(size=9, color="334155"), MINT, "center")
    merge(7, 8, 7, 9)
    put(7, 8, "Sisa: Lihat panel SR Budget", Font(size=9, color="334155"), MINT, "center")

    # ---- Section header helper ----
    def section(r, left_span, right_span, left_text, right_text):
        merge(r, left_span[0], r, left_span[1])
        put(r, left_span[0], left_text, sec_font, TEAL, "left")
        if right_span is not None:
            merge(r, right_span[0], r, right_span[1])
            put(r, right_span[0], right_text, sec_font, TEAL, "left")

    # ================= LEFT PANEL =================
    # ---- 1. ROOM COST (rows 9-16) ----
    section(9, (2, 4), (6, 9), "1. ROOM COST | DETAIL HARI KEMARIN", "5. MANPOWER & SECTION ASSIGNMENT (HARI INI)")
    for c, text, align in ((2, "Komponen Biaya", "left"), (3, "Kemarin / Kamar (IDR)", "right"), (4, "MTD / Kamar (IDR)", "right")):
        put(10, c, text, hdr_font, NAVY, align)
    for c, text, align in ((6, "Supervisor", "left"), (7, "Room Attendant", "left"), (8, "Section / Floor", "center"), (9, "Credit / Amount", "center")):
        put(10, c, text, hdr_font, NAVY, align)

    components = [
        ("SR Supplies / kamar", "D"),
        ("Air / kamar", "E"),
        ("Listrik / kamar", "F"),
        ("Linen / kamar", "G"),
    ]
    zebra = [WHITE, ZEBRA, WHITE, ZEBRA]
    for i, (name, col) in enumerate(components, start=11):
        fill = zebra[i - 11]
        put(i, 2, name, body_font, fill, "left", border=True)
        put(i, 3, f"=IFERROR({room_index(col)}/{room_index('C')},\"\")", body_font, fill, "right", fmt="#,##0", border=True)
        put(i, 4, (
            f"=IFERROR(SUM('Room Cost MTD'!${col}$5:${col}${mtd_row})"
            f"/SUM('Room Cost MTD'!$C$5:$C${mtd_row}),\"\")"
        ), body_font, fill, "right", fmt="#,##0", border=True)

    # Manpower / section assignment rows (from RA data, up to 5 rows)
    ra_rows = summary["ra_rows"]
    manpower = []
    for staff, activity, section_val, notes in ra_rows[:5]:
        manpower.append((staff, "", section_val, notes))
    while len(manpower) < 5:
        manpower.append(("", "", "", ""))
    for k, (sup, att, sec, credit) in enumerate(manpower):
        r = 11 + k
        fill = zebra[k % 4]
        put(r, 6, sup, body_font, fill, "left", border=True)
        put(r, 7, att, body_font, fill, "left", border=True)
        put(r, 8, sec, body_font, fill, "center", border=True)
        put(r, 9, credit, body_font, fill, "center", fmt="#,##0", border=True)

    # TOTAL row + summary
    for c, text in ((2, "TOTAL ROOM COST / KAMAR"),):
        put(15, c, text, total_font, TOTAL_FILL, "left", border=True)
    put(15, 3, "=IF(COUNT(C11:C14)<4,"",SUM(C11:C14))", total_font, TOTAL_FILL, "right", fmt="#,##0", border=True)
    put(15, 4, "=IF(COUNT(D11:D14)<4,"",SUM(D11:D14))", total_font, TOTAL_FILL, "right", fmt="#,##0", border=True)
    put(16, 6, "Jumlah Staff RA:", total_font, TOTAL_FILL, "left")
    put(16, 7, '=COUNTA(G11:G15)&" Orang"', total_font, TOTAL_FILL, "left")
    put(16, 8, "Total Credit:", total_font, TOTAL_FILL, "right")
    put(16, 9, "=COUNTA(I11:I15)", total_font, TOTAL_FILL, "center", fmt="#,##0")

    # ---- 2. DROP N GO LAUNDRY (rows 17-19) ----
    section(17, (2, 4), (6, 9), "2. DROP N GO LAUNDRY | HARI KEMARIN", "6. PROJECT RA | HARI INI")
    put(18, 2, "Rooms (Sold)", hdr_font, NAVY, "center")
    put(18, 3, "Laundry Cost (IDR)", hdr_font, NAVY, "right")
    put(18, 4, "Cost / Room (IDR)", hdr_font, NAVY, "right")
    for c, text, align in ((6, "Project / Room", "left"), (7, "Project / Activity", "left"), (8, "Section / Floor", "center"), (9, "Notes", "left")):
        put(18, c, text, hdr_font, NAVY, align)

    put(19, 2, f"=IFERROR({laundry_index('B')},\"\")", body_font, WHITE, "center", fmt="#,##0", border=True)
    put(19, 3, f"=IFERROR({laundry_index('C')},\"\")", body_font, WHITE, "right", fmt="#,##0", border=True)
    put(19, 4, f"=IFERROR({laundry_index('D')},\"\")", body_font, WHITE, "right", fmt="#,##0", border=True)

    # ---- 3. SR BUDGET (rows 21-26) ----
    section(21, (2, 4), None, "3. SR BUDGET | MTD", "")
    merge(22, 2, 22, 3)
    put(22, 2, "Deskripsi Budget", hdr_font, NAVY, "left")
    put(22, 4, "Nilai / Persentase", hdr_font, NAVY, "right")

    budget_rows = [
        ("Budget Bulan Ini (IDR)", budget if budget is not None else "Belum diatur", WHITE, "#,##0", False),
        ("Actual SR (MTD) (IDR)", f"=SUM('SR Total MTD'!$D$5:$D${sr_last_row})", ZEBRA, "#,##0", False),
        ("Utilisasi Budget (%)", '=IFERROR(D24/D23,"")', TOTAL_FILL, "0.0%", True),
        ("Sisa Budget (IDR)", '=IFERROR(D23-D24,"")', TOTAL_FILL, "#,##0", True),
    ]
    for k, (desc, value, fill, fmt, bold) in enumerate(budget_rows):
        r = 23 + k
        merge(r, 2, r, 3)
        put(r, 2, desc, total_font if bold else body_font, fill, "left", border=True)
        put(r, 4, value, total_font if bold else body_font, fill, "right", fmt=fmt, border=True)

    # ---- 4. REMARK (rows 28-34) ----
    merge(28, 2, 28, 4)
    put(28, 2, "4. REMARK / FOLLOW UP", sec_font, NAVY, "left")
    merge(29, 2, 34, 4)
    put(29, 2, summary["remark"], body_font, AMBER, "left", wrap=True, border=True)

    # ================= RIGHT PANEL =================
    # ---- 5/6/7 headers + data (interleaved above) ----
    # Project RA rows (rows 19-26 right panel)
    ra_pad = ra_rows[:8]
    while len(ra_pad) < 8:
        ra_pad.append(("", "", "", ""))
    ra_fill = [WHITE, ZEBRA] * 4
    for k, (staff, activity, sec, notes) in enumerate(ra_pad):
        r = 19 + k
        fill = ra_fill[k % 8]
        put(r, 6, staff, body_font, fill, "left", border=True)
        put(r, 7, activity, body_font, fill, "left", border=True)
        put(r, 8, sec, body_font, fill, "center", border=True)
        put(r, 9, notes, body_font, fill, "left", border=True)
    # Shorten rows 20 (spacer-like in reference)
    ws.row_dimensions[20].height = 10

    # ---- 7. PROJECT PUBLIC AREA (rows 28-34 right) ----
    merge(28, 6, 28, 9)
    put(28, 6, "7. PROJECT PUBLIC AREA | HARI INI", sec_font, TEAL, "left")
    for c, text, align in ((6, "Project / Area", "left"), (7, "Description", "left"), (8, "Unit", "center"), (9, "Notes", "left")):
        put(29, c, text, hdr_font, NAVY, align)
    pa_rows = summary["pa_rows"]
    pa_pad = pa_rows[:5]
    while len(pa_pad) < 5:
        pa_pad.append(("", "", "", ""))
    pa_fill = [WHITE, ZEBRA] * 3
    for k, (area, desc, unit, notes) in enumerate(pa_pad):
        r = 30 + k
        fill = pa_fill[k % 6]
        put(r, 6, area, body_font, fill, "left", border=True)
        put(r, 7, desc, body_font, fill, "left", border=True)
        put(r, 8, unit, body_font, fill, "center", border=True)
        put(r, 9, notes, body_font, fill, "left", border=True)

    # ---- Column widths / row heights / print area ----
    widths = {"A": 2.5, "B": 25, "C": 18, "D": 18, "E": 3, "F": 24, "G": 22, "H": 15, "I": 22}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    heights = {2: 26, 3: 18, 5: 18, 6: 24, 7: 18, 9: 22, 10: 22, 11: 20, 12: 20, 13: 20, 14: 20, 15: 22, 16: 22, 17: 22, 18: 22, 19: 22, 21: 22, 22: 22, 23: 21, 24: 21, 25: 21, 26: 21, 28: 22, 29: 22, 30: 21, 31: 21, 32: 21, 33: 21, 34: 21}
    for r, h in heights.items():
        ws.row_dimensions[r].height = h
    ws.print_area = "A1:I54"
