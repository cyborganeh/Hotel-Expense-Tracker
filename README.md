# Hotel Expense Tracker & SR Separator

A Streamlit application and automation engine designed for Hotel Room Division and Housekeeping teams. It reconciles monthly General Ledger accounting data with warehouse issuing logs and vendor reports, tracks item-level spending against departmental budgets, and separates warehouse Stock Request (SR) PDFs into operational supply categories.

---

## Overview

The application streamlines hotel financial reconciliation across two primary workflows:

1. **Monthly Expense Tracker**
   - Reconciles **Detail Trial Balance (DTB)**, **Income Statement (MTD/YTD)**, **Store Consumption Reports**, and **Laundry Reports** (Bonvivo, Drop N Go).
   - Automatically enriches General Ledger transactions with item details, quantities, unit prices, and store requisition voucher numbers.
   - Compares actual expenditures against departmental budget lines, identifying cost drivers and variance statuses (*On Track*, *Under Budget*, *Over Budget*, *Unbudgeted*).
   - Normalizes spend and item usage by room sold (**Per-Room Ratios** tab) so months with different occupancy stay comparable: cost per room, budget per room, variance per room, and item quantity per 100 rooms. Room sold and occupancy are prefilled from saved daily room costs when the month label maps to a stored `YYYY-MM` key.
   - Tracks per-room spend across months (**Per-Room Trend**), flags items whose usage per 100 rooms jumped above their trailing 3-month average (**Usage Spike Alerts**), and reports a combined **CPOR** (ledger spend + utilities + linen laundry per room).
    - Loads data from discovered local month folders, individual Excel uploads, or **multiple ZIP archives**. ZIP archives are extracted into separate sandboxed directories and duplicate month labels are skipped with a warning.
    - Organizes analysis into monthly summary, executive dashboard, item totals, transaction drilldown, budget variance, per-room ratios, month-over-month comparison, and Excel export views.
   - Generates and exports comprehensive, multi-tab audit-ready Excel reports.

2. **Gudang Central SR Separator**
    - Ingests warehouse Store Request (SR) PDF vouchers from the local SR folder or from one or more uploaded PDFs.
   - Categorizes individual items into 4 operational supply categories:
     - 🧼 **Guest Supplies** (amenities, dental kits, bottled water, bath amenities, etc.)
     - 🧹 **Cleaning Supplies** (chemicals, trash bags, mops, sanitizers, gloves, etc.)
     - 🧻 **Paper Supplies** (facial tissues, toilet rolls, hand towels, laundry packaging bags, etc.)
     - 📄 **Print & Stationery** (guest comments, discrepancy slips, stationery, etc.)
    - Filters and searches the complete SR log, with a CSV download for the filtered results.
    - Generates a separated Excel workbook with a period summary, category breakdowns, and an all-items audit sheet.
  - Calculates **Daily Room Cost** from uploaded room nights, water, electricity, linen laundry, and SR vouchers.

## Using the Application

After starting the app, sign in with the password configured through `.streamlit/secrets.toml` or `HOTEL_APP_PASSWORD`. Use the sidebar to switch between **Monthly Expense Tracker** and **Stock Request (SR) Separator**.

In **Monthly Expense Tracker**, select a local month folder, upload a month’s Excel files, or upload ZIP archives containing month folders. The Detail Trial Balance (DTB) is required; the Income Statement and Consumption Report are optional. Review the monthly and per-room analyses, then download the full separated Excel workbook or individual category CSV files.

In **Stock Request (SR) Separator**, load PDFs from the configured SR folder or upload one or more PDFs. Review category summaries and the searchable, filterable SR log, export filtered rows as CSV, or download the full separated Excel workbook. The **Daily Room Cost** tab contains the daily operating-cost and morning-briefing workflows described below.

### Daily Room Cost

From the SR Separator, choose a calendar month and upload an `.xlsx` workbook with one row per date and these columns:

| Date | Occupancy (%) | Room Nights | Water | Electricity | Linen Laundry |
|---|---:|---:|---:|---:|---:|
| 2026-10-01 | 92.56 | 42 | 850000 | 320000 | 560000 |

`Occupancy (%)` is optional and is populated by the DSR importer. `Room Nights` must be a positive whole number. Expense columns are daily total amounts in IDR; enter `0` when a cost is zero. When an imported date already exists, confirm before replacing that date's saved values. Daily inputs are stored in the local SQLite database `hotel_data.sqlite3` under the room-cost storage directory. Existing monthly JSON files are imported automatically as a compatibility backup and are not deleted.

Existing October 2026 operational data can be copied into SQLite with `room_cost.migrate_existing_data_to_database(month, source_files)`. This imports saved daily room costs and archives non-empty rows from selected Excel workbooks. Imports are idempotent by file content hash. Source workbooks and legacy JSON files remain unchanged; the database is stored at `~/.hotel-expense-tracker/room_cost/hotel_data.sqlite3` by default.

Use **DSR** in the SR Separator to import the Daily Sales Report `.pdf`. The importer reads the report date plus `Room Sold` and `Room Occupancy` from the Room Statistic block so that day's occupancy and room sold are recorded; existing water, electricity, and laundry amounts are preserved when DSR rows are merged. Dates without utility/laundry amounts remain visibly incomplete until daily cost data is uploaded.

Use **Energy Cost** to import daily electricity and water from a workbook with `Tanggal`, `Penggunaan Listrik`, and `Penggunaan Air` columns. Day numbers such as `1` through `31` are interpreted in the selected month. When a date has no room-sold record yet, its imported utility values are saved while room nights remain blank; they are not treated as zero.

Use **SR Budget** to set the month's Stock Request (SR) allocation in IDR. The value is stored per month in the local SQLite database. It drives the SR budget utilization shown in the morning briefing, which compares actual MTD SR spend against the month's budget and its prorated (elapsed-days) pace.

Use **Laundry Reports** to upload both the Bonvivo and Drop N Go monthly workbooks together. Daily room-linen cost combines the `LINEN HK` detail from both reports, including Bonvivo regular, Spotting/OOO, and prewash charges; Linen FBS and invoice VAT are excluded. Drop N Go guest laundry is calculated separately from item quantities, prices, dates, and room columns, then saved as daily room count and cost. Replacing dates requires confirmation and leaves other manual briefing entries untouched.

In **Daily Room Cost**, use **Input Manual Harian** to enter or update a date without uploading a workbook. The form saves occupancy, room sold, water, electricity, linen, staff incharge, RA room credits, Drop N Go laundry, Public Area activities, and follow-up remarks to the local SQLite database. Existing values for the selected date are loaded for editing; saving replaces that date's manual entries and leaves other dates untouched.

Use **Download Morning Briefing Template (.xlsx)** to export the user's seven-sheet housekeeping workbook. The `Briefing` sheet is generated as a redesigned operational dashboard, while the six supporting sheets keep their template layout and are filled only where the application has a matching field:

1. `Briefing` — a generated two-panel operational dashboard with a KPI band showing the reference/operational dates, overnight occupancy, room sold, and MTD SR budget utilization. The left panel covers Room Cost, Drop N Go Laundry, SR Budget (monthly budget, actual MTD spend, utilization %, remaining budget), and follow-up remarks; the right panel covers Manpower/Section, Project RA credits, and Public Area project entries.
2. `SR Total MTD` — SR vouchers and cumulative month-to-date spend.
3. `Daily Linen Cost MTD` — daily linen and cumulative month-to-date cost.
4. `Guest Laundry MTD` — Drop N Go room count, daily cost, cost per room, and cumulative total.
5. `Daily PA` — daily Public Area activity log; filled manually in the workbook.
6. `PA Matrix` — the template's monthly Public Area task checklist.
7. `Room Cost MTD` — daily occupancy, room nights, SR allocation, utilities, and linen.

The briefing date defaults to yesterday in the selected month, or the month's last day when exporting a different month. Manual Room Attendant, incharge, follow-up, Drop N Go, and Public Area project data is filled for the corresponding date.

Water, electricity, and linen laundry are divided by that day's room nights. SR spend and room nights are accumulated month-to-date; the current SR-per-room rate is total MTD SR spend divided by MTD room nights. The latest MTD rate is applied retroactively to the saved dates in that MTD period. Missing daily dates and SR vouchers outside the selected month are reported. The daily and MTD breakdown is available in the view and the exported `Room Cost Daily` worksheet.

---

## Architectural Highlights

- **Dynamic Sheet & Header Detection:** Intelligently identifies Room Division / Housekeeping sheets (`HK`, `Guest Supplies`, `FO`, `Welcome Drink`, etc.) across single or multi-department workbooks, automatically skipping non-relevant department sheets and pivot summaries.
- **Defensive Column & Row Access:** Safely parses varying tabular layouts without `IndexError`, accommodating variable column counts and truncated trailing cells.
- **Typo-Tolerant Reconciliation:** Uses normalization and token-based matching to align accounting template description quirks (e.g., matching template typo `"Paper Suplies"` with standard `"Paper Supplies"`).
- **Multi-Source Ingestion:** Seamlessly processes local monthly directory trees, user-uploaded Excel workbooks, or multi-month ZIP packages.
- **Layered Architecture:**
  - `app.py`: Application shell, auth gating, session management, and routing.
  - `views/`: View modules (`monthly_tracker.py`, `sr_separator.py`).
  - `parser.py`: Ingestion logic for DTB, Income Statement, Consumption Reports, and Laundry workbooks.
  - `matcher.py`: 100% transaction enrichment and budget reconciliation engine.
  - `exporter.py`: Excel workbook generation using OpenPyXL with stylized formatting.
  - `sr_parser.py`: Regex- and keyword-driven PDF extraction for warehouse store requisitions.
  - `room_cost.py`: Daily Excel validation, MTD room-cost calculations, and room-cost workflows.
  - `briefing_template.py`: Fills the housekeeping morning-briefing Excel template.
  - `data/`: Month discovery, parsing, room-cost calculations, and local SQLite storage.
  - `ui/`: Authentication, security guardrails, formatting, and shared UI styles/assets.

---

## Quick Start

### 1. Environment & Dependencies

Requires **Python 3.10+** (Python 3.12 recommended).

```bash
# Clone the repository and navigate into it
git clone https://github.com/cyborganeh/Hotel-Expense-Tracker.git
cd Hotel-Expense-Tracker

# Create and activate virtual environment
python3 -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt
pip install pytest
```

### 2. Launch the Application

```bash
streamlit run app.py
```

Or using the convenience runner:

```bash
./run.sh
```

Open your browser at `http://localhost:8501`.

---

## CLI Usage: Standalone Expense Separation

For command-line automation, run `separate_expenses.py` to reconcile and generate the separated expense Excel workbook directly:

```bash
# Process a specific month folder
python separate_expenses.py "path/to/Business Review/8.AGUSTUS"

# Check script version
python separate_expenses.py --version
```

---

## Directory Setup & Environment Variables

The application automatically discovers month folders within default directories:
- `~/Documents/Business Review`
- `~/Business Review`
- Common Windows Documents paths

### Configurable Environment Variables:

| Variable | Description | Default |
|---|---|---|
| `HOTEL_DATA_DIR` | Custom root directory containing monthly folders | `~/Documents/Business Review` |
| `HOTEL_SR_DIR` | Custom root directory containing SR PDF files | `HOTEL_DATA_DIR/SR REPORT` |
| `HOTEL_ROOM_COST_DIR` | Separate directory for persisted daily room-cost inputs | `~/.hotel-expense-tracker/room_cost` |
| `HOTEL_APP_PASSWORD` | App login password (required — no fallback) | *none (fail closed)* |

### Expected Folder Structure:

```text
Business Review/
├── 6. JUNE/
├── 7. JULY/
├── 8. AGUSTUS/
│   ├── 08. Detail Trial Balance HSD Agustus 2026.xlsx
│   ├── 08. Income Statement Dept - Agustus 2026 (MTD).xlsx
│   ├── 08. Consumption Report Agustus 2026.xlsx
│   ├── BONVIVO AGUSTUS 2026.xlsx
│   └── DROP N GO AGUSTUS 2026.xlsx
├── 9. SEP/
└── SR REPORT/
    ├── SR-001.pdf
    └── SR-002.pdf
```

---

## Authentication & Security

- **Password Gate:** Authenticates access via `ui/auth.py`. Credentials are resolved in the following priority:
  1. `.streamlit/secrets.toml` under `[auth] password = "..."`
  2. Environment variable `HOTEL_APP_PASSWORD`
  If neither is set, the app refuses login (fails closed) — there is no built-in default password.
- **Path Sanitization:** File loaders reject traversal patterns, dangerous root directories, and unauthorized system access.
- **Upload Hardening:** Enforces strict MIME, size limits, and sanitization on uploaded files.

---

## Running Automated Tests

Run the complete test suite via `pytest`:

```bash
source .venv/bin/activate
pytest -v
```

The automated test suite verifies:
- Month folder and file discovery.
- Detail Trial Balance ingestion.
- Consumption report parsing with short rows, pivot tables, and multi-department workbooks.
- Budget vs. Actual reconciliation with category typo tolerances.
- Multi-tab Excel report generation and formatting.
- Daily room-cost Excel validation, MTD SR allocation, local persistence, and report export.
- CLI argument handling and version flags.

---

## Project Structure

```text
amazing-mendel/
├── app.py                  # Main Streamlit entrance and navigation
├── app_launcher.py         # Entry point for packaged desktop deployment
├── parser.py               # Excel financial parser (DTB, IS, Consumption, Laundry)
├── matcher.py              # Reconciliation and transaction enrichment engine
├── exporter.py             # Formatted Excel export generation
├── sr_parser.py            # Warehouse Store Request PDF parser and classifier
├── room_cost.py            # Daily Room Cost validation, persistence, and calculations
├── briefing_template.py    # Morning-briefing Excel template export
├── ui_components.py        # Shared Streamlit components
├── separate_expenses.py    # Command-line interface for batch processing
├── build_windows_exe.py    # PyInstaller script for standalone Windows builds
├── run.sh                  # Convenience bash script to run the Streamlit app
├── requirements.txt        # Python dependency manifest
├── pyproject.toml          # Project metadata and test configuration
├── CHANGELOG.md            # Release changelog
├── README.md               # Documentation and usage guide
├── data/
│   ├── calculator.py       # Per-room metrics, trends, CPOR, and usage alerts
│   ├── months.py           # Month folder discovery, caching, and data combination
│   ├── parsers.py          # Supporting data parsers
│   └── storage.py          # Local SQLite persistence
├── static/
│   └── hotel_bg.svg         # Login background artwork
├── ui/
│   ├── auth.py             # Authentication gating
│   ├── formatting.py       # Currency (IDR) and numeric presentation formatters
│   ├── hotel.png           # Hotel image asset
│   ├── security.py         # Path validation and file safety checks
│   └── styles/             # Light theme and metric-card styles
│       ├── light_mode.css
│       └── metric_cards.css
├── views/
│   ├── monthly_tracker.py  # Monthly expense tracker & reconciliation UI view
│   └── sr_separator.py     # Warehouse SR PDF separator UI view
└── tests/
    └── test_core.py        # Core unit tests (discovery, parsing, matching, export)
```

---

## License

Internal proprietary software developed for Hotel Room Division & Housekeeping accounting management.
