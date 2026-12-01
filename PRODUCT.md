# Product

<!-- impeccable:product-schema 1 -->

## Platform

web

## Users

Hotel Room Division and Housekeeping operations staff and finance/accounting staff. They use the app to enter and reconcile daily and monthly operating costs, review warehouse Stock Request activity, and prepare reports.

## Product Purpose

A local Streamlit application for hotel expense reconciliation and housekeeping operations. Success means users can reconcile their source workbooks and SR records, track daily room costs, and produce usable Excel reports while keeping the workflow local.

## Positioning

No distinct market-positioning claim has been confirmed. Do not invent one.

## Operating Context

Users work with monthly Detail Trial Balance, Income Statement, Store Consumption, Bonvivo and Drop N Go laundry workbooks, and warehouse Stock Request PDFs. The app combines these with daily room-cost and manual briefing inputs, then presents analysis and exports Excel workbooks. The UI includes Indonesian labels and hotel-specific operational terminology.

## Capabilities and Constraints

- The application is a local Streamlit app; preserve its local operating model and privacy/offline constraints.
- Daily room costs, guest laundry, and manual briefing records are stored in local SQLite.
- Imported and exported Excel workbooks, including the user's existing templates and formulas, are operational interfaces and must remain compatible.
- Preserve Indonesian labels and established hotel terminology.
- The app supports monthly expense reconciliation, warehouse SR categorization, daily room-cost calculation, and morning-briefing exports.
- Do not add a remote service, cloud dependency, or invented product claim without confirmation.

## Evidence on Hand

- `README.md` documents the current workflows, workbook inputs, local SQLite storage, and Excel exports.
- `tests/test_core.py` contains parser, reconciliation, persistence, and export tests.
- No customer testimonials, external benchmarks, or approved competitive claims are documented.

## Product Principles

- Keep operational data local.
- Preserve source workbook and template compatibility.
- Use hotel operations terminology accurately.
- Make reconciliation and daily cost results dependable and traceable.