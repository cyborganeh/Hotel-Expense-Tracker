"""Unit tests for Business Review Slide Maker (parsers, storage, PPTX generator)."""
from io import BytesIO
import pandas as pd
import pytest
from pptx import Presentation

import br_exporter
import br_parser
from data.storage import (
    load_all_business_review_sections,
    load_business_review_section,
    save_business_review_section,
)


class _DummyUpload:
    def __init__(self, name: str, data: bytes):
        self.name = name
        self._data = data
        self.size = len(data)

    def getvalue(self) -> bytes:
        return self._data


class TestBusinessReviewParsers:
    def test_parse_ra_productivity_vertical_csv(self):
        csv_text = (
            "MONTHLY SCHEDULE - HOUSEKEEPING,,,RA,,4,5\n"
            "Date,Day,RA,Credit,R.Avail,OCC,RS\n"
            "1,Thu,4,24,121,79.34,96\n"
            "2,Fri,5,22.4,121,92.56,112\n"
            "3,Sat,5,20,121,82.65,100\n"
        ).encode("utf-8")
        res = br_parser.parse_ra_productivity(_DummyUpload("ra.csv", csv_text))
        assert res["days_count"] == 3
        assert res["total_rs"] == 308
        assert res["avg_credit"] == 22.1
        assert res["daily_df"]["RA"].tolist() == [4, 5, 5]

    def test_parse_ra_productivity_horizontal_fallback(self):
        csv_text = (
            "MONTHLY SCHEDULE - HOUSEKEEPING,,,RA,,4,5,3\n"
            "2026-10-01,,,Credit,,24,22.4,15.6666667\n"
            ",,,R.Avail,,121,121,120\n"
            ",,,OCC,,79.34,92.56,39.17\n"
            ",,,RS,,96,112,47\n"
            "NO,DEPT,NAME,POSITION,Section,1,2,3\n"
            ",,,,,Thu,Fri,Sat\n"
        ).encode("utf-8")
        res = br_parser.parse_ra_productivity(_DummyUpload("ra_horiz.csv", csv_text))
        assert res["days_count"] == 3
        assert res["daily_df"]["Date"].tolist() == [1, 2, 3]
        assert res["daily_df"]["Day"].tolist() == ["Thu", "Fri", "Sat"]
        assert res["total_rs"] == 255

    def test_parse_guest_laundry_mom_csv(self):
        csv_text = (
            "GUEST LAUNDRY 2026,,,,,,,\n"
            "NO,MONTH,BUDGET,REVENUE,COST,VARIANCE,COST %,REVENUE % BUDGET\n"
            "1,JAN,1752909,1598000,715000,-154909,0.4474,0.9116\n"
            "9,SEP,3800000,4322597,1538500,522597,0.3559,1.1375\n"
            "10,OCT,3800000,5040416,1691000,1240416,0.3355,1.3264\n"
            ",TOTAL YTD,9352909,10961013,3944500,1608104,0.3599,1.1719\n"
        ).encode("utf-8")
        res = br_parser.parse_guest_laundry_mom(_DummyUpload("gl.csv", csv_text))
        df = res["monthly_df"]
        assert df["MONTH"].tolist() == ["JAN", "SEP", "OCT"]
        assert res["ytd"]["BUDGET"] == 9352909.0
        assert res["ytd"]["REVENUE"] == 10961013.0
        assert res["ytd"]["COST"] == 3944500.0
        assert df.iloc[2]["COST_PCT"] == pytest.approx(33.55, abs=0.01)
        assert df.iloc[2]["REV_PCT_BUDGET"] == pytest.approx(132.64, abs=0.01)


class TestBusinessReviewStorageAndLinen:
    def test_sqlite_round_trip(self, tmp_path):
        sdir = str(tmp_path)
        save_business_review_section("2026-10", "comparatives", {"hotel_name": "Hotel Santika Depok", "prev_ra_avg": 21.4}, storage_dir=sdir)
        save_business_review_section("2026-10", "action_plan", [{"No": 1, "Item": "Test", "Target": 10, "Actual": 4}], storage_dir=sdir)

        loaded = load_business_review_section("2026-10", "comparatives", storage_dir=sdir)
        assert loaded["prev_ra_avg"] == 21.4
        all_sec = load_all_business_review_sections("2026-10", storage_dir=sdir)
        assert set(all_sec.keys()) == {"comparatives", "action_plan"}

    def test_recalculate_linen_df(self):
        df = pd.DataFrame([
            {
                "No": 1, "Item Name": "BATH SHEET", "Size": "86 x 172 cm",
                "Standard Setup": 24, "Ideal Par Factor": 3.0, "Last Inventory": 58,
                "Rooms 25": 8, "Rooms 26": 6, "Rooms 27": 8,
                "Pantry 25": 17, "Pantry 26": 4, "Pantry 27": 0,
                "Linen Kotor": 5, "Linen Store": 9, "Spoting": 0, "OO": 1,
                "Disumbangkan": 0, "Hilang": 0, "Price": 175000, "Specification": "",
            }
        ])
        out = br_exporter.recalculate_linen_df(df)
        assert out.iloc[0]["Ideal Par"] == 72
        assert out.iloc[0]["Stock On Hand"] == 58
        assert out.iloc[0]["Variance"] == 0
        assert out.iloc[0]["Need To Order"] == -14
        assert out.iloc[0]["Asumsi Cost"] == -2450000.0
        assert out.iloc[0]["Remarks"] == "Order"


class TestBusinessReviewPptxExporter:
    def test_generate_full_14_slides(self):
        payload = {
            "hotel_name": "Hotel Santika Depok",
            "cur_month_label": "October 2026",
            "prev_month_label": "September 2026",
            "room_division_df": pd.DataFrame([
                {"Description": "Other Expenses HK", "Actual": 0.0, "Actual_Ratio": 0.0, "Budget": 0.0, "Budget_Ratio": 0.0, "Variance": 0.0, "Variance_Ratio": 0.0, "Is_Header": True, "Is_Total": False},
                {"Description": "Guest Supplies", "Actual": 38683877.0, "Actual_Ratio": 2.64, "Budget": 50094815.0, "Budget_Ratio": 3.30, "Variance": -11410938.0, "Variance_Ratio": -22.78, "Is_Header": False, "Is_Total": False},
            ]),
            "laundry_is_df": pd.DataFrame([
                {"Description": "Guest Laundry", "Actual": 5040416.0, "Actual_Ratio": 100.0, "Budget": 3800000.0, "Budget_Ratio": 100.0, "Variance": 1240416.0, "Variance_Ratio": 32.64, "Is_Header": False, "Is_Total": False},
            ]),
            "hk_breakdown_items": [("Outsourcing Utilities", 94125257.0), ("Guest Supplies", 38683877.0)],
            "over_budget_rows": [
                {"row_type": "category", "Item_Name": "Uniforms"},
                {"row_type": "item", "Item_Name": "Uniform Jas Hod", "Qty": 2, "Unit": "Pcs", "Avg_Price": 700000, "Total_Spend": 1400000},
                {"row_type": "subtotal", "Total_Spend": 1400000},
            ],
            "cur_gs_stats": {"occ_pct": 85.12, "occ_rooms": 3176, "cost_per_room": 12180, "total_sr": 38683877},
            "prev_gs_stats": {"occ_pct": 74.77, "occ_rooms": 2671, "cost_per_room": 11060, "total_sr": 29541335},
            "cur_top10_gs": [{"Item_Name": "Cleo 330 Ml", "Total_Qty": 9480, "Unit": "Botol", "Avg_Unit_Price": 1469, "Total_Amount": 13926120}],
            "prev_top10_gs": [{"Item_Name": "Cleo 330 Ml", "Total_Qty": 7200, "Unit": "Botol", "Avg_Unit_Price": 1469, "Total_Amount": 10576800}],
            "sr_other_items": [{"Item_Name": "Plastik Sampah", "Category": "Cleaning Supplies", "Total_Qty": 46, "Unit": "Pack", "Avg_Unit_Price": 14500, "Total_Amount": 667000}],
            "sr_category_totals": {"Guest Supplies": 38683877, "Cleaning Supplies": 1556291, "Paper Supplies": 4090037, "Printing & Stationery": 227232},
            "ra_df": pd.DataFrame([{"Date": 1, "Day": "Thu", "RA": 4, "Credit": 24.0, "R_Avail": 121, "OCC": 79.34, "RS": 96}]),
            "avg_credit_cur": 22.6,
            "avg_credit_prev": 21.4,
            "laundry_cur_rev": 5040416,
            "laundry_cur_bud": 3800000,
            "laundry_cur_cost": 1691000,
            "laundry_last_month_rev": 4322597,
            "laundry_last_year_rev": 5087483,
            "laundry_insight": "October 2026 laundry revenue was 32.64% above budget.",
            "laundry_mom_df": pd.DataFrame([
                {"NO": 1, "MONTH": "JAN", "BUDGET": 1752909, "REVENUE": 1598000, "COST": 715000, "VARIANCE": -154909, "COST_PCT": 44.74, "REV_PCT_BUDGET": 91.16},
                {"NO": 10, "MONTH": "OCT", "BUDGET": 3800000, "REVENUE": 5040416, "COST": 1691000, "VARIANCE": 1240416, "COST_PCT": 33.55, "REV_PCT_BUDGET": 132.64},
            ]),
            "laundry_ytd": {"BUDGET": 5552909, "REVENUE": 6638416, "COST": 2406000, "VARIANCE": 1085507, "COST_PCT": 36.24, "REV_PCT_BUDGET": 119.55},
        }
        pptx_bytes = br_exporter.generate_business_review_pptx(payload)
        prs = Presentation(BytesIO(pptx_bytes))
        assert len(prs.slides) == 14
        # Cover text check
        cover_texts = [sh.text for sh in prs.slides[0].shapes if sh.has_text_frame]
        assert any("HOUSEKEEPING BUSINESS REVIEW" in t for t in cover_texts)
        assert any("October 2026" in t for t in cover_texts)
        # Slide 10 has a native chart + table
        assert any(sh.has_chart for sh in prs.slides[9].shapes)
        assert any(sh.has_table for sh in prs.slides[9].shapes)

    def test_generate_minimal_empty_payload_does_not_crash(self):
        pptx_bytes = br_exporter.generate_business_review_pptx({"cur_month_label": "November 2026"})
        prs = Presentation(BytesIO(pptx_bytes))
        assert len(prs.slides) == 14


class TestBusinessReviewConsistencyFixes:
    def test_extract_sr_metrics_excludes_non_sr_invoices_when_store_vouchers_exist(self):
        from views.business_review import _extract_sr_metrics

        reconciled = {
            "transactions": pd.DataFrame([
                {"Category": "Guest Supplies", "Item_Name": "Cleo 330 Ml", "Voucher_Ref": "GDC/OUT/001", "Qty": 100, "Unit": "Botol", "Unit_Price": 1500, "Amount": 150000},
                {"Category": "Printing & Stationery,Photo Copy, Postage & Stamp", "Item_Name": "Room Attendance", "Voucher_Ref": "GDC/OUT/002", "Qty": 1, "Unit": "Rim", "Unit_Price": 90000, "Amount": 90000},
                {"Category": "Printing & Stationery,Photo Copy, Postage & Stamp", "Item_Name": "Keyboard Laptop Lenovo", "Voucher_Ref": "INV-999", "Qty": 1, "Unit": "Unit", "Unit_Price": 750000, "Amount": 750000},
            ]),
            "category_summary": pd.DataFrame([
                {"Category": "Guest Supplies", "Actual": 150000},
                {"Category": "Printing & Stationery,Photo Copy, Postage & Stamp", "Actual": 840000},
            ]),
            "item_summary": pd.DataFrame(),
        }
        sr = _extract_sr_metrics(reconciled, occ_pct=85.0, occ_rooms=100)
        assert sr["cat_totals"]["Guest Supplies"] == 150000.0
        assert sr["cat_totals"]["Printing & Stationery"] == 90000.0
        assert [it["Item_Name"] for it in sr["other_items"]] == ["Room Attendance"]

    def test_parse_income_statement_for_br_filters_fo_and_keeps_hk_subtotal(self, tmp_path):
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "ROOM DIVISION"
        ws.append(["Account", "", "ACTUAL", "", "", "", "", "", "RATIO", "", "BUDGET", "", "RATIO", "", "VARIANCE", "", "RATIO"])
        ws.append(["Payroll & Rel. Exp. FO", "", None, "", "", "", "", "", None, "", None])
        ws.append(["Salaries & Wages FO", "", 50000000, "", "", "", "", "", 3.0, "", 48000000, "", 3.1, "", 2000000, "", 4.17])
        ws.append(["Payroll & Rel. Exp. HK", "", None, "", "", "", "", "", None, "", None])
        ws.append(["Salaries & Wages", "", 47373000, "", "", "", "", "", 3.24, "", 57217551, "", 3.77, "", -9844551, "", -17.21])
        ws.append(["", "", 112447390, "", "", "", "", "", 7.68, "", 117514328, "", 7.74, "", -5066938, "", -4.31])
        ws.append(["Total Payroll & Rel. Exp. Room Div.", "", 228259535, "", "", "", "", "", 15.59, "", 236645969, "", 15.59, "", -8386434, "", -3.54])
        ws.append(["Other Expenses HK", "", None])
        ws.append(["Guest Supplies", "", 38683877, "", "", "", "", "", 2.64, "", 50094815, "", 3.30, "", -11410938, "", -22.78])
        ws.append(["Total Other Expenses HK", "", 175619701, "", "", "", "", "", 11.99, "", 190001001, "", 12.52, "", -14381300, "", -7.57])
        p = tmp_path / "is.xlsx"
        wb.save(p)

        parsed = br_parser.parse_income_statement_for_br(str(p))
        rd = parsed["room_division"]
        descs = rd["Description"].tolist()
        assert "Salaries & Wages FO" not in descs
        assert "Salaries & Wages" in descs
        assert "" in descs  # blank-label HK Payroll subtotal captured
        assert "Total Payroll & Rel. Exp. Room Div." in descs
        assert "Total Other Expenses HK" in descs
        sw = rd[rd["Description"] == "Salaries & Wages"].iloc[0]
        assert sw["Budget_Ratio"] == 3.77
        assert sw["Variance"] == -9844551.0


class TestStartupPerformanceHelpers:
    def test_default_month_selection_picks_latest_month_with_dtb(self, tmp_path):
        from views.monthly_tracker import _default_month_selection

        sep_dir = tmp_path / "9.SEP"
        oct_dir = tmp_path / "10. OKT"
        nov_dir = tmp_path / "11. NOV"
        sep_dir.mkdir()
        oct_dir.mkdir()
        nov_dir.mkdir()
        (sep_dir / "09. Detail Trial Balance Sep 2026.xlsx").write_bytes(b"placeholder")
        (oct_dir / "10. Detail Trial Balance Okt 2026.xlsx").write_bytes(b"placeholder")
        # nov_dir intentionally has no DTB

        folders = {
            "September 2026": str(sep_dir),
            "October 2026": str(oct_dir),
            "November 2026": str(nov_dir),
        }
        assert _default_month_selection(folders) == ["October 2026"]
