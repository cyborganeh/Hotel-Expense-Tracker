"""br_exporter.py - Santika Housekeeping Business Review (.pptx) Generator.

Generates a 14-slide 16:9 PowerPoint presentation matching the structure,
palette, and layout of 'BR October 26-HK.pptx'.
"""
import io
import math
import os
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt


ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "br_assets")
SLIDE_W = Inches(13.333333)
SLIDE_H = Inches(7.5)

# Santika Business Review Palette
OLIVE_DARK = RGBColor(0x3B, 0x41, 0x13)
LIME_ACCENT = RGBColor(0xB5, 0xD3, 0x35)
LIME_KPI = RGBColor(0xB2, 0xCB, 0x55)
SAGE_LIGHT = RGBColor(0xE4, 0xEC, 0xC2)
SAGE_MID = RGBColor(0xD3, 0xE0, 0xA0)
CARD_BG = RGBColor(0xF6, 0xF8, 0xEC)
ALT_ROW_BG = RGBColor(0xF8, 0xF9, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
MUTED_TEXT = RGBColor(0x7A, 0x7F, 0x6A)
TEXT_DARK = RGBColor(0x1F, 0x24, 0x1C)
POS_GREEN = RGBColor(0x1F, 0x7A, 0x3F)
NEG_RED = RGBColor(0xB4, 0x3A, 0x2F)
WARN_AMBER = RGBColor(0xA1, 0x62, 0x07)

CHART_PALETTE = [
    (91, 155, 213),
    (59, 65, 19),
    (181, 211, 53),
    (237, 125, 49),
    (112, 173, 71),
    (68, 114, 196),
    (255, 192, 0),
    (165, 165, 165),
    (158, 72, 14),
    (99, 99, 99),
]


# ---------------------------------------------------------------------------
# Default Manual Datasets (editable in UI, persisted per month in SQLite)
# ---------------------------------------------------------------------------

DEFAULT_LINEN_ITEMS: List[Dict[str, Any]] = [
    {"No": 1, "Item Name": "BATH SHEET", "Size": "86 x 172 cm", "Standard Setup": 24, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 175000, "Specification": ""},
    {"No": 2, "Item Name": "BATH TOWEL", "Size": "70 x 140 cm", "Standard Setup": 220, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 100000, "Specification": "100% cotton carded; Quality grade A; white; plain"},
    {"No": 3, "Item Name": "HAND TOWEL", "Size": "35 x 70 cm", "Standard Setup": 244, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 22500, "Specification": ""},
    {"No": 4, "Item Name": "FACE TOWEL", "Size": "30 x 30 cm", "Standard Setup": 24, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 25000, "Specification": ""},
    {"No": 5, "Item Name": "BATH MAT", "Size": "45 x 62 cm", "Standard Setup": 122, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 61500, "Specification": "100% cotton carded; Quality grade A; Grey; plain"},
    {"No": 6, "Item Name": "POOL TOWEL", "Size": "75 x 175 cm", "Standard Setup": 122, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 67000, "Specification": "100% cotton carded; Quality grade A; Brown; plain"},
    {"No": 7, "Item Name": "PILLOW CASE", "Size": "51 x 76 + Flap 15 cm", "Standard Setup": 488, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 42270, "Specification": "100% cotton - 300 TC; white; plain"},
    {"No": 8, "Item Name": "PILLOW PROTECTOR", "Size": "49 x 76 cm", "Standard Setup": 488, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 80000, "Specification": "Bahan jersey waterproof"},
    {"No": 9, "Item Name": "PILLOW POLYESTER", "Size": "51 x 76 cm", "Standard Setup": 244, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 100000, "Specification": "Softtouch fiber; 500 gr/m2"},
    {"No": 10, "Item Name": "PILLOW MICROFIBER", "Size": "51 x 76 cm", "Standard Setup": 244, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 150000, "Specification": ""},
    {"No": 11, "Item Name": "BOLSTER", "Size": "35 x 108 cm", "Standard Setup": 6, "Ideal Par Factor": 1.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 120000, "Specification": ""},
    {"No": 12, "Item Name": "BOLSTER CASE", "Size": "35 x 108 + Flap 15 cm", "Standard Setup": 6, "Ideal Par Factor": 1.5, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 40000, "Specification": "100% cotton - 200 TC; white; plain"},
    {"No": 13, "Item Name": "BED SHEET TWIN", "Size": "195 x 295 cm [RED]", "Standard Setup": 120, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 250000, "Specification": "80% cotton + 20% polyester - 300 TC; white; plain"},
    {"No": 14, "Item Name": "BED SHEET QUEEN", "Size": "275 x 295 cm [BLUE]", "Standard Setup": 50, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 314000, "Specification": "80% cotton + 20% polyester - 300 TC; white; plain"},
    {"No": 15, "Item Name": "BED SHEET KING", "Size": "295 x 295 cm [YELLOW]", "Standard Setup": 12, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 320000, "Specification": "80% cotton + 20% polyester - 300 TC; white; plain"},
    {"No": 16, "Item Name": "DUVET COVER TWIN", "Size": "180 x 240 + Flap 30 cm [RED]", "Standard Setup": 120, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 400700, "Specification": "100% cotton - 300 TC; white; plain"},
    {"No": 17, "Item Name": "DUVET COVER QUEEN", "Size": "260 x 240 + Flap 30 cm [BLUE]", "Standard Setup": 50, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 525000, "Specification": "100% cotton - 300 TC; white; plain"},
    {"No": 18, "Item Name": "DUVET COVER KING", "Size": "280 x 240 + Flap 30 cm [YELLOW]", "Standard Setup": 12, "Ideal Par Factor": 3.0, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 543000, "Specification": "100% cotton - 300 TC; white; plain"},
    {"No": 19, "Item Name": "DUVET INNER TWIN", "Size": "175 x 235 cm", "Standard Setup": 120, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 310000, "Specification": "Softtouch fiber; 500 gr/m2"},
    {"No": 20, "Item Name": "DUVET INNER QUEEN", "Size": "255 x 235 cm", "Standard Setup": 50, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 350000, "Specification": "Softtouch fiber; 500 gr/m2"},
    {"No": 21, "Item Name": "DUVET INNER KING", "Size": "275 x 235 cm", "Standard Setup": 12, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 390000, "Specification": "Softtouch fiber; 500 gr/m2"},
    {"No": 22, "Item Name": "MATRAS PROTECTOR TWIN", "Size": "100 x 200 cm", "Standard Setup": 120, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 140000, "Specification": "Softtouch fiber; 220 gr/m2"},
    {"No": 23, "Item Name": "MATTRAS PROTECTOR QUEEN", "Size": "180 x 200 cm", "Standard Setup": 50, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 225000, "Specification": "Softtouch fiber; 220 gr/m2"},
    {"No": 24, "Item Name": "MATTRAS PROTECTOR KING", "Size": "200 x 200 cm", "Standard Setup": 12, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 295000, "Specification": "Softtouch fiber; 220 gr/m2"},
    {"No": 25, "Item Name": "SHOWER CURTAIN", "Size": "", "Standard Setup": 122, "Ideal Par Factor": 1.1, "Last Inventory": 0, "Rooms 25": 0, "Rooms 26": 0, "Rooms 27": 0, "Pantry 25": 0, "Pantry 26": 0, "Pantry 27": 0, "Linen Kotor": 0, "Linen Store": 0, "Spoting": 0, "OO": 0, "Disumbangkan": 0, "Hilang": 0, "Price": 200000, "Specification": "Bahan waterproof"},
]

DEFAULT_PA_PROJECTS: List[Dict[str, Any]] = [
    {"No": 1, "Area": "Basement", "Description": "Brushing locker, corridor basement, EDR & shower room", "Target": 4, "Actual": 4, "Dates / Shift": "", "Status": "Completed"},
    {"No": 2, "Area": "Lt 1 (Lobby)", "Description": "Glass cleaning lobby Lt 1 (luar & dalam) & washing GF Pandawa", "Target": 4, "Actual": 4, "Dates / Shift": "", "Status": "Completed"},
    {"No": 3, "Area": "Guest Lift", "Description": "Kristalisasi guest lift & polish pintu lift Lt 27 - Basement", "Target": 5, "Actual": 1, "Dates / Shift": "", "Status": "In Progress"},
    {"No": 4, "Area": "Lt 2 (Yudhistira)", "Description": "Washing Foyer Yudhistira & Shampooing Karpet Yudhistira & Pandawa", "Target": 7, "Actual": 7, "Dates / Shift": "", "Status": "Completed"},
]

DEFAULT_REALIZATION_ITEMS: List[Dict[str, Any]] = [
    {"No": 1, "Item": "Bed Rotasi", "Target": 122, "Actual": 122},
    {"No": 2, "Item": "Cleaning Headboard & Cover Side Lamp", "Target": 122, "Actual": 122},
    {"No": 3, "Item": "GC Bathroom (continue every month)", "Target": 30, "Actual": 15},
    {"No": 4, "Item": "Cleaning Bed Side Lamp, desk lamp and standing lamp", "Target": 122, "Actual": 122},
    {"No": 5, "Item": "Shampoing Karpet Yudhistira & Pandawa", "Target": 7, "Actual": 7},
    {"No": 6, "Item": "Glass Cleaning Kaca Lobby", "Target": 4, "Actual": 4},
]

DEFAULT_ACTION_PLAN_ITEMS: List[Dict[str, Any]] = [
    {"No": 1, "Item": "Cleaning Minibar", "Target": 53, "Actual": 0},
    {"No": 2, "Item": "Shampooing single sofa", "Target": 61, "Actual": 0},
    {"No": 3, "Item": "GC Bathroom (continue every month)", "Target": 30, "Actual": 0},
    {"No": 4, "Item": "Cleaning Corner to corner, undertable", "Target": 122, "Actual": 0},
    {"No": 5, "Item": "Shampoing Sofa lobby and pandawa", "Target": 10, "Actual": 0},
    {"No": 6, "Item": "Kristalisasi Guest lift and counter", "Target": 5, "Actual": 0},
]


def recalculate_linen_df(df: pd.DataFrame) -> pd.DataFrame:
    """Recompute calculated columns for Slide 11 Inventory Linen from raw counts."""
    if df.empty:
        return df.copy()
    out = df.copy()
    num_cols = [
        "Standard Setup", "Ideal Par Factor", "Last Inventory",
        "Rooms 25", "Rooms 26", "Rooms 27",
        "Pantry 25", "Pantry 26", "Pantry 27",
        "Linen Kotor", "Linen Store", "Spoting", "OO",
        "Disumbangkan", "Hilang", "Price",
    ]
    for col in num_cols:
        if col not in out.columns:
            out[col] = 0
        out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0)

    out["Ideal Par"] = (out["Standard Setup"] * out["Ideal Par Factor"]).round(0).astype(int)
    out["Stock On Hand"] = (
        out["Rooms 25"] + out["Rooms 26"] + out["Rooms 27"]
        + out["Pantry 25"] + out["Pantry 26"] + out["Pantry 27"]
        + out["Linen Kotor"] + out["Linen Store"] + out["Spoting"] + out["OO"]
    ).astype(int)
    out["Variance"] = (out["Stock On Hand"] - out["Last Inventory"]).astype(int)
    out["Par Stock On Hand"] = out.apply(
        lambda r: round(r["Stock On Hand"] / r["Standard Setup"], 2) if r["Standard Setup"] > 0 else 0.0,
        axis=1,
    )
    out["Need To Order"] = (out["Stock On Hand"] - out["Ideal Par"]).astype(int)

    def _remarks(r) -> str:
        need = r["Need To Order"]
        par_soh = r["Par Stock On Hand"]
        if need >= 0:
            return "No order needed"
        if par_soh < 1.0:
            return "Order immediately"
        if par_soh < 2.0:
            return "Order soon"
        return "Order"

    out["Remarks"] = out.apply(_remarks, axis=1)
    out["Asumsi Cost"] = (out["Need To Order"] * out["Price"]).astype(float)
    return out


# ---------------------------------------------------------------------------
# Formatting Helpers
# ---------------------------------------------------------------------------

def _fmt_num(val: Any, decimals: int = 0) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    try:
        num = float(val)
    except (TypeError, ValueError):
        return str(val)
    if decimals == 0:
        return f"{num:,.0f}"
    return f"{num:,.{decimals}f}"


def _fmt_rp(val: Any) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return "Rp 0"
    num = float(val)
    if num < 0:
        return f"Rp ({abs(num):,.0f})"
    return f"Rp {num:,.0f}"


def _fmt_signed_pct(val: Any, decimals: int = 1) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return "0.0%"
    num = float(val)
    sign = "+" if num > 0 else ""
    return f"{sign}{num:.{decimals}f}%"


def _set_cell_border(cell, border_color: str = "D4DACB", width_pt: float = 0.5) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w_emu = int(width_pt * 12700)
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        existing = tcPr.find(qn(f"a:{edge}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = parse_xml(
            f'<a:{edge} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            f'w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{border_color}"/></a:solidFill>'
            f'</a:{edge}>'
        )
        tcPr.append(ln)


def _style_cell(
    cell,
    text: str,
    *,
    font_size: float = 9.0,
    bold: bool = False,
    color: RGBColor = TEXT_DARK,
    bg: Optional[RGBColor] = None,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    font_name: str = "Arial",
    border_color: str = "D6DDD0",
    pad_lr: float = 0.04,
    pad_tb: float = 0.02,
) -> None:
    cell.vertical_anchor = valign
    cell.margin_left = Inches(pad_lr)
    cell.margin_right = Inches(pad_lr)
    cell.margin_top = Inches(pad_tb)
    cell.margin_bottom = Inches(pad_tb)
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    else:
        cell.fill.background()

    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.text = str(text)
    for run in p.runs:
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color
    _set_cell_border(cell, border_color=border_color)


def _add_slide(prs: Presentation, bg_filename: Optional[str], title: Optional[str] = None):
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    if bg_filename:
        bg_path = os.path.join(ASSETS_DIR, bg_filename)
        if os.path.exists(bg_path):
            slide.shapes.add_picture(bg_path, Inches(0), Inches(0), width=SLIDE_W, height=SLIDE_H)
    if title:
        tb = slide.shapes.add_textbox(Inches(0.85), Inches(0.22), Inches(11.0), Inches(0.60))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        run = p.runs[0]
        run.font.name = "Arial"
        run.font.size = Pt(26)
        run.font.bold = True
        run.font.color.rgb = OLIVE_DARK
    return slide


def _add_empty_notice(slide, msg: str) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(2.4), Inches(11.3), Inches(1.4))
    box.fill.solid()
    box.fill.fore_color.rgb = CARD_BG
    box.line.color.rgb = SAGE_MID
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = msg
    r = p.runs[0]
    r.font.name = "Arial"
    r.font.size = Pt(13)
    r.font.color.rgb = MUTED_TEXT


def _render_hk_donut_png(items: Sequence[Tuple[str, float]]) -> io.BytesIO:
    """Render a crisp high-DPI donut chart with dark readable labels via Pillow."""
    w, h = 1120, 920
    img = Image.new("RGBA", (w, h), (241, 241, 241, 255))
    draw = ImageDraw.Draw(img)

    valid = [(str(name), float(val)) for name, val in items if val and float(val) > 0]
    valid.sort(key=lambda x: x[1], reverse=True)
    total = sum(v for _, v in valid)

    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    font_bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    try:
        f_title = ImageFont.truetype(font_bold_path, 28)
        f_lbl = ImageFont.truetype(font_bold_path, 20)
        f_sub = ImageFont.truetype(font_path, 19)
    except OSError:
        f_title = ImageFont.load_default()
        f_lbl = f_title
        f_sub = f_title

    draw.text((30, 20), "HK Expense Composition", fill=(59, 65, 19, 255), font=f_title)

    if total <= 0:
        draw.text((120, 420), "No expense breakdown available", fill=(122, 127, 106, 255), font=f_lbl)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        return buf

    # Keep top 8 slices + group remainder into Others so legend never overflows
    top = valid[:8]
    if len(valid) > 8:
        others_val = sum(v for _, v in valid[8:])
        if others_val > 0:
            top.append(("Others", others_val))

    cx, cy, r_out, r_in = 300, 450, 220, 110
    bbox = [cx - r_out, cy - r_out, cx + r_out, cy + r_out]
    start_angle = -90.0
    for idx, (name, val) in enumerate(top):
        sweep = (val / total) * 360.0
        rgb = CHART_PALETTE[idx % len(CHART_PALETTE)]
        draw.pieslice(bbox, start=start_angle, end=start_angle + sweep, fill=rgb + (255,), outline=(241, 241, 241, 255), width=4)
        start_angle += sweep

    # Donut hole
    draw.ellipse([cx - r_in, cy - r_in, cx + r_in, cy + r_in], fill=(241, 241, 241, 255))
    center_txt = f"Rp {total / 1e6:.1f}M"
    draw.text((cx - 65, cy - 14), center_txt, fill=(59, 65, 19, 255), font=f_lbl)

    # Clean right-hand legend
    lx, ly = 565, 110
    for idx, (name, val) in enumerate(top):
        pct = (val / total) * 100.0
        rgb = CHART_PALETTE[idx % len(CHART_PALETTE)]
        draw.rectangle([lx, ly + 6, lx + 22, ly + 28], fill=rgb + (255,))
        short_name = name if len(name) <= 28 else name[:25] + "..."
        draw.text((lx + 34, ly + 2), short_name, fill=(31, 36, 28, 255), font=f_lbl)
        draw.text((lx + 34, ly + 30), f"{pct:.1f}%  (Rp {val:,.0f})", fill=(95, 102, 114, 255), font=f_sub)
        ly += 80

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


# ---------------------------------------------------------------------------
# Individual Slide Builders (1..14)
# ---------------------------------------------------------------------------

def _build_slide_1_cover(prs: Presentation, hotel_name: str, month_label: str) -> None:
    slide = _add_slide(prs, "cover_bg.jpg")
    specs = [
        (0.94, 4.56, 8.57, 0.43, hotel_name, 20, LIME_ACCENT),
        (0.94, 5.00, 8.57, 0.70, "HOUSEKEEPING BUSINESS REVIEW", 36, TEXT_DARK),
        (0.95, 5.83, 8.58, 0.36, f"Monthly Performance Report | {month_label}", 16, TEXT_DARK),
    ]
    for left, top, width, height, text, size, color in specs:
        tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        run = p.runs[0]
        run.font.name = "Arial"
        run.font.size = Pt(size)
        run.font.bold = True
        run.font.color.rgb = color


def _build_slide_2_other_expenses_hk(prs: Presentation, room_div_df: pd.DataFrame) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Other Expenses HK")
    if room_div_df is None or room_div_df.empty:
        _add_empty_notice(slide, "Income Statement Room Division belum tersedia untuk bulan ini.")
        return

    rows = room_div_df.to_dict(orient="records")
    # Cap height safely while adjusting font size if many rows
    n_rows = len(rows) + 1
    font_sz = 8.2 if n_rows <= 31 else max(6.5, 240.0 / n_rows)
    tbl_shape = slide.shapes.add_table(n_rows, 7, Inches(0.75), Inches(0.95), Inches(12.25), Inches(5.5))
    tbl = tbl_shape.table
    col_widths = [4.65, 1.55, 0.90, 1.55, 0.90, 1.55, 1.15]
    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    headers = ["", "ACTUAL AMOUNT", "RATIO", "BUDGET AMOUNT", "RATIO", "VARIANCE AMOUNT", "RATIO"]
    for c_i, h in enumerate(headers):
        _style_cell(
            tbl.cell(0, c_i), h,
            font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK,
            align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
        )

    for r_i, rec in enumerate(rows, start=1):
        is_hdr = bool(rec.get("Is_Header"))
        is_tot = bool(rec.get("Is_Total"))
        bg = SAGE_LIGHT if (is_hdr or is_tot) else (ALT_ROW_BG if r_i % 2 == 0 else WHITE)
        bold = is_hdr or is_tot

        desc = str(rec.get("Description", ""))
        if is_hdr:
            vals = [desc, "", "", "", "", "", ""]
        else:
            vals = [
                desc,
                _fmt_num(rec.get("Actual", 0.0), 0),
                _fmt_num(rec.get("Actual_Ratio", 0.0), 2),
                _fmt_num(rec.get("Budget", 0.0), 0),
                _fmt_num(rec.get("Budget_Ratio", 0.0), 2),
                _fmt_num(rec.get("Variance", 0.0), 0),
                _fmt_num(rec.get("Variance_Ratio", 0.0), 2),
            ]
        for c_i, val in enumerate(vals):
            txt_color = TEXT_DARK
            if c_i in (5, 6) and not is_hdr:
                v_num = float(rec.get("Variance", 0.0) or 0.0)
                if "profit" in desc.lower():
                    txt_color = POS_GREEN if v_num >= 0 else NEG_RED
                elif v_num > 0:
                    txt_color = NEG_RED
                elif v_num < 0:
                    txt_color = POS_GREEN
            _style_cell(
                tbl.cell(r_i, c_i), val,
                font_size=font_sz, bold=bold, color=txt_color, bg=bg,
                align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
                pad_tb=0.015,
            )


def _build_slide_3_laundry_and_donut(
    prs: Presentation,
    laundry_is_df: pd.DataFrame,
    hk_breakdown_items: Sequence[Tuple[str, float]],
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Other Expenses HK")

    # Left table: Laundry Dept P&L
    if laundry_is_df is not None and not laundry_is_df.empty:
        rows = laundry_is_df.to_dict(orient="records")
        tbl_shape = slide.shapes.add_table(len(rows) + 1, 7, Inches(0.75), Inches(1.05), Inches(7.35), Inches(4.55))
        tbl = tbl_shape.table
        col_widths = [2.45, 0.95, 0.60, 0.95, 0.60, 1.05, 0.75]
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

        headers = ["", "ACTUAL", "RATIO", "BUDGET", "RATIO", "VARIANCE", "RATIO"]
        for c_i, h in enumerate(headers):
            _style_cell(
                tbl.cell(0, c_i), h,
                font_size=9.5, bold=True, color=WHITE, bg=OLIVE_DARK,
                align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
            )
        for r_i, rec in enumerate(rows, start=1):
            is_hdr = bool(rec.get("Is_Header"))
            is_tot = bool(rec.get("Is_Total"))
            bg = SAGE_LIGHT if is_tot else (CARD_BG if is_hdr else (ALT_ROW_BG if r_i % 2 == 0 else WHITE))
            desc = str(rec.get("Description", ""))
            if is_hdr:
                vals = [desc, "", "", "", "", "", ""]
            else:
                vals = [
                    desc,
                    _fmt_num(rec.get("Actual", 0.0), 0),
                    _fmt_num(rec.get("Actual_Ratio", 0.0), 2),
                    _fmt_num(rec.get("Budget", 0.0), 0),
                    _fmt_num(rec.get("Budget_Ratio", 0.0), 2),
                    _fmt_num(rec.get("Variance", 0.0), 0),
                    _fmt_num(rec.get("Variance_Ratio", 0.0), 2),
                ]
            for c_i, val in enumerate(vals):
                _style_cell(
                    tbl.cell(r_i, c_i), val,
                    font_size=9.0, bold=(is_hdr or is_tot), color=TEXT_DARK, bg=bg,
                    align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
                )
    else:
        tb = slide.shapes.add_textbox(Inches(0.75), Inches(1.4), Inches(7.2), Inches(1.0))
        p = tb.text_frame.paragraphs[0]
        p.text = "Data Income Statement Laundry Dept belum tersedia."
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.color.rgb = MUTED_TEXT

    # Right chart: HK Expense composition donut
    donut_stream = _render_hk_donut_png(hk_breakdown_items)
    slide.shapes.add_picture(donut_stream, Inches(8.25), Inches(1.15), width=Inches(4.65), height=Inches(3.85))


def _build_slide_4_over_budget(prs: Presentation, over_budget_rows: List[Dict[str, Any]]) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Over Budget")
    if not over_budget_rows:
        _add_empty_notice(slide, "Tidak ada kategori Over Budget pada periode yang dipilih.")
        return

    # Cap total display rows if extremely large while preserving category subtotals
    display_rows = over_budget_rows[:34]
    n_rows = len(display_rows) + 1
    font_sz = 9.5 if n_rows <= 25 else max(7.2, 230.0 / n_rows)

    tbl_shape = slide.shapes.add_table(n_rows, 5, Inches(0.75), Inches(1.0), Inches(11.8), Inches(5.55))
    tbl = tbl_shape.table
    for i, w in enumerate([5.85, 1.35, 1.00, 1.80, 1.80]):
        tbl.columns[i].width = Inches(w)

    headers = ["Item Name", "Total Quantity", "Unit", "Avg Unit Price (IDR)", "Total Spend (IDR)"]
    for c_i, h in enumerate(headers):
        _style_cell(
            tbl.cell(0, c_i), h,
            font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK,
            align=PP_ALIGN.LEFT if c_i in (0, 2) else PP_ALIGN.RIGHT,
        )

    for r_i, row in enumerate(display_rows, start=1):
        rtype = row.get("row_type", "item")
        if rtype == "category":
            bg = SAGE_LIGHT
            vals = [row.get("Item_Name", ""), "", "", "", ""]
            bold = True
        elif rtype == "subtotal":
            bg = SAGE_MID
            vals = ["", "", "", "ITEMS SUB-TOTAL", _fmt_num(row.get("Total_Spend", 0.0), 0)]
            bold = True
        else:
            bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
            vals = [
                row.get("Item_Name", ""),
                _fmt_num(row.get("Qty", 0.0), 0),
                row.get("Unit", ""),
                _fmt_num(row.get("Avg_Price", 0.0), 0),
                _fmt_num(row.get("Total_Spend", 0.0), 0),
            ]
            bold = False
        for c_i, val in enumerate(vals):
            _style_cell(
                tbl.cell(r_i, c_i), val,
                font_size=font_sz, bold=bold, color=TEXT_DARK, bg=bg,
                align=PP_ALIGN.LEFT if c_i in (0, 2) else PP_ALIGN.RIGHT,
                pad_tb=0.015,
            )


def _build_slide_5_gs_mom_summary(
    prs: Presentation,
    cur_label: str,
    prev_label: str,
    cur_stats: Dict[str, float],
    prev_stats: Dict[str, float],
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Guest Supplies MOM Summary")

    def _delta(cur_v: float, prev_v: float) -> Tuple[float, float]:
        diff = cur_v - prev_v
        pct = (diff / prev_v * 100.0) if prev_v else 0.0
        return diff, pct

    occ_diff, occ_pct = _delta(cur_stats["occ_pct"], prev_stats["occ_pct"])
    rm_diff, rm_pct = _delta(cur_stats["occ_rooms"], prev_stats["occ_rooms"])
    cpr_diff, cpr_pct = _delta(cur_stats["cost_per_room"], prev_stats["cost_per_room"])
    sr_diff, sr_pct = _delta(cur_stats["total_sr"], prev_stats["total_sr"])

    prev_short = prev_label.split()[0][:3] + " " + prev_label.split()[-1] if prev_label else "Prev"

    kpis = [
        ("OCCUPANCY %", f"{cur_stats['occ_pct']:.2f}%", f"{_fmt_signed_pct(occ_pct)} vs {prev_short}", occ_diff >= 0),
        ("OCCUPIED ROOMS", _fmt_num(cur_stats["occ_rooms"], 0), f"{_fmt_signed_pct(rm_pct)} vs {prev_short}", rm_diff >= 0),
        ("COST PER OCCUPIED ROOM", _fmt_rp(cur_stats["cost_per_room"]), f"{_fmt_signed_pct(cpr_pct)} vs {prev_short}", cpr_diff <= 0),
        ("TOTAL SR", _fmt_rp(cur_stats["total_sr"]), f"{_fmt_signed_pct(sr_pct)} vs {prev_short}", sr_diff <= 0),
    ]
    x_positions = [0.85, 3.87, 6.88, 9.90]
    for x, (lbl, val, delta_txt, is_good) in zip(x_positions, kpis):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.10), Inches(2.75), Inches(1.55))
        card.fill.solid()
        card.fill.fore_color.rgb = CARD_BG
        card.line.color.rgb = SAGE_MID
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.14)
        tf.margin_top = Inches(0.18)

        p1 = tf.paragraphs[0]
        p1.text = lbl
        p1.runs[0].font.name = "Arial"
        p1.runs[0].font.size = Pt(10.5)
        p1.runs[0].font.bold = True
        p1.runs[0].font.color.rgb = MUTED_TEXT

        p2 = tf.add_paragraph()
        p2.space_before = Pt(6)
        p2.text = val
        p2.runs[0].font.name = "Arial"
        p2.runs[0].font.size = Pt(21)
        p2.runs[0].font.bold = True
        p2.runs[0].font.color.rgb = OLIVE_DARK

        p3 = tf.add_paragraph()
        p3.space_before = Pt(6)
        p3.text = delta_txt
        p3.runs[0].font.name = "Arial"
        p3.runs[0].font.size = Pt(10.5)
        p3.runs[0].font.bold = True
        p3.runs[0].font.color.rgb = POS_GREEN if is_good else NEG_RED

    # Comparison table
    tbl_shape = slide.shapes.add_table(5, 5, Inches(0.85), Inches(3.05), Inches(11.80), Inches(2.65))
    tbl = tbl_shape.table
    for i, w in enumerate([3.80, 2.15, 2.15, 2.00, 1.70]):
        tbl.columns[i].width = Inches(w)

    headers = ["Metric", prev_label or "Previous Month", cur_label, "Change", "MoM %"]
    for c_i, h in enumerate(headers):
        _style_cell(
            tbl.cell(0, c_i), h,
            font_size=12.5, bold=True, color=WHITE, bg=OLIVE_DARK,
            align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
        )

    table_rows = [
        ("Occupancy %", f"{prev_stats['occ_pct']:.2f}%", f"{cur_stats['occ_pct']:.2f}%", f"{occ_diff:+.2f}%", _fmt_signed_pct(occ_pct)),
        ("Occupied Rooms", _fmt_num(prev_stats["occ_rooms"], 0), _fmt_num(cur_stats["occ_rooms"], 0), f"{rm_diff:+,.0f}", _fmt_signed_pct(rm_pct)),
        ("Cost per Occupied Room (Rp)", _fmt_num(prev_stats["cost_per_room"], 0), _fmt_num(cur_stats["cost_per_room"], 0), f"{cpr_diff:+,.0f}", _fmt_signed_pct(cpr_pct)),
        ("Total SR - all guest supplies (Rp)", _fmt_num(prev_stats["total_sr"], 0), _fmt_num(cur_stats["total_sr"], 0), f"{sr_diff:+,.0f}", _fmt_signed_pct(sr_pct)),
    ]
    for r_i, row_vals in enumerate(table_rows, start=1):
        bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
        for c_i, val in enumerate(row_vals):
            _style_cell(
                tbl.cell(r_i, c_i), val,
                font_size=12.0, bold=(c_i == 0), color=TEXT_DARK, bg=bg,
                align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT,
            )


def _build_slide_6_top10_gs_mom(
    prs: Presentation,
    prev_label: str,
    cur_label: str,
    prev_stats: Dict[str, float],
    cur_stats: Dict[str, float],
    prev_top10: List[Dict[str, Any]],
    cur_top10: List[Dict[str, Any]],
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Top 10 Guest Supplies MOM")

    def _fill_block(start_row: int, tbl, label: str, stats: Dict[str, float], items: List[Dict[str, Any]]) -> None:
        # Row 0 of block: Month banner + header labels
        # Row 0 of block: Month banner + header labels
        tbl.cell(start_row, 0).merge(tbl.cell(start_row, 2))
        _style_cell(tbl.cell(start_row, 0), label, font_size=8.8, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, pad_tb=0.005)
        _style_cell(tbl.cell(start_row, 3), "Occupancy", font_size=8.0, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER, pad_tb=0.005)
        _style_cell(tbl.cell(start_row, 4), "Occupied Room", font_size=8.0, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER, pad_tb=0.005)
        tbl.cell(start_row, 5).merge(tbl.cell(start_row, 6))
        _style_cell(tbl.cell(start_row, 5), "Cost per Occupied Room", font_size=8.0, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER, pad_tb=0.005)

        # Row 1 of block: KPI values
        r1 = start_row + 1
        tbl.cell(r1, 0).merge(tbl.cell(r1, 2))
        _style_cell(tbl.cell(r1, 0), "", font_size=8.0, bg=WHITE, pad_tb=0.005)
        _style_cell(tbl.cell(r1, 3), f"{stats['occ_pct']:.2f} %", font_size=8.0, bold=True, bg=WHITE, align=PP_ALIGN.CENTER, pad_tb=0.005)
        _style_cell(tbl.cell(r1, 4), f"{_fmt_num(stats['occ_rooms'], 0)} Rooms", font_size=8.0, bold=True, bg=WHITE, align=PP_ALIGN.CENTER, pad_tb=0.005)
        tbl.cell(r1, 5).merge(tbl.cell(r1, 6))
        _style_cell(tbl.cell(r1, 5), _fmt_rp(stats["cost_per_room"]), font_size=8.0, bold=True, bg=WHITE, align=PP_ALIGN.CENTER, pad_tb=0.005)

        # Row 2 of block: Column headers
        r2 = start_row + 2
        cols = ["No", "Item Name", f"Qty {label}", "Unit", "Unit Price", f"Total {label}", "Ratio"]
        for c_i, h in enumerate(cols):
            _style_cell(
                tbl.cell(r2, c_i), h,
                font_size=8.0, bold=True, color=WHITE, bg=OLIVE_DARK,
                align=PP_ALIGN.CENTER if c_i in (0, 3) else (PP_ALIGN.LEFT if c_i == 1 else PP_ALIGN.RIGHT),
                pad_tb=0.005,
            )

        # 10 items
        occ_rooms = stats["occ_rooms"] if stats["occ_rooms"] > 0 else 0
        for idx in range(10):
            rr = start_row + 3 + idx
            bg = ALT_ROW_BG if idx % 2 == 1 else WHITE
            if idx < len(items):
                it = items[idx]
                qty = float(it.get("Total_Qty", 0.0) or 0.0)
                ratio = (qty / occ_rooms) if occ_rooms > 0 else 0.0
                vals = [
                    str(idx + 1),
                    str(it.get("Item_Name", "")),
                    _fmt_num(qty, 0),
                    str(it.get("Unit", "")),
                    _fmt_num(it.get("Avg_Unit_Price", 0.0), 0),
                    _fmt_num(it.get("Total_Amount", 0.0), 0),
                    f"{ratio:.2f}",
                ]
            else:
                vals = [str(idx + 1), "-", "", "", "", "", ""]
            for c_i, val in enumerate(vals):
                _style_cell(
                    tbl.cell(rr, c_i), val,
                    font_size=7.6, color=TEXT_DARK, bg=bg,
                    align=PP_ALIGN.CENTER if c_i in (0, 3) else (PP_ALIGN.LEFT if c_i == 1 else PP_ALIGN.RIGHT),
                    pad_tb=0.004,
                )

        # Total SR row
        rtot = start_row + 13
        tbl.cell(rtot, 0).merge(tbl.cell(rtot, 4))
        _style_cell(tbl.cell(rtot, 0), f"Total SR in {label}", font_size=8.0, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.RIGHT, pad_tb=0.005)
        _style_cell(tbl.cell(rtot, 5), _fmt_rp(stats["total_sr"]), font_size=8.0, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.RIGHT, pad_tb=0.005)
        _style_cell(tbl.cell(rtot, 6), "", font_size=8.0, bg=SAGE_LIGHT, pad_tb=0.005)

    tbl_shape = slide.shapes.add_table(29, 7, Inches(0.85), Inches(0.92), Inches(11.60), Inches(5.65))
    tbl = tbl_shape.table
    for i, w in enumerate([0.55, 3.65, 1.45, 0.90, 1.45, 2.40, 1.20]):
        tbl.columns[i].width = Inches(w)

    _fill_block(0, tbl, prev_label or "Previous Month", prev_stats, prev_top10)
    # Spacer row 14
    tbl.cell(14, 0).merge(tbl.cell(14, 6))
    _style_cell(tbl.cell(14, 0), "", font_size=6.0, bg=WHITE, border_color="F1F1F1")
    _fill_block(15, tbl, cur_label, cur_stats, cur_top10)


def _build_slide_7_sr_other_summary(
    prs: Presentation,
    cur_label: str,
    other_items: List[Dict[str, Any]],
    category_totals: Dict[str, float],
    occ_rooms: float,
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "SR Other Supplies & SR Summary")

    display_items = other_items[:20]
    n_rows = max(len(display_items), 1) + 2
    font_sz = 8.5 if n_rows <= 18 else max(7.0, 150.0 / n_rows)

    tbl_l = slide.shapes.add_table(n_rows, 7, Inches(0.75), Inches(1.00), Inches(7.70), Inches(5.40)).table
    for i, w in enumerate([0.45, 2.35, 1.50, 0.55, 0.70, 0.95, 1.20]):
        tbl_l.columns[i].width = Inches(w)

    for c_i, h in enumerate(["No", "Item", "Category", "Qty", "Unit", "Price", "Total Spend (IDR)"]):
        _style_cell(
            tbl_l.cell(0, c_i), h,
            font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK,
            align=PP_ALIGN.CENTER if c_i in (0, 4) else (PP_ALIGN.LEFT if c_i in (1, 2) else PP_ALIGN.RIGHT),
        )

    other_sum = 0.0
    if display_items:
        for idx, it in enumerate(display_items, start=1):
            bg = ALT_ROW_BG if idx % 2 == 0 else WHITE
            amt = float(it.get("Total_Amount", 0.0) or 0.0)
            other_sum += amt
            vals = [
                str(idx),
                str(it.get("Item_Name", "")),
                str(it.get("Category", "")),
                _fmt_num(it.get("Total_Qty", 0.0), 0),
                str(it.get("Unit", "")),
                _fmt_num(it.get("Avg_Unit_Price", 0.0), 0),
                _fmt_num(amt, 0),
            ]
            for c_i, val in enumerate(vals):
                _style_cell(
                    tbl_l.cell(idx, c_i), val,
                    font_size=font_sz, bg=bg,
                    align=PP_ALIGN.CENTER if c_i in (0, 4) else (PP_ALIGN.LEFT if c_i in (1, 2) else PP_ALIGN.RIGHT),
                    pad_tb=0.012,
                )
    else:
        tbl_l.cell(1, 0).merge(tbl_l.cell(1, 6))
        _style_cell(tbl_l.cell(1, 0), "Tidak ada item Cleaning / Paper / Printing SR", font_size=9.0, color=MUTED_TEXT, align=PP_ALIGN.CENTER)

    tot_r = n_rows - 1
    tbl_l.cell(tot_r, 0).merge(tbl_l.cell(tot_r, 5))
    _style_cell(tbl_l.cell(tot_r, 0), "Total", font_size=font_sz, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.RIGHT)
    _style_cell(tbl_l.cell(tot_r, 6), _fmt_num(other_sum, 0), font_size=font_sz, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.RIGHT)

    # Right summary table
    gs = float(category_totals.get("Guest Supplies", 0.0) or 0.0)
    cs = float(category_totals.get("Cleaning Supplies", 0.0) or 0.0)
    ps = float(category_totals.get("Paper Supplies", 0.0) or 0.0)
    pr = float(category_totals.get("Printing & Stationery", 0.0) or 0.0)
    total_sr = gs + cs + ps + pr
    cost_per_room = (total_sr / occ_rooms) if occ_rooms > 0 else 0.0

    tbl_r = slide.shapes.add_table(6, 2, Inches(8.75), Inches(1.20), Inches(3.95), Inches(3.35)).table
    tbl_r.columns[0].width = Inches(2.45)
    tbl_r.columns[1].width = Inches(1.50)

    summary_rows = [
        ("Guest Supplies", _fmt_rp(gs), False, CARD_BG),
        ("Cleaning Supplies", _fmt_rp(cs), False, WHITE),
        ("Paper Supplies", _fmt_rp(ps), False, CARD_BG),
        ("Printing & Stationery", _fmt_rp(pr), False, WHITE),
        (f"TOTAL SR IN {cur_label.upper()}", _fmt_rp(total_sr), True, SAGE_LIGHT),
        ("COST TOTAL SR PER OCCUPIED ROOM", _fmt_rp(cost_per_room), True, LIME_KPI),
    ]
    for r_i, (k, v, is_bold, bg) in enumerate(summary_rows):
        _style_cell(tbl_r.cell(r_i, 0), k, font_size=10.5, bold=is_bold, color=OLIVE_DARK if is_bold else TEXT_DARK, bg=bg)
        _style_cell(tbl_r.cell(r_i, 1), v, font_size=10.5, bold=is_bold, color=OLIVE_DARK if is_bold else TEXT_DARK, bg=bg, align=PP_ALIGN.RIGHT)


def _build_slide_8_ra_productivity(
    prs: Presentation,
    cur_label: str,
    prev_label: str,
    ra_df: pd.DataFrame,
    avg_credit_cur: float,
    avg_credit_prev: float,
) -> None:
    slide = _add_slide(prs, "content_bg.jpg")

    # Right title & summary boxes
    tb = slide.shapes.add_textbox(Inches(8.60), Inches(1.00), Inches(4.30), Inches(1.30))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = "Room Attendant"
    p1.runs[0].font.name = "Arial"
    p1.runs[0].font.size = Pt(28)
    p1.runs[0].font.bold = True
    p1.runs[0].font.color.rgb = OLIVE_DARK
    p2 = tf.add_paragraph()
    p2.text = "Productivity"
    p2.runs[0].font.name = "Arial"
    p2.runs[0].font.size = Pt(28)
    p2.runs[0].font.bold = True
    p2.runs[0].font.color.rgb = OLIVE_DARK

    t_cur = slide.shapes.add_table(1, 2, Inches(8.60), Inches(2.75), Inches(4.30), Inches(1.10)).table
    t_cur.columns[0].width = Inches(2.35)
    t_cur.columns[1].width = Inches(1.95)
    _style_cell(t_cur.cell(0, 0), f"AVERAGE RA / PRODUCTION {cur_label.upper()}", font_size=11.5, bold=True, color=OLIVE_DARK, bg=LIME_KPI)
    _style_cell(t_cur.cell(0, 1), f"{avg_credit_cur:.1f} ROOM/DAY/RA", font_size=14.5, bold=True, color=OLIVE_DARK, bg=LIME_KPI, align=PP_ALIGN.CENTER)

    t_prev = slide.shapes.add_table(1, 2, Inches(8.60), Inches(4.15), Inches(4.30), Inches(1.10)).table
    t_prev.columns[0].width = Inches(2.35)
    t_prev.columns[1].width = Inches(1.95)
    _style_cell(t_prev.cell(0, 0), (prev_label or "PREVIOUS MONTH").upper(), font_size=11.5, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT)
    _style_cell(t_prev.cell(0, 1), f"{avg_credit_prev:.1f} ROOM/DAY/RA", font_size=14.5, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER)

    if ra_df is None or ra_df.empty:
        _add_empty_notice(slide, "File MONTHLY SCHEDULE - HOUSEKEEPING belum diupload.")
        return

    rows = ra_df.to_dict(orient="records")
    n_rows = len(rows) + 2
    font_sz = 8.2 if n_rows <= 34 else 7.2
    tbl = slide.shapes.add_table(n_rows, 7, Inches(0.75), Inches(0.30), Inches(7.40), Inches(6.25)).table
    for i, w in enumerate([0.75, 0.85, 0.75, 1.15, 1.30, 1.30, 1.30]):
        tbl.columns[i].width = Inches(w)

    for c_i, h in enumerate(["Date", "Day", "RA", "Credit", "R.Avail", "OCC", "RS"]):
        _style_cell(tbl.cell(0, c_i), h, font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER)

    for r_i, rec in enumerate(rows, start=1):
        bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
        vals = [
            str(rec.get("Date", "")),
            str(rec.get("Day", "")),
            str(rec.get("RA", "")),
            f"{float(rec.get('Credit', 0.0)):.1f}",
            str(rec.get("R_Avail", "")),
            f"{float(rec.get('OCC', 0.0)):.2f}",
            str(rec.get("RS", "")),
        ]
        for c_i, val in enumerate(vals):
            _style_cell(
                tbl.cell(r_i, c_i), val,
                font_size=font_sz, bg=bg,
                align=PP_ALIGN.CENTER if c_i in (0, 1, 2) else PP_ALIGN.RIGHT,
                pad_tb=0.008,
            )

    tot_r = n_rows - 1
    tbl.cell(tot_r, 0).merge(tbl.cell(tot_r, 3))
    _style_cell(tbl.cell(tot_r, 0), "AVERAGE CREDIT ROOM", font_size=font_sz, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.RIGHT)
    tbl.cell(tot_r, 4).merge(tbl.cell(tot_r, 6))
    _style_cell(tbl.cell(tot_r, 4), f"{avg_credit_cur:.1f} ROOM/DAY/RA", font_size=font_sz, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER)


def _build_slide_9_guest_laundry_summary(
    prs: Presentation,
    cur_label: str,
    cur_rev: float,
    cur_bud: float,
    cur_cost: float,
    last_month_rev: float,
    last_year_rev: float,
    insight_text: str,
    cur_cost_bud: Optional[float] = None,
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Guest Laundry Summary")

    def _var_pct(a: float, b: float) -> float:
        return ((a - b) / b * 100.0) if b > 0 else 0.0

    vb = _var_pct(cur_rev, cur_bud)
    vlm = _var_pct(cur_rev, last_month_rev)
    vly = _var_pct(cur_rev, last_year_rev)

    tbl_top = slide.shapes.add_table(5, 8, Inches(0.85), Inches(1.00), Inches(11.60), Inches(2.90)).table
    for w_i, w in enumerate([1.45, 1.35, 1.35, 1.35, 1.55, 1.55, 1.50, 1.50]):
        tbl_top.columns[w_i].width = Inches(w)

    # Row 0 headers
    tbl_top.cell(0, 0).merge(tbl_top.cell(0, 3))
    _style_cell(tbl_top.cell(0, 0), f"Revenue : LAUNDRY  {cur_label}", font_size=11.0, bold=True, color=WHITE, bg=OLIVE_DARK)
    tbl_top.cell(0, 4).merge(tbl_top.cell(0, 7))
    _style_cell(tbl_top.cell(0, 4), "Revenue : LAUNDRY", font_size=11.0, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER)

    # Row 1 subheaders
    _style_cell(tbl_top.cell(1, 0), "", font_size=10.0, color=WHITE, bg=OLIVE_DARK)
    for c_i in (1, 2, 3):
        _style_cell(tbl_top.cell(1, c_i), "Variance", font_size=10.0, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER)
    for c_i in (4, 5, 6, 7):
        _style_cell(tbl_top.cell(1, c_i), "", font_size=10.0, bg=SAGE_LIGHT)

    # Row 2 column names
    r2_labels = ["Actual", "Budget", "Last Month", "Last Year", "BUDGET", "ACTUAL", "LAST YEAR", "LAST MONTH"]
    for c_i, lbl in enumerate(r2_labels):
        is_left = c_i < 4
        _style_cell(
            tbl_top.cell(2, c_i), lbl,
            font_size=10.5, bold=True,
            color=WHITE if is_left else OLIVE_DARK,
            bg=OLIVE_DARK if is_left else SAGE_LIGHT,
            align=PP_ALIGN.CENTER,
        )

    # Row 3 values
    r3_vals = [
        (_fmt_num(cur_rev, 0), TEXT_DARK),
        (_fmt_signed_pct(vb, 2), POS_GREEN if vb >= 0 else NEG_RED),
        (_fmt_signed_pct(vlm, 2), POS_GREEN if vlm >= 0 else NEG_RED),
        (_fmt_signed_pct(vly, 2), POS_GREEN if vly >= 0 else NEG_RED),
        (_fmt_num(cur_bud, 0), TEXT_DARK),
        (_fmt_num(cur_rev, 0), OLIVE_DARK),
        (_fmt_num(last_year_rev, 0), TEXT_DARK),
        (_fmt_num(last_month_rev, 0), TEXT_DARK),
    ]
    for c_i, (val, clr) in enumerate(r3_vals):
        _style_cell(tbl_top.cell(3, c_i), val, font_size=11.5, bold=True, color=clr, bg=WHITE, align=PP_ALIGN.CENTER)

    # Row 4 insight
    tbl_top.cell(4, 0).merge(tbl_top.cell(4, 7))
    _style_cell(tbl_top.cell(4, 0), insight_text or "", font_size=10.5, color=TEXT_DARK, bg=CARD_BG)

    # Bottom P&L summary table (4x7)
    bud_cost = float(cur_cost_bud) if (cur_cost_bud is not None and cur_cost_bud > 0) else round(cur_bud * 0.33)
    act_cost_pct = (cur_cost / cur_rev * 100.0) if cur_rev > 0 else 0.0
    bud_cost_pct = (bud_cost / cur_bud * 100.0) if cur_bud > 0 else 33.0
    var_rev = cur_rev - cur_bud
    var_rev_pct = (var_rev / cur_bud * 100.0) if cur_bud > 0 else 0.0
    var_cost = cur_cost - bud_cost
    var_cost_pct = (var_cost / bud_cost * 100.0) if bud_cost > 0 else 0.0
    act_pl = cur_rev - cur_cost
    bud_pl = cur_bud - bud_cost
    var_pl = act_pl - bud_pl
    var_pl_pct = (var_pl / bud_pl * 100.0) if bud_pl > 0 else 0.0

    tbl_bot = slide.shapes.add_table(4, 7, Inches(0.85), Inches(4.30), Inches(11.60), Inches(1.85)).table
    for w_i, w in enumerate([3.50, 1.55, 1.00, 1.55, 1.00, 1.65, 1.35]):
        tbl_bot.columns[w_i].width = Inches(w)

    for c_i, h in enumerate(["Sales & Income Laundry Dept.", "ACTUAL / AMOUNT", "RATIO", "BUDGET AMOUNT", "RATIO", "VARIANCE AMOUNT", "RATIO"]):
        _style_cell(tbl_bot.cell(0, c_i), h, font_size=10.0, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT)

    bot_rows = [
        ("Total Sales & Income Laundry Dept.", _fmt_num(cur_rev, 0), "100.00", _fmt_num(cur_bud, 0), "100.00", _fmt_num(var_rev, 0), f"{var_rev_pct:.2f}", False),
        ("Total Cost of Laundry & Valet", _fmt_num(cur_cost, 0), f"{act_cost_pct:.2f}", _fmt_num(bud_cost, 0), f"{bud_cost_pct:.2f}", _fmt_num(var_cost, 0), f"{var_cost_pct:.2f}", False),
        ("LAUNDRY & VALET PROFIT/LOSS", _fmt_num(act_pl, 0), f"{(100.0 - act_cost_pct):.2f}", _fmt_num(bud_pl, 0), f"{(100.0 - bud_cost_pct):.2f}", _fmt_num(var_pl, 0), f"{var_pl_pct:.2f}", True),
    ]
    for r_i, row_data in enumerate(bot_rows, start=1):
        is_tot = row_data[-1]
        bg = SAGE_MID if is_tot else WHITE
        for c_i in range(7):
            _style_cell(tbl_bot.cell(r_i, c_i), row_data[c_i], font_size=10.5, bold=is_tot, color=OLIVE_DARK if is_tot else TEXT_DARK, bg=bg, align=PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.RIGHT)


def _build_slide_10_guest_laundry_mom(prs: Presentation, laundry_mom_df: pd.DataFrame, ytd: Dict[str, float]) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Guest Laundry MOM")
    if laundry_mom_df is None or laundry_mom_df.empty:
        _add_empty_notice(slide, "File GUEST LAUNDRY 2026 belum diupload.")
        return

    rows = laundry_mom_df.to_dict(orient="records")
    n_rows = len(rows) + 2
    tbl = slide.shapes.add_table(n_rows, 8, Inches(0.75), Inches(1.00), Inches(7.10), Inches(5.55)).table
    for w_i, w in enumerate([0.42, 0.78, 1.05, 1.05, 0.98, 1.02, 0.85, 0.95]):
        tbl.columns[w_i].width = Inches(w)

    headers = ["NO", "MONTH", "BUDGET", "REVENUE", "COST", "VARIANCE", "COST %", "REV % BUD"]
    for c_i, h in enumerate(headers):
        _style_cell(tbl.cell(0, c_i), h, font_size=8.8, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER if c_i <= 1 else PP_ALIGN.RIGHT)

    for r_i, rec in enumerate(rows, start=1):
        bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
        rev_pct = float(rec.get("REV_PCT_BUDGET", 0.0) or 0.0)
        var_val = float(rec.get("VARIANCE", 0.0) or 0.0)
        vals = [
            str(rec.get("NO", r_i)),
            str(rec.get("MONTH", "")),
            _fmt_num(rec.get("BUDGET", 0.0), 0),
            _fmt_num(rec.get("REVENUE", 0.0), 0),
            _fmt_num(rec.get("COST", 0.0), 0),
            _fmt_num(var_val, 0),
            f"{float(rec.get('COST_PCT', 0.0)):.2f}%",
            f"{rev_pct:.2f}%",
        ]
        for c_i, val in enumerate(vals):
            clr = TEXT_DARK
            if c_i == 5:
                clr = POS_GREEN if var_val >= 0 else NEG_RED
            elif c_i == 7:
                clr = POS_GREEN if rev_pct >= 100.0 else NEG_RED
            _style_cell(tbl.cell(r_i, c_i), val, font_size=8.5, bold=(c_i == 7), color=clr, bg=bg, align=PP_ALIGN.CENTER if c_i <= 1 else PP_ALIGN.RIGHT, pad_tb=0.01)

    tot_r = n_rows - 1
    ytd_vals = [
        "",
        "TOTAL YTD",
        _fmt_num(ytd.get("BUDGET", 0.0), 0),
        _fmt_num(ytd.get("REVENUE", 0.0), 0),
        _fmt_num(ytd.get("COST", 0.0), 0),
        _fmt_num(ytd.get("VARIANCE", 0.0), 0),
        f"{float(ytd.get('COST_PCT', 0.0)):.2f}%",
        f"{float(ytd.get('REV_PCT_BUDGET', 0.0)):.2f}%",
    ]
    for c_i, val in enumerate(ytd_vals):
        _style_cell(tbl.cell(tot_r, c_i), val, font_size=8.5, bold=True, color=OLIVE_DARK, bg=SAGE_LIGHT, align=PP_ALIGN.CENTER if c_i <= 1 else PP_ALIGN.RIGHT)

    # Native clustered column chart on the right
    chart_data = CategoryChartData()
    chart_data.categories = [str(r["MONTH"]) for r in rows]
    chart_data.add_series("BUDGET", [float(r["BUDGET"]) for r in rows])
    chart_data.add_series("REVENUE", [float(r["REVENUE"]) for r in rows])
    chart_data.add_series("COST", [float(r["COST"]) for r in rows])

    chart_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.05), Inches(1.00), Inches(4.85), Inches(4.90), chart_data
    )
    chart = chart_frame.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    series_colors = [RGBColor(0x9E, 0xA6, 0x93), OLIVE_DARK, LIME_KPI]
    for idx, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = series_colors[idx % len(series_colors)]


def _build_slide_11_inventory_linen(prs: Presentation, linen_df: pd.DataFrame) -> None:
    slide = _add_slide(prs, None, None)
    tb = slide.shapes.add_textbox(Inches(0.50), Inches(0.12), Inches(9.0), Inches(0.55))
    p = tb.text_frame.paragraphs[0]
    p.text = "Inventory Linen"
    p.runs[0].font.name = "Arial"
    p.runs[0].font.size = Pt(24)
    p.runs[0].font.bold = True
    p.runs[0].font.color.rgb = OLIVE_DARK

    calc_df = recalculate_linen_df(linen_df)
    rows = calc_df.to_dict(orient="records")
    n_rows = len(rows) + 2
    font_sz = 5.8 if n_rows <= 27 else max(4.8, 155.0 / n_rows)

    tbl = slide.shapes.add_table(n_rows, 26, Inches(0.35), Inches(0.72), Inches(12.63), Inches(6.05)).table
    col_widths = [
        0.26, 1.00, 0.85, 0.42, 0.40, 0.44,
        0.30, 0.30, 0.30, 0.30, 0.30, 0.30,
        0.38, 0.38, 0.36, 0.30, 0.42, 0.34,
        0.44, 0.40, 0.68, 0.40, 0.44, 0.72, 0.78, 1.12,
    ]
    for i, w in enumerate(col_widths):
        tbl.columns[i].width = Inches(w)

    top_headers = [
        "NO", "Item Name", "SIZE", "Std\nSetup", "IDEAL\nPAR", "LAST\nINV",
        "ROOMS", "", "", "PANTRY", "", "",
        "LINEN\nKOTOR", "LINEN\nSTORE", "SPOT", "OO", "SUMB.", "HILANG",
        "SOH", "VAR", "Price", "PAR\nSOH", "NEED\nORDER", "REMARKS", "ASUMSI COST", "Specification",
    ]
    tbl.cell(0, 6).merge(tbl.cell(0, 8))
    tbl.cell(0, 9).merge(tbl.cell(0, 11))
    for c_i, h in enumerate(top_headers):
        if c_i in (7, 8, 10, 11):
            continue
        _style_cell(tbl.cell(0, c_i), h, font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER, pad_lr=0.015, pad_tb=0.01)

    sub_headers = ["", "", "", "", "", "", "25", "26", "27", "25", "26", "27"] + [""] * 14
    for c_i, h in enumerate(sub_headers):
        _style_cell(tbl.cell(1, c_i), h, font_size=font_sz, bold=True, color=WHITE if h else OLIVE_DARK, bg=OLIVE_DARK if h else SAGE_LIGHT, align=PP_ALIGN.CENTER, pad_lr=0.01, pad_tb=0.01)

    for r_i, rec in enumerate(rows, start=2):
        bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
        remarks = str(rec.get("Remarks", ""))
        rem_clr = NEG_RED if "immediately" in remarks.lower() else (WARN_AMBER if "order" in remarks.lower() and "no order" not in remarks.lower() else POS_GREEN)
        vals = [
            str(int(rec.get("No", r_i - 1))),
            str(rec.get("Item Name", "")),
            str(rec.get("Size", "")),
            _fmt_num(rec.get("Standard Setup", 0)),
            _fmt_num(rec.get("Ideal Par", 0)),
            _fmt_num(rec.get("Last Inventory", 0)),
            _fmt_num(rec.get("Rooms 25", 0)),
            _fmt_num(rec.get("Rooms 26", 0)),
            _fmt_num(rec.get("Rooms 27", 0)),
            _fmt_num(rec.get("Pantry 25", 0)),
            _fmt_num(rec.get("Pantry 26", 0)),
            _fmt_num(rec.get("Pantry 27", 0)),
            _fmt_num(rec.get("Linen Kotor", 0)),
            _fmt_num(rec.get("Linen Store", 0)),
            _fmt_num(rec.get("Spoting", 0)),
            _fmt_num(rec.get("OO", 0)),
            _fmt_num(rec.get("Disumbangkan", 0)),
            _fmt_num(rec.get("Hilang", 0)),
            _fmt_num(rec.get("Stock On Hand", 0)),
            _fmt_num(rec.get("Variance", 0)),
            _fmt_rp(rec.get("Price", 0)),
            f"{float(rec.get('Par Stock On Hand', 0.0)):.1f}",
            _fmt_num(rec.get("Need To Order", 0)),
            remarks,
            _fmt_rp(rec.get("Asumsi Cost", 0)),
            str(rec.get("Specification", "")),
        ]
        for c_i, val in enumerate(vals):
            clr = rem_clr if c_i == 23 else TEXT_DARK
            align = PP_ALIGN.LEFT if c_i in (1, 2, 23, 25) else (PP_ALIGN.CENTER if c_i == 0 else PP_ALIGN.RIGHT)
            _style_cell(tbl.cell(r_i, c_i), val, font_size=font_sz, bold=(c_i == 23), color=clr, bg=bg, align=align, pad_lr=0.015, pad_tb=0.008)


def _build_slide_12_public_area(prs: Presentation, pa_df: pd.DataFrame) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Public Area Project")
    if pa_df is None or pa_df.empty:
        _add_empty_notice(slide, "Belum ada input Public Area Project untuk bulan ini.")
        return

    rows = pa_df.to_dict(orient="records")[:20]
    n_rows = len(rows) + 1
    font_sz = 10.5 if n_rows <= 14 else max(8.0, 145.0 / n_rows)

    tbl = slide.shapes.add_table(n_rows, 6, Inches(0.85), Inches(1.00), Inches(11.65), Inches(5.30)).table
    for i, w in enumerate([0.60, 1.85, 4.95, 1.15, 1.35, 1.75]):
        tbl.columns[i].width = Inches(w)

    for c_i, h in enumerate(["No", "Area", "Description", "Target", "Actual", "Status / Notes"]):
        _style_cell(tbl.cell(0, c_i), h, font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER if c_i in (0, 3, 4) else PP_ALIGN.LEFT)

    for r_i, rec in enumerate(rows, start=1):
        bg = ALT_ROW_BG if r_i % 2 == 0 else WHITE
        status_str = str(rec.get("Status", "") or rec.get("Dates / Shift", ""))
        vals = [
            str(rec.get("No", r_i)),
            str(rec.get("Area", "")),
            str(rec.get("Description", "")),
            _fmt_num(rec.get("Target", 0), 0),
            _fmt_num(rec.get("Actual", 0), 0),
            status_str,
        ]
        for c_i, val in enumerate(vals):
            _style_cell(tbl.cell(r_i, c_i), val, font_size=font_sz, bg=bg, align=PP_ALIGN.CENTER if c_i in (0, 3, 4) else PP_ALIGN.LEFT)


def _build_slide_13_action_plan(
    prs: Presentation,
    realization_df: pd.DataFrame,
    action_plan_df: pd.DataFrame,
) -> None:
    slide = _add_slide(prs, "content_bg.jpg", "Action Plan")

    real_rows = realization_df.to_dict(orient="records") if realization_df is not None and not realization_df.empty else []
    plan_rows = action_plan_df.to_dict(orient="records") if action_plan_df is not None and not action_plan_df.empty else []

    total_rows = 1 + max(len(real_rows), 1) + 1 + 1 + max(len(plan_rows), 1)
    font_sz = 11.5 if total_rows <= 16 else max(8.5, 180.0 / total_rows)

    tbl = slide.shapes.add_table(total_rows, 5, Inches(0.85), Inches(1.00), Inches(11.30), Inches(5.30)).table
    for i, w in enumerate([0.70, 6.40, 1.40, 1.40, 1.40]):
        tbl.columns[i].width = Inches(w)

    def _write_block_header(row_idx: int, title_txt: str) -> None:
        tbl.cell(row_idx, 0).merge(tbl.cell(row_idx, 1))
        _style_cell(tbl.cell(row_idx, 0), title_txt, font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK)
        for c_i, h in [(2, "Target"), (3, "Actual"), (4, "Variance")]:
            _style_cell(tbl.cell(row_idx, c_i), h, font_size=font_sz, bold=True, color=WHITE, bg=OLIVE_DARK, align=PP_ALIGN.CENTER)

    def _write_items(start_idx: int, items: List[Dict[str, Any]]) -> int:
        if not items:
            tbl.cell(start_idx, 0).merge(tbl.cell(start_idx, 4))
            _style_cell(tbl.cell(start_idx, 0), "-", font_size=font_sz, color=MUTED_TEXT, align=PP_ALIGN.CENTER)
            return start_idx + 1
        cur = start_idx
        for idx, rec in enumerate(items, start=1):
            bg = ALT_ROW_BG if idx % 2 == 0 else WHITE
            tgt = float(rec.get("Target", 0) or 0)
            act = float(rec.get("Actual", 0) or 0)
            var = act - tgt
            vals = [str(rec.get("No", idx)), str(rec.get("Item", "")), _fmt_num(tgt, 0), _fmt_num(act, 0), _fmt_num(var, 0)]
            for c_i, val in enumerate(vals):
                clr = (POS_GREEN if var >= 0 else NEG_RED) if c_i == 4 else TEXT_DARK
                _style_cell(tbl.cell(cur, c_i), val, font_size=font_sz, bold=(c_i == 4), color=clr, bg=bg, align=PP_ALIGN.CENTER if c_i != 1 else PP_ALIGN.LEFT)
            cur += 1
        return cur

    _write_block_header(0, "Realization Housekeeping")
    next_r = _write_items(1, real_rows)
    # Spacer row
    tbl.cell(next_r, 0).merge(tbl.cell(next_r, 4))
    _style_cell(tbl.cell(next_r, 0), "", font_size=6.0, bg=WHITE, border_color="F1F1F1")
    next_r += 1
    _write_block_header(next_r, "Action plan")
    _write_items(next_r + 1, plan_rows)


def _build_slide_14_closing(prs: Presentation) -> None:
    _add_slide(prs, "closing_bg.jpg")


# ---------------------------------------------------------------------------
# Public Entry Point
# ---------------------------------------------------------------------------

def generate_business_review_pptx(payload: Dict[str, Any]) -> bytes:
    """Build the complete 14-slide Santika Business Review .pptx and return bytes."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    hotel_name = str(payload.get("hotel_name", "Hotel Santika Depok"))
    cur_label = str(payload.get("cur_month_label", "October 2026"))
    prev_label = str(payload.get("prev_month_label", "September 2026"))

    # Slide 1
    _build_slide_1_cover(prs, hotel_name, cur_label)
    # Slide 2
    _build_slide_2_other_expenses_hk(prs, payload.get("room_division_df", pd.DataFrame()))
    # Slide 3
    _build_slide_3_laundry_and_donut(
        prs,
        payload.get("laundry_is_df", pd.DataFrame()),
        payload.get("hk_breakdown_items", []),
    )
    # Slide 4
    _build_slide_4_over_budget(prs, payload.get("over_budget_rows", []))
    # Slide 5
    _build_slide_5_gs_mom_summary(
        prs,
        cur_label,
        prev_label,
        payload.get("cur_gs_stats", {"occ_pct": 0.0, "occ_rooms": 0.0, "cost_per_room": 0.0, "total_sr": 0.0}),
        payload.get("prev_gs_stats", {"occ_pct": 0.0, "occ_rooms": 0.0, "cost_per_room": 0.0, "total_sr": 0.0}),
    )
    # Slide 6
    _build_slide_6_top10_gs_mom(
        prs,
        prev_label,
        cur_label,
        payload.get("prev_gs_stats", {"occ_pct": 0.0, "occ_rooms": 0.0, "cost_per_room": 0.0, "total_sr": 0.0}),
        payload.get("cur_gs_stats", {"occ_pct": 0.0, "occ_rooms": 0.0, "cost_per_room": 0.0, "total_sr": 0.0}),
        payload.get("prev_top10_gs", []),
        payload.get("cur_top10_gs", []),
    )
    # Slide 7
    _build_slide_7_sr_other_summary(
        prs,
        cur_label,
        payload.get("sr_other_items", []),
        payload.get("sr_category_totals", {}),
        float(payload.get("cur_gs_stats", {}).get("occ_rooms", 0.0) or 0.0),
    )
    # Slide 8
    _build_slide_8_ra_productivity(
        prs,
        cur_label,
        prev_label,
        payload.get("ra_df", pd.DataFrame()),
        float(payload.get("avg_credit_cur", 0.0) or 0.0),
        float(payload.get("avg_credit_prev", 0.0) or 0.0),
    )
    # Slide 9
    _build_slide_9_guest_laundry_summary(
        prs,
        cur_label,
        float(payload.get("laundry_cur_rev", 0.0) or 0.0),
        float(payload.get("laundry_cur_bud", 0.0) or 0.0),
        float(payload.get("laundry_cur_cost", 0.0) or 0.0),
        float(payload.get("laundry_last_month_rev", 0.0) or 0.0),
        float(payload.get("laundry_last_year_rev", 0.0) or 0.0),
        str(payload.get("laundry_insight", "")),
        payload.get("laundry_cur_cost_bud"),
    )
    # Slide 10
    _build_slide_10_guest_laundry_mom(
        prs,
        payload.get("laundry_mom_df", pd.DataFrame()),
        payload.get("laundry_ytd", {}),
    )
    # Slide 11
    _build_slide_11_inventory_linen(prs, payload.get("linen_df", pd.DataFrame(DEFAULT_LINEN_ITEMS)))
    # Slide 12
    _build_slide_12_public_area(prs, payload.get("pa_df", pd.DataFrame(DEFAULT_PA_PROJECTS)))
    # Slide 13
    _build_slide_13_action_plan(
        prs,
        payload.get("realization_df", pd.DataFrame(DEFAULT_REALIZATION_ITEMS)),
        payload.get("action_plan_df", pd.DataFrame(DEFAULT_ACTION_PLAN_ITEMS)),
    )
    # Slide 14
    _build_slide_14_closing(prs)

    output = io.BytesIO()
    prs.save(output)
    output.seek(0)
    return output.getvalue()
