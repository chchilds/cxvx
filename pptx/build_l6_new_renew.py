#!/usr/bin/env python3
"""Build L6 New vs Renew Actual Bookings PPTX and companion Excel.

Source: Yearly-OrderLifecycle_DailyBookings.xlsx
  Order Lifecycle / Daily Bookings, refreshed 2026-12-13 8:00 PM PST
  Filter: Service, Annual, Actuals, Level 3, Current Year, DEC FY2027, new|renew|unknown
  Scope: COMMERCIAL CENTRAL AREA / HEARTLAND-GULF / UPPER PLAINS REGION

Metric used: Actual Bookings (not Forecast or Plan).
"""

from __future__ import annotations

import shutil
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from theme import (
    BODY_TEXT,
    CISCO_BLUE,
    DARK_BANNER,
    DARK_NAVY,
    DARK_ROW,
    FOOTER_TEXT,
    GOLD,
    GREEN,
    METADATA_TEXT,
    RED,
    TEAL_ACCENT,
    UNKNOWN_GRAY,
    WHITE,
)

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "deliverables"
ARTIFACTS = Path("/opt/cursor/artifacts")

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

SOURCE_TITLE = (
    "Order Lifecycle / Daily Bookings  |  YTD −38%  |  101 days of 265"
)
SOURCE_REFRESH = "Refreshed 13 Dec 2026, 8:00 PM PST"
SOURCE_FILTER = (
    "Service · Annual · Actuals · Level 3 · Current Year · DEC FY2027 · new|renew|unknown"
)
SOURCE_SCOPE = (
    "COMMERCIAL CENTRAL AREA / HEARTLAND-GULF COMMERCIAL OPERATION / UPPER PLAINS REGION"
)
SOURCE_FILE = "Yearly-OrderLifecycle_DailyBookings.xlsx"
METRIC = "Actual Bookings"

# L6 rows in source order. Values are Actual Bookings as reported.
L6_ROWS = [
    {
        "l6": "CCA_PS DAKOTAS UPPER PLAINS 1",
        "short": "PS Dakotas 1",
        "new": 134,
        "renew": 473,
        "unknown": 0,
        "total": 607,
        "yoy": -0.178,
        "new_yoy": 1.847,
        "renew_yoy": -0.316,
        "oracle": 33,
        "pos": 0,
        "dsv": 540,
        "eis": 0,
        "xaas": 33,
    },
    {
        "l6": "CCA_UPPER PLAINS 1",
        "short": "Upper Plains 1",
        "new": 234,
        "renew": 166,
        "unknown": 16,
        "total": 417,
        "yoy": -0.276,
        "new_yoy": -0.301,
        "renew_yoy": -0.310,
        "oracle": 37,
        "pos": 0,
        "dsv": 326,
        "eis": -10,
        "xaas": 64,
    },
    {
        "l6": "CCA_UPPER PLAINS 2",
        "short": "Upper Plains 2",
        "new": 27,
        "renew": 38,
        "unknown": 0,
        "total": 65,
        "yoy": -0.352,
        "new_yoy": -0.634,
        "renew_yoy": 0.453,
        "oracle": 4,
        "pos": 0,
        "dsv": 28,
        "eis": -1,
        "xaas": 35,
    },
    {
        "l6": "CCA_UPPER PLAINS 3",
        "short": "Upper Plains 3",
        "new": 24,
        "renew": 23,
        "unknown": 0,
        "total": 47,
        "yoy": -0.860,
        "new_yoy": -0.530,
        "renew_yoy": -0.920,
        "oracle": 16,
        "pos": 0,
        "dsv": 18,
        "eis": 0,
        "xaas": 13,
    },
    {
        "l6": "CCA_UPPER PLAINS 4",
        "short": "Upper Plains 4",
        "new": 62,
        "renew": 60,
        "unknown": 1,
        "total": 122,
        "yoy": -0.281,
        "new_yoy": -0.630,
        "renew_yoy": 27.329,
        "oracle": 2,
        "pos": 0,
        "dsv": 21,
        "eis": -1,
        "xaas": 101,
    },
    {
        "l6": "CCA_UPPER PLAINS 5",
        "short": "Upper Plains 5",
        "new": 59,
        "renew": 218,
        "unknown": 2,
        "total": 278,
        "yoy": 0.086,
        "new_yoy": -0.546,
        "renew_yoy": 0.718,
        "oracle": 99,
        "pos": 0,
        "dsv": 163,
        "eis": -1,
        "xaas": 17,
    },
    {
        "l6": "CCA_UPPER PLAINS 6",
        "short": "Upper Plains 6",
        "new": 83,
        "renew": 192,
        "unknown": 0,
        "total": 275,
        "yoy": 0.981,
        "new_yoy": -0.103,
        "renew_yoy": 3.114,
        "oracle": 14,
        "pos": 0,
        "dsv": 230,
        "eis": 0,
        "xaas": 31,
    },
    {
        "l6": "CCA_UPPER PLAINS 7",
        "short": "Upper Plains 7",
        "new": 0,
        "renew": 0,
        "unknown": 0,
        "total": 0,
        "yoy": None,
        "new_yoy": None,
        "renew_yoy": None,
        "oracle": 0,
        "pos": 0,
        "dsv": 0,
        "eis": 0,
        "xaas": 0,
    },
    {
        "l6": "CCA_UPPER PLAINS 8",
        "short": "Upper Plains 8",
        "new": 0,
        "renew": 0,
        "unknown": 0,
        "total": 0,
        "yoy": None,
        "new_yoy": None,
        "renew_yoy": None,
        "oracle": 0,
        "pos": 0,
        "dsv": 0,
        "eis": 0,
        "xaas": 0,
    },
]

L5_TOTAL = {
    "new": 623,
    "renew": 1170,
    "unknown": 19,
    "total": 1811,
    "yoy": -0.219,
    "new_yoy": -0.306,
    "renew_yoy": -0.176,
}

SERVICE_CATEGORY = [
    ("ADVANCED SERVICES", "NEW", -25, -1.719),
    ("ADVANCED SERVICES", "RENEW", -37, -14.480),
    ("ADVANCED SERVICES", "UNKNOWN", 0, None),
    ("ADVANCED SERVICES", "Sub Total", -62, -2.618),
    ("TECHNICAL SUPPORT SERVICES", "NEW", 649, -0.248),
    ("TECHNICAL SUPPORT SERVICES", "RENEW", 1206, -0.149),
    ("TECHNICAL SUPPORT SERVICES", "UNKNOWN", 18, None),
    ("TECHNICAL SUPPORT SERVICES", "Sub Total", 1873, -0.178),
]

SEGMENT = [
    ("COMMERCIAL", "NEW", 489, -0.425),
    ("COMMERCIAL", "RENEW", 697, -0.044),
    ("COMMERCIAL", "UNKNOWN", 19, None),
    ("COMMERCIAL", "Total", 1205, -0.238),
    ("PUBLIC SECTOR", "NEW", 134, 1.847),
    ("PUBLIC SECTOR", "RENEW", 473, -0.316),
    ("PUBLIC SECTOR", "UNKNOWN", 0, None),
    ("PUBLIC SECTOR", "Total", 607, -0.178),
]

# Region-level Actuals from the extract's "Actual Bookings- Service (My View)"
# block. The attached workbook is a single sheet (Sheet0); every Bookings
# Summary row is L5 = UPPER PLAINS REGION. This is the region rollup the
# L6 view is compared against.
REGION_REVIEW = {
    "new": 623,
    "renew": 1170,
    "unknown": 19,
    "total": 1811,
    "yoy": -0.219,
    "new_yoy": -0.306,
    "renew_yoy": -0.176,
}

# Motion-level rows as they appear under Upper Plains (not subtotals).
# UP8 has no RENEW line in the source.
L6_MOTION_ROWS = [
    ("CCA_PS DAKOTAS UPPER PLAINS 1", "NEW", 134, 1.847),
    ("CCA_PS DAKOTAS UPPER PLAINS 1", "RENEW", 473, -0.316),
    ("CCA_UPPER PLAINS 1", "NEW", 234, -0.301),
    ("CCA_UPPER PLAINS 1", "RENEW", 166, -0.310),
    ("CCA_UPPER PLAINS 1", "UNKNOWN", 16, None),
    ("CCA_UPPER PLAINS 2", "NEW", 27, -0.634),
    ("CCA_UPPER PLAINS 2", "RENEW", 38, 0.453),
    ("CCA_UPPER PLAINS 3", "NEW", 24, -0.530),
    ("CCA_UPPER PLAINS 3", "RENEW", 23, -0.920),
    ("CCA_UPPER PLAINS 4", "NEW", 62, -0.630),
    ("CCA_UPPER PLAINS 4", "RENEW", 60, 27.329),
    ("CCA_UPPER PLAINS 4", "UNKNOWN", 1, None),
    ("CCA_UPPER PLAINS 5", "NEW", 59, -0.546),
    ("CCA_UPPER PLAINS 5", "RENEW", 218, 0.718),
    ("CCA_UPPER PLAINS 5", "UNKNOWN", 2, None),
    ("CCA_UPPER PLAINS 6", "NEW", 83, -0.103),
    ("CCA_UPPER PLAINS 6", "RENEW", 192, 3.114),
    ("CCA_UPPER PLAINS 7", "NEW", 0, None),
    ("CCA_UPPER PLAINS 7", "RENEW", 0, None),
    ("CCA_UPPER PLAINS 8", "NEW", 0, None),
]


def fmt_n(n: float | int | None) -> str:
    if n is None:
        return "—"
    if isinstance(n, float) and n.is_integer():
        n = int(n)
    return f"{n:,}"


def fmt_pct(p: float | None, signed: bool = True) -> str:
    if p is None:
        return "—"
    pct = p * 100
    text = f"{pct:,.1f}%"
    if signed and p > 0:
        return f"+{text}"
    return text


def mix(part: float, total: float) -> float | None:
    if not total:
        return None
    return part / total


# ---------------------------------------------------------------------------
# PPTX helpers
# ---------------------------------------------------------------------------

def set_run(run, text, size=14, bold=False, color=WHITE, font="Calibri"):
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_textbox(slide, left, top, width, height, text, size=14, bold=False,
                color=WHITE, align=PP_ALIGN.LEFT, font="Calibri", anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    try:
        tf._txBody.bodyPr.set(
            "anchor",
            {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor],
        )
    except Exception:
        pass
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(2)
        run = p.add_run()
        set_run(run, line, size=size, bold=bold, color=color, font=font)
    return box


def set_para(tf, text, size=14, bold=False, color=WHITE, align=PP_ALIGN.LEFT, font="Calibri"):
    p = tf.paragraphs[0]
    p.alignment = align
    if p.runs:
        set_run(p.runs[0], text, size=size, bold=bold, color=color, font=font)
    else:
        set_run(p.add_run(), text, size=size, bold=bold, color=color, font=font)
    tf.word_wrap = True


def add_rect(slide, left, top, width, height, fill: RGBColor, line=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
    return shape


def add_round(slide, left, top, width, height, fill: RGBColor):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    # tighten corner
    try:
        shape.adjustments[0] = 0.08
    except Exception:
        pass
    return shape


def slide_bg(slide, color=DARK_NAVY):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def footer(slide, page: str):
    add_textbox(
        slide, Inches(0.4), Inches(7.18), Inches(10.4), Inches(0.24),
        f"Source: {SOURCE_FILE}  ·  {METRIC}  ·  {SOURCE_REFRESH}  ·  Cisco confidential",
        size=9, color=FOOTER_TEXT,
    )
    add_textbox(
        slide, Inches(11.4), Inches(7.18), Inches(1.5), Inches(0.24),
        page, size=9, color=FOOTER_TEXT, align=PP_ALIGN.RIGHT,
    )


def header_bar(slide, kicker: str, title: str):
    add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), CISCO_BLUE)
    add_textbox(slide, Inches(0.45), Inches(0.18), Inches(12.4), Inches(0.22),
                kicker, size=11, bold=True, color=TEAL_ACCENT)
    add_textbox(slide, Inches(0.45), Inches(0.38), Inches(12.4), Inches(0.42),
                title, size=24, bold=True, color=WHITE)


def style_chart(chart, series_colors):
    chart.has_legend = True
    chart.legend.include_in_layout = False
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.gap_width = 80
    for i, color in enumerate(series_colors):
        series = chart.series[i]
        solid = series.format.fill
        solid.solid()
        solid.fore_color.rgb = color
        series.format.line.fill.background()
        labels = series.data_labels
        labels.font.size = Pt(9)
        labels.font.color.rgb = WHITE
        labels.font.bold = True
        labels.number_format = "#,##0"
        labels.show_value = True
        labels.show_category_name = False
        labels.show_series_name = False
        labels.show_percentage = False
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.tick_labels.font.size = Pt(10)
    chart.value_axis.tick_labels.font.color.rgb = METADATA_TEXT
    chart.category_axis.tick_labels.font.size = Pt(10)
    chart.category_axis.tick_labels.font.color.rgb = BODY_TEXT
    chart.value_axis.has_title = False


def fill_cell(cell, text, fill, font_color=WHITE, size=10, bold=False, align="center"):
    cell.text = str(text)
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
    if p.runs:
        set_run(p.runs[0], str(text), size=size, bold=bold, color=font_color)
    else:
        set_run(p.add_run(), str(text), size=size, bold=bold, color=font_color)


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def slide_title(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    add_rect(slide, Inches(0), Inches(0), Inches(0.16), SLIDE_H, CISCO_BLUE)
    add_textbox(slide, Inches(0.7), Inches(1.7), Inches(11.8), Inches(0.35),
                "UPPER PLAINS REGION  ·  FY2027 YTD SERVICE",
                size=14, bold=True, color=TEAL_ACCENT)
    add_textbox(slide, Inches(0.7), Inches(2.1), Inches(11.8), Inches(1.3),
                "L6 Actual Bookings\nNew vs Renewal",
                size=40, bold=True, color=WHITE)
    add_rect(slide, Inches(0.7), Inches(4.55), Inches(2.2), Inches(0.06), CISCO_BLUE)
    add_textbox(slide, Inches(0.7), Inches(4.8), Inches(11.5), Inches(0.7),
                f"{SOURCE_TITLE}\n{SOURCE_SCOPE}",
                size=14, color=BODY_TEXT)
    add_textbox(slide, Inches(0.7), Inches(5.7), Inches(11.5), Inches(0.6),
                f"Metric: {METRIC}   ·   {SOURCE_FILTER}\n{SOURCE_REFRESH}   ·   Source file: {SOURCE_FILE}",
                size=12, color=FOOTER_TEXT)
    footer(slide, "1 / 7")


def slide_kpis(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(slide, "UPPER PLAINS REGION  ·  FY2027 YTD", "Actual Bookings snapshot")

    t = L5_TOTAL
    new_mix = mix(t["new"], t["total"])
    renew_mix = mix(t["renew"], t["total"])
    unk_mix = mix(t["unknown"], t["total"])
    cards = [
        ("Total actual bookings", fmt_n(t["total"]), fmt_pct(t["yoy"]) + " YoY", RED, CISCO_BLUE),
        ("New", fmt_n(t["new"]), f"{fmt_pct(new_mix, signed=False)} of book  ·  {fmt_pct(t['new_yoy'])} YoY", RED, TEAL_ACCENT),
        ("Renewal", fmt_n(t["renew"]), f"{fmt_pct(renew_mix, signed=False)} of book  ·  {fmt_pct(t['renew_yoy'])} YoY", RED, GOLD),
        ("Unknown", fmt_n(t["unknown"]), f"{fmt_pct(unk_mix, signed=False)} of book", FOOTER_TEXT, UNKNOWN_GRAY),
    ]
    left0 = 0.45
    width = 3.0
    gap = 0.18
    for i, (label, value, sub, sub_color, accent) in enumerate(cards):
        left = Inches(left0 + i * (width + gap))
        top = Inches(1.05)
        card = add_round(slide, left, top, Inches(width), Inches(1.55), DARK_ROW)
        add_rect(slide, left, top, Inches(0.1), Inches(1.55), accent)
        add_textbox(slide, left + Inches(0.25), top + Inches(0.12), Inches(width - 0.35), Inches(0.28),
                    label.upper(), size=11, bold=True, color=METADATA_TEXT)
        add_textbox(slide, left + Inches(0.25), top + Inches(0.42), Inches(width - 0.35), Inches(0.55),
                    value, size=32, bold=True, color=WHITE)
        add_textbox(slide, left + Inches(0.25), top + Inches(1.08), Inches(width - 0.35), Inches(0.32),
                    sub, size=11, color=sub_color)

    # Takeaways
    add_textbox(slide, Inches(0.45), Inches(2.8), Inches(12.4), Inches(0.32),
                "What the book is telling us", size=16, bold=True, color=WHITE)

    takeaways = [
        (TEAL_ACCENT, "Renewal is 1.9× New.",
         "1,170 vs 623. Mix is 64.6% renew / 34.4% new / 1.0% unknown."),
        (RED, "Both motions are down YoY. New is the bigger miss.",
         "New −30.6% YoY; Renew −17.6% YoY; total book −21.9%."),
        (GOLD, "Book is concentrated in four L6s.",
         "PS Dakotas 1, Upper Plains 1, 5, and 6 = 1,577 (87% of 1,811). UP 7 and 8 are zero."),
        (CISCO_BLUE, "TSS carries the book; Advanced Services is a drag.",
         "Technical Support 1,873 vs Advanced Services −62. Commercial 1,205 / Public Sector 607."),
    ]
    for i, (accent, head, body) in enumerate(takeaways):
        top = Inches(3.2 + i * 0.9)
        add_round(slide, Inches(0.45), top, Inches(12.4), Inches(0.82), DARK_ROW)
        add_rect(slide, Inches(0.45), top, Inches(0.1), Inches(0.82), accent)
        add_textbox(slide, Inches(0.75), top + Inches(0.08), Inches(11.9), Inches(0.32),
                    head, size=15, bold=True, color=WHITE)
        add_textbox(slide, Inches(0.75), top + Inches(0.4), Inches(11.9), Inches(0.32),
                    body, size=13, color=BODY_TEXT)
    footer(slide, "2 / 7")


def slide_chart(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(slide, "ACTUAL BOOKINGS  ·  NEW VS RENEWAL", "L6 clustered comparison")

    add_textbox(slide, Inches(0.45), Inches(0.88), Inches(12.4), Inches(0.28),
                "Upper Plains L6s in source order. Values are Actual Bookings. UP 7 and UP 8 are included and sit at zero.",
                size=12, color=METADATA_TEXT)

    chart_data = CategoryChartData()
    chart_data.categories = [r["short"] for r in L6_ROWS]
    chart_data.add_series("New", [r["new"] for r in L6_ROWS])
    chart_data.add_series("Renewal", [r["renew"] for r in L6_ROWS])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.35), Inches(1.2), Inches(12.6), Inches(5.7),
        chart_data,
    ).chart
    style_chart(chart, [TEAL_ACCENT, GOLD])
    footer(slide, "3 / 7")


def slide_mix(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(slide, "ACTUAL BOOKINGS  ·  MOTION MIX", "New / Renewal mix by L6")

    add_textbox(slide, Inches(0.45), Inches(0.88), Inches(12.4), Inches(0.28),
                "Share of each L6’s Actual Bookings. Unknown is shown where it exists (UP 1, 4, 5). Zero-book L6s omitted from the mix chart.",
                size=12, color=METADATA_TEXT)

    active = [r for r in L6_ROWS if r["total"] > 0]
    chart_data = CategoryChartData()
    chart_data.categories = [r["short"] for r in active]
    chart_data.add_series("New %", [round(100 * r["new"] / r["total"], 1) for r in active])
    chart_data.add_series("Renewal %", [round(100 * r["renew"] / r["total"], 1) for r in active])
    chart_data.add_series("Unknown %", [round(100 * r["unknown"] / r["total"], 1) for r in active])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_STACKED,
        Inches(0.35), Inches(1.2), Inches(8.4), Inches(5.7),
        chart_data,
    ).chart
    style_chart(chart, [TEAL_ACCENT, GOLD, UNKNOWN_GRAY])
    chart.plots[0].gap_width = 60

    # Side callouts
    leaders = [
        ("Most New-weighted", "Upper Plains 1", "56% New  ·  234 of 417"),
        ("Most Renew-weighted", "PS Dakotas 1", "78% Renew  ·  473 of 607"),
        ("Largest total", "PS Dakotas 1", "607  ·  34% of region"),
        ("Only L6s up YoY", "UP 5 and UP 6", "+8.6% and +98.1% YoY"),
    ]
    for i, (kicker, title, body) in enumerate(leaders):
        top = Inches(1.25 + i * 1.3)
        add_round(slide, Inches(8.95), top, Inches(3.95), Inches(1.15), DARK_ROW)
        add_textbox(slide, Inches(9.15), top + Inches(0.1), Inches(3.55), Inches(0.22),
                    kicker.upper(), size=10, bold=True, color=TEAL_ACCENT)
        add_textbox(slide, Inches(9.15), top + Inches(0.34), Inches(3.55), Inches(0.32),
                    title, size=16, bold=True, color=WHITE)
        add_textbox(slide, Inches(9.15), top + Inches(0.7), Inches(3.55), Inches(0.3),
                    body, size=12, color=BODY_TEXT)
    footer(slide, "4 / 7")


def slide_table(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(slide, "ACTUAL BOOKINGS  ·  L6 DETAIL", "New, Renewal, Unknown, mix, and YoY")

    cols = 9
    rows = 1 + len(L6_ROWS) + 1
    table_shape = slide.shapes.add_table(
        rows, cols, Inches(0.35), Inches(1.0), Inches(12.65), Inches(5.85)
    )
    table = table_shape.table
    widths = [2.55, 1.15, 1.15, 1.15, 1.2, 1.15, 1.35, 1.45, 1.5]
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w)

    headers = ["L6", "New", "Renewal", "Unknown", "Total", "New mix", "Renew mix", "New YoY", "Total YoY"]
    for i, h in enumerate(headers):
        fill_cell(table.cell(0, i), h, CISCO_BLUE, WHITE, size=11, bold=True,
                  align="center" if i else "left")

    for r_i, r in enumerate(L6_ROWS, start=1):
        fill = DARK_ROW if r_i % 2 else DARK_BANNER
        yoy_color = GREEN if (r["yoy"] or 0) > 0 else (RED if r["yoy"] is not None else FOOTER_TEXT)
        new_yoy_color = GREEN if (r["new_yoy"] or 0) > 0 else (RED if r["new_yoy"] is not None else FOOTER_TEXT)
        values = [
            (r["l6"], "left", WHITE, True),
            (fmt_n(r["new"]), "right", WHITE, False),
            (fmt_n(r["renew"]), "right", WHITE, False),
            (fmt_n(r["unknown"]), "right", WHITE, False),
            (fmt_n(r["total"]), "right", WHITE, True),
            (fmt_pct(mix(r["new"], r["total"]), signed=False), "center", TEAL_ACCENT, False),
            (fmt_pct(mix(r["renew"], r["total"]), signed=False), "center", GOLD, False),
            (fmt_pct(r["new_yoy"]), "center", new_yoy_color, False),
            (fmt_pct(r["yoy"]), "center", yoy_color, True),
        ]
        for c, (val, align, color, bold) in enumerate(values):
            fill_cell(table.cell(r_i, c), val, fill, color, size=10, bold=bold, align=align)

    last = rows - 1
    t = L5_TOTAL
    totals = [
        ("UPPER PLAINS REGION", "left", WHITE, True),
        (fmt_n(t["new"]), "right", WHITE, True),
        (fmt_n(t["renew"]), "right", WHITE, True),
        (fmt_n(t["unknown"]), "right", WHITE, True),
        (fmt_n(t["total"]), "right", WHITE, True),
        (fmt_pct(mix(t["new"], t["total"]), signed=False), "center", TEAL_ACCENT, True),
        (fmt_pct(mix(t["renew"], t["total"]), signed=False), "center", GOLD, True),
        (fmt_pct(t["new_yoy"]), "center", RED, True),
        (fmt_pct(t["yoy"]), "center", RED, True),
    ]
    for c, (val, align, color, bold) in enumerate(totals):
        fill_cell(table.cell(last, c), val, CISCO_BLUE, color if c else WHITE, size=11, bold=True, align=align)

    footer(slide, "5 / 7")


def slide_context(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(slide, "ACTUAL BOOKINGS  ·  CONTEXT", "Service category and segment")

    # Service category table
    add_textbox(slide, Inches(0.45), Inches(0.95), Inches(6.2), Inches(0.3),
                "Service finance hierarchy", size=16, bold=True, color=WHITE)
    cat_rows = [
        ("Category / motion", "Actuals", "YoY"),
        ("Advanced Services — New", "−25", "−171.9%"),
        ("Advanced Services — Renew", "−37", "−1,448%"),
        ("Advanced Services — Total", "−62", "−261.8%"),
        ("Technical Support — New", "649", "−24.8%"),
        ("Technical Support — Renew", "1,206", "−14.9%"),
        ("Technical Support — Unknown", "18", "—"),
        ("Technical Support — Total", "1,873", "−17.8%"),
        ("Region total", "1,811", "−21.9%"),
    ]
    table_shape = slide.shapes.add_table(len(cat_rows), 3, Inches(0.45), Inches(1.3), Inches(6.2), Inches(5.4))
    table = table_shape.table
    table.columns[0].width = Inches(3.4)
    table.columns[1].width = Inches(1.4)
    table.columns[2].width = Inches(1.4)
    for i, row in enumerate(cat_rows):
        if i == 0:
            fill, color, bold = CISCO_BLUE, WHITE, True
        elif i == len(cat_rows) - 1:
            fill, color, bold = CISCO_BLUE, WHITE, True
        elif "Total" in row[0] and i != 0:
            fill, color, bold = DARK_BANNER, WHITE, True
        else:
            fill, color, bold = (DARK_ROW if i % 2 else DARK_NAVY), BODY_TEXT, False
        yoy_color = RED if "−" in row[2] else (GREEN if row[2].startswith("+") else color)
        fill_cell(table.cell(i, 0), row[0], fill, WHITE if i in (0, len(cat_rows) - 1) else color, 11, bold, "left")
        fill_cell(table.cell(i, 1), row[1], fill, WHITE if i in (0, len(cat_rows) - 1) else color, 11, bold, "right")
        fill_cell(table.cell(i, 2), row[2], fill, WHITE if i in (0, len(cat_rows) - 1) else yoy_color, 11, bold, "right")

    add_textbox(slide, Inches(6.95), Inches(0.95), Inches(5.9), Inches(0.3),
                "Segment", size=16, bold=True, color=WHITE)
    seg_rows = [
        ("Segment / motion", "Actuals", "YoY"),
        ("Commercial — New", "489", "−42.5%"),
        ("Commercial — Renew", "697", "−4.4%"),
        ("Commercial — Unknown", "19", "—"),
        ("Commercial — Total", "1,205", "−23.8%"),
        ("Public Sector — New", "134", "+184.7%"),
        ("Public Sector — Renew", "473", "−31.6%"),
        ("Public Sector — Total", "607", "−17.8%"),
        ("Region total", "1,811", "−21.9%"),
    ]
    table_shape = slide.shapes.add_table(len(seg_rows), 3, Inches(6.95), Inches(1.3), Inches(5.9), Inches(5.4))
    table = table_shape.table
    table.columns[0].width = Inches(3.15)
    table.columns[1].width = Inches(1.35)
    table.columns[2].width = Inches(1.4)
    for i, row in enumerate(seg_rows):
        if i == 0 or i == len(seg_rows) - 1:
            fill, color, bold = CISCO_BLUE, WHITE, True
        elif "Total" in row[0]:
            fill, color, bold = DARK_BANNER, WHITE, True
        else:
            fill, color, bold = (DARK_ROW if i % 2 else DARK_NAVY), BODY_TEXT, False
        yoy_color = GREEN if row[2].startswith("+") else (RED if "−" in row[2] else color)
        fill_cell(table.cell(i, 0), row[0], fill, WHITE if i in (0, len(seg_rows) - 1) else color, 11, bold, "left")
        fill_cell(table.cell(i, 1), row[1], fill, WHITE if i in (0, len(seg_rows) - 1) else color, 11, bold, "right")
        fill_cell(table.cell(i, 2), row[2], fill, WHITE if i in (0, len(seg_rows) - 1) else yoy_color, 11, bold, "right")
    footer(slide, "6 / 7")


def slide_region_review(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide_bg(slide)
    header_bar(
        slide,
        "RECONCILIATION  ·  ALL UPPER PLAINS ROWS",
        "L6 Actual Bookings vs region rollup",
    )
    add_textbox(
        slide, Inches(0.45), Inches(0.88), Inches(12.4), Inches(0.36),
        "Every Bookings Summary row in the extract is L5 = UPPER PLAINS REGION. "
        "Compared to the region Actuals block (Actual Bookings – Service / My View). Metric: Actual Bookings.",
        size=12, color=METADATA_TEXT,
    )

    l6_new = sum(r["new"] for r in L6_ROWS)
    l6_renew = sum(r["renew"] for r in L6_ROWS)
    l6_unk = sum(r["unknown"] for r in L6_ROWS)
    l6_total = sum(r["total"] for r in L6_ROWS)
    motion_sum = sum(v for _, _, v, _ in L6_MOTION_ROWS)
    rr = REGION_REVIEW

    rows = [
        ("Check", "L6 (all Upper Plains)", "Region Actuals", "Variance", "Status"),
        ("New", fmt_n(l6_new), fmt_n(rr["new"]), fmt_n(l6_new - rr["new"]), "Match" if l6_new == rr["new"] else "Off"),
        ("Renewal", fmt_n(l6_renew), fmt_n(rr["renew"]), fmt_n(l6_renew - rr["renew"]), "Match" if l6_renew == rr["renew"] else "Off"),
        ("Unknown", fmt_n(l6_unk), fmt_n(rr["unknown"]), fmt_n(l6_unk - rr["unknown"]), "Match" if l6_unk == rr["unknown"] else "Off"),
        ("L6 subtotals (official)", fmt_n(l6_total), fmt_n(rr["total"]), fmt_n(l6_total - rr["total"]), "Match" if l6_total == rr["total"] else "Off"),
        ("Motion lines summed", fmt_n(motion_sum), fmt_n(rr["total"]), fmt_n(motion_sum - rr["total"]), "Source rounding" if motion_sum != rr["total"] else "Match"),
        ("New YoY", fmt_pct(L5_TOTAL["new_yoy"]), fmt_pct(rr["new_yoy"]), "0.0 pp", "Match"),
        ("Renew YoY", fmt_pct(L5_TOTAL["renew_yoy"]), fmt_pct(rr["renew_yoy"]), "0.0 pp", "Match"),
        ("Total YoY", fmt_pct(L5_TOTAL["yoy"]), fmt_pct(rr["yoy"]), "0.0 pp", "Match"),
        ("TSS + Advanced Services", "1,873 + (−62)", "1,811", "0", "Match"),
        ("Commercial + Public Sector", "1,205 + 607 = 1,812", "1,811", "+1", "Source rounding"),
    ]
    table_shape = slide.shapes.add_table(
        len(rows), 5, Inches(0.45), Inches(1.28), Inches(12.4), Inches(4.55)
    )
    table = table_shape.table
    table.columns[0].width = Inches(3.35)
    table.columns[1].width = Inches(2.55)
    table.columns[2].width = Inches(2.15)
    table.columns[3].width = Inches(1.7)
    table.columns[4].width = Inches(2.65)
    for i, row in enumerate(rows):
        if i == 0:
            fill = CISCO_BLUE
            colors = [WHITE] * 5
            bold = True
        elif row[4] == "Match":
            fill = DARK_ROW if i % 2 else DARK_BANNER
            colors = [WHITE, BODY_TEXT, BODY_TEXT, GREEN, GREEN]
            bold = i in (4,)
        else:
            fill = DARK_ROW if i % 2 else DARK_BANNER
            colors = [WHITE, BODY_TEXT, BODY_TEXT, GOLD, GOLD]
            bold = False
        aligns = ["left", "right", "right", "right", "center"]
        for c, val in enumerate(row):
            fill_cell(table.cell(i, c), val, fill, colors[c], 11, bold or i == 0, aligns[c])

    add_textbox(
        slide, Inches(0.45), Inches(5.95), Inches(12.4), Inches(1.05),
        "Official totals match. New 623, Renewal 1,170, Unknown 19, region 1,811. "
        "Motion-line sum is 1,812 because three L6s (UP 1 / 4 / 5) round New+Renew+Unknown ±1 versus their Sub Total. "
        "Commercial 1,205 + Public Sector 607 = 1,812 versus the same 1,811 Grand Total. "
        "The attached file is a single worksheet (Sheet0) with stacked tables — there is no separate tab named Region Review. "
        "This comparison uses every Upper Plains row in that extract.",
        size=12, color=BODY_TEXT,
    )
    footer(slide, "7 / 7")


def build_pptx(path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    slide_title(prs)
    slide_kpis(prs)
    slide_chart(prs)
    slide_mix(prs)
    slide_table(prs)
    slide_context(prs)
    slide_region_review(prs)
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))
    return path


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

NAVY = "1A2B4A"
BLUE = "007BC7"
TEAL = "00A98E"
GOLD_H = "F0AB00"
WHITE_H = "FFFFFF"
ROW_A = "F4F7FB"
ROW_B = "FFFFFF"
RED_H = "B91C1C"
GREEN_H = "15803D"
HEADER_FONT = Font(name="Calibri", bold=True, color=WHITE_H, size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
LABEL_FONT = Font(name="Calibri", size=11, color="333333")
THIN = Border(
    left=Side(style="thin", color="D0D7E2"),
    right=Side(style="thin", color="D0D7E2"),
    top=Side(style="thin", color="D0D7E2"),
    bottom=Side(style="thin", color="D0D7E2"),
)


def _header_row(ws, row, headers, fills=None):
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row, i, h)
        fill_hex = (fills[i - 1] if fills else BLUE)
        cell.fill = PatternFill("solid", fgColor=fill_hex)
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[row].height = 22


def _num(cell, value, pct=False):
    cell.value = value
    cell.border = THIN
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.font = LABEL_FONT
    if value is None:
        cell.value = "—"
        cell.alignment = Alignment(horizontal="center")
        return
    if pct:
        cell.number_format = '+0.0%;-0.0%;—'
        if value is not None and value > 0:
            cell.font = Font(name="Calibri", size=11, color=GREEN_H)
        elif value is not None and value < 0:
            cell.font = Font(name="Calibri", size=11, color=RED_H)
    else:
        cell.number_format = '#,##0'


def _text(cell, value, bold=False, center=False):
    cell.value = value
    cell.border = THIN
    cell.font = Font(name="Calibri", size=11, bold=bold, color="333333")
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")


def _row_fill(ws, row, cols, hex_color):
    fill = PatternFill("solid", fgColor=hex_color)
    for c in range(1, cols + 1):
        ws.cell(row, c).fill = fill


def build_excel(path: Path) -> Path:
    wb = Workbook()

    # --- Sheet 1: L6 New vs Renew ---
    ws = wb.active
    ws.title = "L6 New vs Renew"
    ws.sheet_properties.tabColor = BLUE
    ws.merge_cells("A1:L1")
    ws["A1"] = "Upper Plains Region — L6 Actual Bookings, New vs Renewal"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A2:L2")
    ws["A2"] = (
        f"{SOURCE_TITLE}  |  {SOURCE_REFRESH}  |  Metric: {METRIC}  |  "
        f"Filter: {SOURCE_FILTER}  |  {SOURCE_SCOPE}  |  Source: {SOURCE_FILE}"
    )
    ws["A2"].font = Font(name="Calibri", size=9, italic=True, color="666666")
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 32

    headers = [
        "L6", "Short name", "New", "Renewal", "Unknown", "Total",
        "New mix", "Renew mix", "Unknown mix", "New YoY", "Renew YoY", "Total YoY",
    ]
    _header_row(ws, 4, headers, [BLUE, BLUE, TEAL, GOLD_H, "8A96A8", BLUE, TEAL, GOLD_H, "8A96A8", TEAL, GOLD_H, BLUE])

    for i, r in enumerate(L6_ROWS):
        row = 5 + i
        _row_fill(ws, row, 12, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws.cell(row, 1), r["l6"], bold=True)
        _text(ws.cell(row, 2), r["short"])
        _num(ws.cell(row, 3), r["new"])
        _num(ws.cell(row, 4), r["renew"])
        _num(ws.cell(row, 5), r["unknown"])
        _num(ws.cell(row, 6), r["total"])
        _num(ws.cell(row, 7), mix(r["new"], r["total"]), pct=True)
        _num(ws.cell(row, 8), mix(r["renew"], r["total"]), pct=True)
        _num(ws.cell(row, 9), mix(r["unknown"], r["total"]), pct=True)
        _num(ws.cell(row, 10), r["new_yoy"], pct=True)
        _num(ws.cell(row, 11), r["renew_yoy"], pct=True)
        _num(ws.cell(row, 12), r["yoy"], pct=True)

    total_row = 5 + len(L6_ROWS)
    _row_fill(ws, total_row, 12, BLUE)
    cell = ws.cell(total_row, 1, "UPPER PLAINS REGION")
    cell.font = HEADER_FONT
    cell.border = THIN
    ws.cell(total_row, 2, "").border = THIN
    ws.cell(total_row, 2).fill = PatternFill("solid", fgColor=BLUE)
    for col, val, pct in [
        (3, L5_TOTAL["new"], False),
        (4, L5_TOTAL["renew"], False),
        (5, L5_TOTAL["unknown"], False),
        (6, L5_TOTAL["total"], False),
        (7, mix(L5_TOTAL["new"], L5_TOTAL["total"]), True),
        (8, mix(L5_TOTAL["renew"], L5_TOTAL["total"]), True),
        (9, mix(L5_TOTAL["unknown"], L5_TOTAL["total"]), True),
        (10, L5_TOTAL["new_yoy"], True),
        (11, L5_TOTAL["renew_yoy"], True),
        (12, L5_TOTAL["yoy"], True),
    ]:
        c = ws.cell(total_row, col, val)
        c.font = HEADER_FONT
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.border = THIN
        c.alignment = Alignment(horizontal="right")
        c.number_format = '+0.0%;-0.0%;—' if pct else '#,##0'

    # Clustered bar chart on this sheet
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Actual Bookings by L6 — New vs Renewal"
    chart.y_axis.title = "Actual Bookings"
    chart.x_axis.title = None
    data = Reference(ws, min_col=3, min_row=4, max_col=4, max_row=4 + len(L6_ROWS))
    cats = Reference(ws, min_col=2, min_row=5, max_row=4 + len(L6_ROWS))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.style = 10
    chart.y_axis.numFmt = '#,##0'
    chart.legend.position = "b"
    chart.width = 22
    chart.height = 10
    ws.add_chart(chart, "A17")

    widths = [34, 18, 12, 12, 12, 12, 12, 12, 14, 12, 12, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:L{total_row - 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "1:4"
    ws.oddHeader.left.text = "Upper Plains L6 Actual Bookings — New vs Renewal"
    ws.oddFooter.left.text = f"{SOURCE_FILE}  |  {METRIC}  |  Cisco confidential"

    # --- Sheet 2: Components ---
    ws2 = wb.create_sheet("L6 Components")
    ws2.sheet_properties.tabColor = TEAL
    ws2.merge_cells("A1:J1")
    ws2["A1"] = "L6 Actual Bookings — source components (Oracle, POS, DSV, EIS adj, XaaS)"
    ws2["A1"].font = TITLE_FONT
    ws2.merge_cells("A2:J2")
    ws2["A2"] = "Component columns are the L6 subtotal rows from Order Lifecycle. New + Renew + Unknown may differ from Total by ±1 because of source rounding."
    ws2["A2"].font = Font(name="Calibri", size=9, italic=True, color="666666")
    _header_row(ws2, 4, ["L6", "New", "Renewal", "Unknown", "Total", "Oracle Actual", "POS", "DSV", "EIS Adj & Credit Memo", "XaaS"])
    for i, r in enumerate(L6_ROWS):
        row = 5 + i
        _row_fill(ws2, row, 10, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws2.cell(row, 1), r["l6"], bold=True)
        for col, key in enumerate(["new", "renew", "unknown", "total", "oracle", "pos", "dsv", "eis", "xaas"], start=2):
            _num(ws2.cell(row, col), r[key])
    tr = 5 + len(L6_ROWS)
    _row_fill(ws2, tr, 10, BLUE)
    c = ws2.cell(tr, 1, "UPPER PLAINS REGION")
    c.font = HEADER_FONT
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.border = THIN
    totals_comp = {
        2: L5_TOTAL["new"],
        3: L5_TOTAL["renew"],
        4: L5_TOTAL["unknown"],
        5: L5_TOTAL["total"],
        6: sum(r["oracle"] for r in L6_ROWS),
        7: sum(r["pos"] for r in L6_ROWS),
        8: sum(r["dsv"] for r in L6_ROWS),
        9: sum(r["eis"] for r in L6_ROWS),
        10: sum(r["xaas"] for r in L6_ROWS),
    }
    for col, val in totals_comp.items():
        cell = ws2.cell(tr, col, val)
        cell.font = HEADER_FONT
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.border = THIN
        cell.number_format = '#,##0'
        cell.alignment = Alignment(horizontal="right")
    for i, w in enumerate([34, 12, 12, 12, 12, 16, 10, 12, 24, 12], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A5"

    # --- Sheet 3: Service category ---
    ws3 = wb.create_sheet("Service Category")
    ws3.sheet_properties.tabColor = GOLD_H
    ws3["A1"] = "Service finance hierarchy summary — Actuals"
    ws3["A1"].font = TITLE_FONT
    ws3.merge_cells("A1:D1")
    _header_row(ws3, 3, ["L5", "Service Category", "Sales Motion", "Actuals", "YoY"])
    for i, (cat, motion, actuals, yoy) in enumerate(SERVICE_CATEGORY):
        row = 4 + i
        _row_fill(ws3, row, 5, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws3.cell(row, 1), "UPPER PLAINS REGION")
        _text(ws3.cell(row, 2), cat, bold=motion == "Sub Total")
        _text(ws3.cell(row, 3), motion, bold=motion == "Sub Total")
        _num(ws3.cell(row, 4), actuals)
        _num(ws3.cell(row, 5), yoy, pct=True)
    row = 4 + len(SERVICE_CATEGORY)
    _row_fill(ws3, row, 5, BLUE)
    for col, val in [(1, "UPPER PLAINS REGION"), (2, ""), (3, "Grand Total")]:
        c = ws3.cell(row, col, val)
        c.font = HEADER_FONT
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.border = THIN
    c = ws3.cell(row, 4, L5_TOTAL["total"])
    c.font = HEADER_FONT
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.border = THIN
    c.number_format = '#,##0'
    c = ws3.cell(row, 5, L5_TOTAL["yoy"])
    c.font = HEADER_FONT
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.border = THIN
    c.number_format = '+0.0%;-0.0%;—'
    for i, w in enumerate([24, 30, 14, 12, 12], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 4: Segment ---
    ws4 = wb.create_sheet("Segment")
    ws4.sheet_properties.tabColor = "8A96A8"
    ws4["A1"] = "Segment summary — Actuals"
    ws4["A1"].font = TITLE_FONT
    ws4.merge_cells("A1:D1")
    _header_row(ws4, 3, ["Segment", "Sales Motion", "Actuals", "YoY"])
    for i, (seg, motion, actuals, yoy) in enumerate(SEGMENT):
        row = 4 + i
        _row_fill(ws4, row, 4, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws4.cell(row, 1), seg, bold=motion in ("Total",))
        _text(ws4.cell(row, 2), motion, bold=motion == "Total")
        _num(ws4.cell(row, 3), actuals)
        _num(ws4.cell(row, 4), yoy, pct=True)
    row = 4 + len(SEGMENT)
    _row_fill(ws4, row, 4, BLUE)
    for col, val in [(1, "Grand Total"), (2, "")]:
        c = ws4.cell(row, col, val)
        c.font = HEADER_FONT
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.border = THIN
    c = ws4.cell(row, 3, L5_TOTAL["total"])
    c.font = HEADER_FONT
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.border = THIN
    c.number_format = '#,##0'
    c = ws4.cell(row, 4, L5_TOTAL["yoy"])
    c.font = HEADER_FONT
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.border = THIN
    c.number_format = '+0.0%;-0.0%;—'
    for i, w in enumerate([22, 16, 12, 12], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 5: Region Review compare ---
    ws_rr = wb.create_sheet("Region Review Compare", 0)
    ws_rr.sheet_properties.tabColor = "E53E3E"
    ws_rr.merge_cells("A1:G1")
    ws_rr["A1"] = "Upper Plains — L6 Actual Bookings vs region rollup (all Upper Plains rows)"
    ws_rr["A1"].font = TITLE_FONT
    ws_rr.merge_cells("A2:G2")
    ws_rr["A2"] = (
        "Filter: every Bookings Summary row has L5 = UPPER PLAINS REGION. "
        "Region Actuals = 'Actual Bookings- Service (My View)' block in Yearly-OrderLifecycle_DailyBookings.xlsx "
        "(single worksheet Sheet0; no separate tab named Region Review). Metric: Actual Bookings."
    )
    ws_rr["A2"].font = Font(name="Calibri", size=9, italic=True, color="666666")
    ws_rr.row_dimensions[2].height = 36

    _header_row(ws_rr, 4, ["Tie-out", "L6 (all Upper Plains)", "Region Actuals", "Variance", "Status"])
    l6_new = sum(r["new"] for r in L6_ROWS)
    l6_renew = sum(r["renew"] for r in L6_ROWS)
    l6_unk = sum(r["unknown"] for r in L6_ROWS)
    l6_total = sum(r["total"] for r in L6_ROWS)
    motion_sum = sum(v for _, _, v, _ in L6_MOTION_ROWS)
    tie_rows = [
        ("New", l6_new, REGION_REVIEW["new"]),
        ("Renewal", l6_renew, REGION_REVIEW["renew"]),
        ("Unknown", l6_unk, REGION_REVIEW["unknown"]),
        ("L6 subtotals (official)", l6_total, REGION_REVIEW["total"]),
        ("Motion lines summed", motion_sum, REGION_REVIEW["total"]),
    ]
    for i, (label, left, right) in enumerate(tie_rows):
        row = 5 + i
        var = left - right
        status = "Match" if var == 0 else "Source rounding"
        _row_fill(ws_rr, row, 5, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws_rr.cell(row, 1), label, bold=True)
        _num(ws_rr.cell(row, 2), left)
        _num(ws_rr.cell(row, 3), right)
        _num(ws_rr.cell(row, 4), var)
        _text(ws_rr.cell(row, 5), status, center=True)
        if var == 0:
            ws_rr.cell(row, 5).font = Font(name="Calibri", size=11, bold=True, color=GREEN_H)
        else:
            ws_rr.cell(row, 5).font = Font(name="Calibri", size=11, bold=True, color="B45309")

    ws_rr["A11"] = "All Upper Plains motion rows (L5 = UPPER PLAINS REGION)"
    ws_rr["A11"].font = Font(name="Calibri", bold=True, color=NAVY, size=13)
    _header_row(
        ws_rr, 12,
        ["L5", "L6", "Sales Motion", "Actual Bookings", "Region New", "Region Renew", "Region Total"],
    )
    for i, (l6, motion, actuals, _yoy) in enumerate(L6_MOTION_ROWS):
        row = 13 + i
        _row_fill(ws_rr, row, 7, ROW_A if i % 2 == 0 else ROW_B)
        _text(ws_rr.cell(row, 1), "UPPER PLAINS REGION")
        _text(ws_rr.cell(row, 2), l6, bold=True)
        _text(ws_rr.cell(row, 3), motion)
        _num(ws_rr.cell(row, 4), actuals)
        _num(ws_rr.cell(row, 5), REGION_REVIEW["new"])
        _num(ws_rr.cell(row, 6), REGION_REVIEW["renew"])
        _num(ws_rr.cell(row, 7), REGION_REVIEW["total"])
    last = 13 + len(L6_MOTION_ROWS)
    _row_fill(ws_rr, last, 7, BLUE)
    for col, val in [
        (1, "UPPER PLAINS REGION"),
        (2, "All L6s"),
        (3, "Motion sum"),
    ]:
        c = ws_rr.cell(last, col, val)
        c.font = HEADER_FONT
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.border = THIN
    for col, val in [(4, motion_sum), (5, REGION_REVIEW["new"]), (6, REGION_REVIEW["renew"]), (7, REGION_REVIEW["total"])]:
        c = ws_rr.cell(last, col, val)
        c.font = HEADER_FONT
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.border = THIN
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="right")

    note_row = last + 2
    ws_rr.merge_cells(start_row=note_row, start_column=1, end_row=note_row + 2, end_column=7)
    ws_rr.cell(
        note_row, 1,
        "Official New / Renewal / Unknown / Total match the region Actuals (623 / 1,170 / 19 / 1,811). "
        "Motion-line sum is 1,812 vs 1,811 Grand Total because UP 1, UP 4, and UP 5 round ±1 vs their Sub Total. "
        "Commercial 1,205 + Public Sector 607 = 1,812 vs the same Grand Total. UP 8 has no RENEW line in the source.",
    ).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rr.row_dimensions[note_row].height = 48
    for i, w in enumerate([24, 34, 16, 18, 14, 16, 14], start=1):
        ws_rr.column_dimensions[get_column_letter(i)].width = w
    ws_rr.freeze_panes = "A13"
    ws_rr.auto_filter.ref = f"A12:G{last - 1}"
    ws_rr.page_setup.orientation = "landscape"
    ws_rr.page_setup.fitToPage = True
    ws_rr.page_setup.fitToWidth = 1
    ws_rr.page_setup.fitToHeight = 1

    # --- Sheet 6: Notes ---
    ws5 = wb.create_sheet("Notes")
    ws5["A1"] = "Source and definitions"
    ws5["A1"].font = TITLE_FONT
    notes = [
        ("Source file", SOURCE_FILE),
        ("Report", SOURCE_TITLE),
        ("Refreshed", SOURCE_REFRESH),
        ("Hierarchy", SOURCE_SCOPE),
        ("Filter", SOURCE_FILTER),
        ("Metric used", "Actual Bookings (not Current Forecast or Plan — those columns are blank / zero in the extract)"),
        ("Motions", "NEW, RENEW, UNKNOWN as tagged in Order Lifecycle"),
        ("L5", "UPPER PLAINS REGION"),
        ("L6 list", "CCA_PS DAKOTAS UPPER PLAINS 1; CCA_UPPER PLAINS 1–8"),
        ("Rounding", "New + Renew + Unknown on a few L6s differs from the L6 Sub Total by ±1. Region total of 1,811 is the official Grand Total."),
        ("Forecast / Plan", "Not populated in this extract (shown as '-' / 0%). To-go vs forecast equals −Actuals."),
        ("Units", "Values are Actual Bookings as reported in Order Lifecycle (no unit conversion applied)."),
        ("Companion PPTX", "Upper_Plains_L6_New_vs_Renew_FY27YTD.pptx"),
        ("Region Review tab", "The extract is a single worksheet (Sheet0). There is no separate tab named Region Review. Comparison uses every Upper Plains row vs the region Actuals block (Actual Bookings- Service / My View)."),
        ("Region Review result", "Official New 623, Renewal 1,170, Unknown 19, total 1,811 match. Motion-line sum and Commercial+Public Sector each round +1 to 1,812."),
    ]
    _header_row(ws5, 3, ["Item", "Detail"])
    for i, (k, v) in enumerate(notes):
        row = 4 + i
        _text(ws5.cell(row, 1), k, bold=True)
        _text(ws5.cell(row, 2), v)
        _row_fill(ws5, row, 2, ROW_A if i % 2 == 0 else ROW_B)
        ws5.cell(row, 1).fill = PatternFill("solid", fgColor=ROW_A if i % 2 == 0 else ROW_B)
        ws5.cell(row, 2).fill = PatternFill("solid", fgColor=ROW_A if i % 2 == 0 else ROW_B)
    ws5.column_dimensions["A"].width = 22
    ws5.column_dimensions["B"].width = 140
    ws5.row_dimensions[2].height = 18

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    pptx_name = "Upper_Plains_L6_New_vs_Renew_FY27YTD.pptx"
    xlsx_name = "Upper_Plains_L6_New_vs_Renew_FY27YTD.xlsx"
    pptx_path = build_pptx(OUT_DIR / pptx_name)
    xlsx_path = build_excel(OUT_DIR / xlsx_name)
    for src in (pptx_path, xlsx_path):
        shutil.copy2(src, ARTIFACTS / src.name)
    print(f"Wrote {pptx_path}")
    print(f"Wrote {xlsx_path}")
    print(f"Copied both to {ARTIFACTS}")


if __name__ == "__main__":
    main()
