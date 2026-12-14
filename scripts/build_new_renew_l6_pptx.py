#!/usr/bin/env python3
"""Build a PPTX of NEW vs RENEW actual bookings by L6 from the yearly bookings Excel."""

from __future__ import annotations

import argparse
import re
from collections import OrderedDict
from pathlib import Path

import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

# --- palette ---
NAVY = RGBColor(0x0B, 0x1F, 0x3A)
NAVY_MID = RGBColor(0x14, 0x32, 0x56)
CYAN = RGBColor(0x00, 0x9B, 0xD4)  # NEW
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
OFF_WHITE = RGBColor(0xF4, 0xF7, 0xFA)
SLATE = RGBColor(0x4B, 0x55, 0x63)
MUTED = RGBColor(0x6B, 0x72, 0x80)
LINE = RGBColor(0xD7, 0xDE, 0xE5)
POS = RGBColor(0x15, 0x80, 0x3D)
NEG = RGBColor(0xC2, 0x41, 0x0C)
RENEW_BLUE = RGBColor(0x1B, 0x36, 0x5D)

SHORT_L6 = {
    "CCA_PS DAKOTAS UPPER PLAINS 1": "PS Dakotas 1",
    "CCA_UPPER PLAINS 1": "Upper Plains 1",
    "CCA_UPPER PLAINS 2": "Upper Plains 2",
    "CCA_UPPER PLAINS 3": "Upper Plains 3",
    "CCA_UPPER PLAINS 4": "Upper Plains 4",
    "CCA_UPPER PLAINS 5": "Upper Plains 5",
    "CCA_UPPER PLAINS 6": "Upper Plains 6",
    "CCA_UPPER PLAINS 7": "Upper Plains 7",
    "CCA_UPPER PLAINS 8": "Upper Plains 8",
}


def _set_run(run, text, size, bold=False, color=NAVY, font="Calibri"):
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text,
    size=12,
    bold=False,
    color=NAVY,
    align=PP_ALIGN.LEFT,
    anchor="t",
    wrap=True,
):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    body_pr = tf._txBody.find(qn("a:bodyPr"))
    body_pr.set("anchor", anchor)
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    _set_run(p.add_run(), text, size, bold, color)
    return box


def add_shape(slide, left, top, width, height, fill, line=None, rounded=False, adj=0.08):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(kind, left, top, width, height)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(0.75)
    if rounded:
        try:
            shp.adjustments[0] = adj
        except Exception:
            pass
    return shp


def _disable_shadow(shape):
    sp_pr = shape._element.spPr
    effect = sp_pr.find(qn("a:effectLst"))
    if effect is not None:
        sp_pr.remove(effect)


def _line_element(tag):
    ln = etree.Element(qn(tag))
    ln.set("w", "6350")
    solid = etree.SubElement(ln, qn("a:solidFill"))
    srgb = etree.SubElement(solid, qn("a:srgbClr"))
    srgb.set("val", "D7DEE5")
    return ln


def set_cell(cell, text, size=11, bold=False, color=NAVY, fill=None, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE):
    cell.text = ""
    tf = cell.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    run = p.runs[0] if p.runs else p.add_run()
    _set_run(run, text, size, bold, color)
    cell.vertical_anchor = anchor
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    # OOXML requires lnL/lnR/lnT/lnB before any fill on <a:tcPr>.
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        existing = tc_pr.find(qn(tag))
        if existing is not None:
            tc_pr.remove(existing)
    for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        tc_pr.insert(i, _line_element(tag))


def ensure_scaling(ax_elm, min_val=None, max_val=None):
    """Rebuild c:scaling in schema order: orientation, max, min."""
    scaling = ax_elm.find(qn("c:scaling"))
    if scaling is None:
        scaling = etree.Element(qn("c:scaling"))
        ax_id = ax_elm.find(qn("c:axId"))
        idx = list(ax_elm).index(ax_id) + 1 if ax_id is not None else 0
        ax_elm.insert(idx, scaling)
    for child in list(scaling):
        scaling.remove(child)
    orient = etree.SubElement(scaling, qn("c:orientation"))
    orient.set("val", "minMax")
    if max_val is not None:
        el = etree.SubElement(scaling, qn("c:max"))
        el.set("val", str(max_val))
    if min_val is not None:
        el = etree.SubElement(scaling, qn("c:min"))
        el.set("val", str(min_val))
    return scaling


def fmt_num(n):
    if n is None:
        return "—"
    if abs(n - round(n)) < 1e-9:
        return f"{int(round(n)):,}"
    return f"{n:,.1f}"


def fmt_pct(p, signed=True):
    if p is None:
        return "—"
    body = f"{p:,.1f}%" if abs(p) >= 1000 else f"{p:.1f}%"
    if signed and p > 0:
        return "+" + body
    return body


def mix_pair(new, renew):
    """Integer NEW/RENEW mix shares that sum to 100."""
    tot = new + renew
    if not tot:
        return 0, 0
    n = int(new / tot * 100 + 0.5)
    if n > 100:
        n = 100
    return n, 100 - n


def parse_pct(val):
    if val is None or val == "-" or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val) * 100 if abs(val) <= 1 else float(val)
    m = re.search(r"(-?\d+(?:\.\d+)?)", str(val))
    return float(m.group(1)) if m else None


def yoy_color(p):
    if p is None:
        return MUTED
    if p > 0:
        return POS
    if p < 0:
        return NEG
    return SLATE


def load_bookings(xlsx_path: Path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    title = (ws["A2"].value or "").strip()
    filt = (ws["A4"].value or "").strip()
    scope = (ws["C6"].value or "").strip()

    by_l6 = OrderedDict()
    for row in ws.iter_rows(min_row=8, max_col=17, values_only=True):
        l5, l6, motion, actual = row[0], row[1], row[2], row[3]
        yoy = row[16]
        if l5 != "UPPER PLAINS REGION" or not l6:
            # stop at first blank after the bookings block
            if l5 == "Grand Total":
                grand = {
                    "actual": actual,
                    "yoy": parse_pct(yoy),
                }
                break
            continue
        rec = by_l6.setdefault(
            l6,
            {
                "l6": l6,
                "short": SHORT_L6.get(l6, l6),
                "NEW": 0.0,
                "RENEW": 0.0,
                "UNKNOWN": 0.0,
                "total": 0.0,
                "yoy_new": None,
                "yoy_renew": None,
                "yoy_total": None,
            },
        )
        if motion in ("NEW", "RENEW", "UNKNOWN"):
            rec[motion] = float(actual or 0)
            if motion == "NEW":
                rec["yoy_new"] = parse_pct(yoy)
            elif motion == "RENEW":
                rec["yoy_renew"] = parse_pct(yoy)
        elif motion == "Sub Total":
            rec["total"] = float(actual or 0)
            rec["yoy_total"] = parse_pct(yoy)
    else:
        grand = {"actual": None, "yoy": None}

    # region motion totals from the second summary block
    region = {"NEW": 0.0, "RENEW": 0.0, "UNKNOWN": 0.0, "yoy_new": None, "yoy_renew": None}
    for row in ws.iter_rows(min_row=8, max_col=9, values_only=True):
        if row[0] == "UPPER PLAINS REGION" and row[1] in ("NEW", "RENEW", "UNKNOWN") and row[2] not in (
            "NEW",
            "RENEW",
            "UNKNOWN",
            "Sub Total",
        ):
            # this matches the "Actual Bookings- Service (My View)" block where
            # col B is Sales Motion and col C is Actuals (float)
            if isinstance(row[2], (int, float)):
                region[row[1]] = float(row[2])
                region[f"yoy_{row[1].lower()}"] = parse_pct(row[8])

    # Prefer summed L6 values for NEW/RENEW so the deck ties to the L6 table.
    summed = {"NEW": 0.0, "RENEW": 0.0, "UNKNOWN": 0.0}
    for rec in by_l6.values():
        for k in summed:
            summed[k] += rec[k]
    for k in summed:
        region[k] = summed[k]

    return {
        "title": title,
        "filter": filt,
        "scope": scope,
        "by_l6": by_l6,
        "region": region,
        "grand": grand,
    }


def add_header_footer(slide, prs, page, pages, footer):
    w, h = prs.slide_width, prs.slide_height
    add_shape(slide, 0, 0, w, Inches(0.08), CYAN)
    add_shape(slide, 0, Inches(0.08), w, Inches(0.62), NAVY)
    add_textbox(
        slide,
        Inches(0.4),
        Inches(0.14),
        Inches(10.4),
        Inches(0.5),
        "Actual bookings  ·  NEW and RENEW by L6  ·  Upper Plains  ·  Service YTD",
        size=16,
        bold=True,
        color=WHITE,
        anchor="ctr",
    )
    add_textbox(
        slide,
        Inches(11.0),
        Inches(0.14),
        Inches(1.9),
        Inches(0.5),
        f"{page} / {pages}",
        size=12,
        color=WHITE,
        align=PP_ALIGN.RIGHT,
        anchor="ctr",
    )
    add_shape(slide, 0, h - Inches(0.34), w, Inches(0.34), NAVY)
    add_textbox(
        slide,
        Inches(0.4),
        h - Inches(0.32),
        Inches(12.5),
        Inches(0.3),
        footer,
        size=9,
        color=RGBColor(0xC5, 0xD0, 0xDC),
        anchor="ctr",
    )


def style_chart(chart, new_color=CYAN, renew_color=RENEW_BLUE, stacked=False):
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(11)
    chart.legend.font.name = "Calibri"
    chart.legend.font.color.rgb = NAVY

    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.gap_width = 60 if stacked else 70
    plot.overlap = 100 if stacked else 0
    dls = plot.data_labels
    dls.font.size = Pt(9)
    dls.font.bold = True
    dls.font.color.rgb = NAVY
    dls.font.name = "Calibri"
    dls.number_format = '0"%"' if stacked else "#,##0"
    try:
        dls.position = XL_LABEL_POSITION.CENTER if stacked else XL_LABEL_POSITION.OUTSIDE_END
    except Exception:
        pass

    value = chart.value_axis
    value.has_major_gridlines = True
    value.major_gridlines.format.line.color.rgb = LINE
    value.tick_labels.font.size = Pt(10)
    value.tick_labels.font.color.rgb = SLATE
    value.tick_labels.font.name = "Calibri"
    value.tick_labels.number_format = '0"%"' if stacked else "#,##0"
    value.format.line.color.rgb = LINE
    value.has_title = False

    cat = chart.category_axis
    cat.has_major_gridlines = False
    cat.tick_labels.font.size = Pt(10)
    cat.tick_labels.font.color.rgb = NAVY
    cat.tick_labels.font.name = "Calibri"
    cat.format.line.color.rgb = LINE
    cat.has_title = False

    for series, color in zip(chart.series, (new_color, renew_color)):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color
        series.format.line.fill.background()

    if stacked:
        ensure_scaling(value._element, min_val=0, max_val=100)
    else:
        ensure_scaling(value._element)
    ensure_scaling(cat._element)


def build(xlsx_path: Path, out_path: Path):
    data = load_bookings(xlsx_path)
    by_l6 = data["by_l6"]
    region = data["region"]
    grand_total = data["grand"]["actual"] or (region["NEW"] + region["RENEW"] + region["UNKNOWN"])
    new_share = region["NEW"] / grand_total * 100 if grand_total else 0
    renew_share = region["RENEW"] / grand_total * 100 if grand_total else 0
    mix_ratio = region["RENEW"] / region["NEW"] if region["NEW"] else None

    chart_rows = sorted(
        [r for r in by_l6.values() if r["NEW"] or r["RENEW"] or r["UNKNOWN"]],
        key=lambda r: (r["total"] or (r["NEW"] + r["RENEW"])),
        reverse=True,
    )
    zero_rows = [r for r in by_l6.values() if not (r["NEW"] or r["RENEW"] or r["UNKNOWN"])]

    top_new = max(by_l6.values(), key=lambda r: r["NEW"])
    top_renew = max(by_l6.values(), key=lambda r: r["RENEW"])

    footer = (
        "Metric: Actual bookings  ·  Source: Yearly-OrderLifecycle_DailyBookings.xlsx  ·  "
        "Service Annual Actuals  ·  DEC FY2027  ·  Refreshed 13 Dec 2026 8:00 PM PST (11:00 PM EST)"
    )

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    pages = 4

    # ----- Slide 1: title -----
    s = prs.slides.add_slide(blank)
    add_shape(s, 0, 0, prs.slide_width, prs.slide_height, NAVY)
    add_shape(s, 0, 0, Inches(0.18), prs.slide_height, CYAN)
    add_textbox(
        s,
        Inches(0.7),
        Inches(1.15),
        Inches(12),
        Inches(0.35),
        "ORDER LIFECYCLE  /  DAILY BOOKINGS",
        size=13,
        bold=True,
        color=CYAN,
    )
    add_textbox(
        s,
        Inches(0.7),
        Inches(1.5),
        Inches(12),
        Inches(0.9),
        "NEW and RENEW by L6",
        size=40,
        bold=True,
        color=WHITE,
    )
    add_textbox(
        s,
        Inches(0.7),
        Inches(2.4),
        Inches(12),
        Inches(0.45),
        "Actual bookings  ·  Upper Plains Region  ·  Heartland–Gulf Commercial Operation",
        size=16,
        color=RGBColor(0xC5, 0xD0, 0xDC),
    )
    add_shape(s, Inches(0.7), Inches(2.95), Inches(2.2), Inches(0.06), CYAN)

    headline = [
        ("NEW actual bookings", fmt_num(region["NEW"]), region["yoy_new"]),
        ("RENEW actual bookings", fmt_num(region["RENEW"]), region["yoy_renew"]),
        ("Actual bookings", fmt_num(grand_total), data["grand"]["yoy"]),
    ]
    yoy_on_navy = {True: RGBColor(0x86, 0xEF, 0xAC), False: RGBColor(0xFD, 0xBA, 0x74)}
    x = Inches(0.7)
    for label, value, yoy in headline:
        add_textbox(s, x, Inches(3.2), Inches(3.6), Inches(0.28), label.upper(), size=12, bold=True, color=CYAN)
        add_textbox(s, x, Inches(3.48), Inches(3.6), Inches(0.55), value, size=32, bold=True, color=WHITE)
        tone = yoy_on_navy[yoy > 0] if yoy is not None else RGBColor(0xC5, 0xD0, 0xDC)
        add_textbox(s, x, Inches(4.05), Inches(3.6), Inches(0.3), f"YoY {fmt_pct(yoy)}", size=14, color=tone)
        x += Inches(3.9)

    facts = [
        ("Period", "FY2027 YTD  ·  December"),
        ("Metric", "Actual bookings"),
        ("Grain", "L6 sales territories"),
        ("Refresh", "13 Dec 2026, 8:00 PM PST"),
    ]
    x = Inches(0.7)
    for label, value in facts:
        add_textbox(s, x, Inches(4.7), Inches(2.9), Inches(0.28), label.upper(), size=10, bold=True, color=CYAN)
        add_textbox(s, x, Inches(4.98), Inches(2.9), Inches(0.4), value, size=13, color=WHITE)
        x += Inches(3.05)

    add_textbox(
        s,
        Inches(0.7),
        Inches(6.55),
        Inches(12),
        Inches(0.4),
        "YTD −38%  ·  101 of 265 days  ·  Service / Annual  ·  Actual bookings",
        size=12,
        color=RGBColor(0x9A, 0xB0, 0xC2),
    )

    # ----- Slide 2: snapshot -----
    s = prs.slides.add_slide(blank)
    add_shape(s, 0, 0, prs.slide_width, prs.slide_height, OFF_WHITE)
    add_header_footer(s, prs, 1, pages, footer)
    add_textbox(
        s,
        Inches(0.4),
        Inches(0.82),
        Inches(12.5),
        Inches(0.4),
        "Actual bookings — region snapshot",
        size=22,
        bold=True,
        color=NAVY,
    )

    cards = [
        ("Actual bookings", fmt_num(grand_total), f"YoY {fmt_pct(data['grand']['yoy'])}", yoy_color(data["grand"]["yoy"]), NAVY),
        ("NEW", fmt_num(region["NEW"]), f"{new_share:.1f}% of total  ·  YoY {fmt_pct(region['yoy_new'])}", yoy_color(region["yoy_new"]), CYAN),
        ("RENEW", fmt_num(region["RENEW"]), f"{renew_share:.1f}% of total  ·  YoY {fmt_pct(region['yoy_renew'])}", yoy_color(region["yoy_renew"]), RENEW_BLUE),
        ("RENEW / NEW", f"{mix_ratio:.1f}x" if mix_ratio else "—", f"Unknown {fmt_num(region['UNKNOWN'])} not in mix", MUTED, NAVY_MID),
    ]
    card_w = Inches(3.0)
    gap = Inches(0.18)
    start = Inches(0.4)
    for i, (label, value, sub, sub_color, accent) in enumerate(cards):
        left = start + i * (card_w + gap)
        card = add_shape(s, left, Inches(1.32), card_w, Inches(1.55), WHITE, rounded=True, adj=0.06)
        _disable_shadow(card)
        add_shape(s, left, Inches(1.32), Inches(0.10), Inches(1.55), accent)
        add_textbox(s, left + Inches(0.28), Inches(1.40), card_w - Inches(0.4), Inches(0.28), label.upper(), size=11, bold=True, color=MUTED)
        add_textbox(s, left + Inches(0.28), Inches(1.68), card_w - Inches(0.4), Inches(0.62), value, size=28, bold=True, color=NAVY)
        add_textbox(s, left + Inches(0.28), Inches(2.32), card_w - Inches(0.4), Inches(0.4), sub, size=11, color=sub_color)

    takeaway = (
        f"Actual bookings: RENEW {fmt_num(region['RENEW'])} vs NEW {fmt_num(region['NEW'])}. "
        f"Both are down year over year; NEW is weaker ({fmt_pct(region['yoy_new'])}) than RENEW ({fmt_pct(region['yoy_renew'])}). "
        f"Largest NEW is {top_new['short']} ({fmt_num(top_new['NEW'])}). "
        f"Largest RENEW is {top_renew['short']} ({fmt_num(top_renew['RENEW'])})."
    )
    box = add_shape(s, Inches(0.4), Inches(3.05), Inches(12.53), Inches(0.85), WHITE, rounded=True, adj=0.04)
    _disable_shadow(box)
    add_shape(s, Inches(0.4), Inches(3.05), Inches(0.10), Inches(0.85), CYAN)
    add_textbox(s, Inches(0.7), Inches(3.12), Inches(12.0), Inches(0.22), "TAKEAWAY", size=10, bold=True, color=CYAN)
    add_textbox(s, Inches(0.7), Inches(3.34), Inches(12.0), Inches(0.48), takeaway, size=13, color=NAVY)

    # Rank table of L6
    add_textbox(s, Inches(0.4), Inches(4.02), Inches(12.5), Inches(0.32), "Actual bookings by L6, ranked", size=14, bold=True, color=NAVY)

    ranked = [r for r in chart_rows]
    rows_n = len(ranked) + 1
    table_shape = s.shapes.add_table(rows_n, 6, Inches(0.4), Inches(4.38), Inches(12.53), Inches(0.32 * rows_n))
    table = table_shape.table
    table.columns[0].width = Inches(3.3)
    table.columns[1].width = Inches(1.7)
    table.columns[2].width = Inches(1.7)
    table.columns[3].width = Inches(1.7)
    table.columns[4].width = Inches(2.06)
    table.columns[5].width = Inches(2.07)

    headers = ["L6", "NEW", "RENEW", "Actual bookings", "NEW mix", "RENEW mix"]
    for j, h in enumerate(headers):
        set_cell(table.cell(0, j), h, size=10, bold=True, color=WHITE, fill=NAVY, align=PP_ALIGN.RIGHT if j else PP_ALIGN.LEFT)

    for i, rec in enumerate(ranked, start=1):
        tot_nr = rec["NEW"] + rec["RENEW"]
        tot = rec["total"] or tot_nr
        n_mix, r_mix = mix_pair(rec["NEW"], rec["RENEW"])
        fill = WHITE if i % 2 else RGBColor(0xEB, 0xF2, 0xF7)
        set_cell(table.cell(i, 0), rec["short"], size=11, color=NAVY, fill=fill, align=PP_ALIGN.LEFT)
        set_cell(table.cell(i, 1), fmt_num(rec["NEW"]), size=11, color=NAVY, fill=fill)
        set_cell(table.cell(i, 2), fmt_num(rec["RENEW"]), size=11, color=NAVY, fill=fill)
        set_cell(table.cell(i, 3), fmt_num(tot), size=11, bold=True, color=NAVY, fill=fill)
        set_cell(table.cell(i, 4), f"{n_mix}%" if tot_nr else "—", size=11, color=NAVY, fill=fill)
        set_cell(table.cell(i, 5), f"{r_mix}%" if tot_nr else "—", size=11, color=NAVY, fill=fill)

    # ----- Slide 3: clustered column -----
    s = prs.slides.add_slide(blank)
    add_shape(s, 0, 0, prs.slide_width, prs.slide_height, OFF_WHITE)
    add_header_footer(s, prs, 2, pages, footer)
    add_textbox(
        s,
        Inches(0.4),
        Inches(0.82),
        Inches(12.5),
        Inches(0.36),
        "Actual bookings by L6 — NEW vs RENEW",
        size=22,
        bold=True,
        color=NAVY,
    )
    add_textbox(
        s,
        Inches(0.4),
        Inches(1.18),
        Inches(12.5),
        Inches(0.3),
        "Metric: Actual bookings. Clustered columns, ranked by Actual bookings. Zero L6s are omitted and listed in the footnote.",
        size=12,
        color=SLATE,
    )

    chart_data = CategoryChartData()
    chart_data.categories = [r["short"] for r in chart_rows]
    chart_data.add_series("NEW", [r["NEW"] for r in chart_rows])
    chart_data.add_series("RENEW", [r["RENEW"] for r in chart_rows])
    chart = s.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.3),
        Inches(1.48),
        Inches(12.7),
        Inches(5.2),
        chart_data,
    ).chart
    style_chart(chart)
    chart.value_axis.has_title = True
    title_p = chart.value_axis.axis_title.text_frame.paragraphs[0]
    title_p.text = "Actual bookings"
    for run in title_p.runs:
        run.font.size = Pt(11)
        run.font.bold = False
        run.font.name = "Calibri"
        run.font.color.rgb = SLATE
    ensure_scaling(chart.value_axis._element)
    ensure_scaling(chart.category_axis._element)

    zero_note = (
        "Not shown (zero actual bookings): " + ", ".join(r["short"] for r in zero_rows) + "."
        if zero_rows
        else ""
    )
    unk_note = " Unknown is excluded from the bars (region unknown = " + fmt_num(region["UNKNOWN"]) + ")."
    add_textbox(
        s,
        Inches(0.4),
        Inches(6.72),
        Inches(12.5),
        Inches(0.28),
        zero_note + unk_note,
        size=10,
        color=MUTED,
    )

    # ----- Slide 4: full table with YoY -----
    s = prs.slides.add_slide(blank)
    add_shape(s, 0, 0, prs.slide_width, prs.slide_height, OFF_WHITE)
    add_header_footer(s, prs, 3, pages, footer)
    add_textbox(
        s,
        Inches(0.4),
        Inches(0.82),
        Inches(12.5),
        Inches(0.36),
        "Actual bookings by L6 — NEW, RENEW, mix, and YoY",
        size=22,
        bold=True,
        color=NAVY,
    )
    add_textbox(
        s,
        Inches(0.4),
        Inches(1.18),
        Inches(12.5),
        Inches(0.28),
        "Values are Actual bookings. Mix is NEW or RENEW as a share of that L6’s NEW+RENEW. Unknown is shown separately and is not in the mix.",
        size=12,
        color=SLATE,
    )

    headers = [
        "L6",
        "NEW",
        "NEW YoY",
        "RENEW",
        "RENEW YoY",
        "Actual bookings",
        "NEW mix",
        "RENEW mix",
        "Unknown",
    ]
    body = list(by_l6.values())
    nrows = len(body) + 2  # header + total
    table_shape = s.shapes.add_table(nrows, len(headers), Inches(0.35), Inches(1.55), Inches(12.63), Inches(0.42 * nrows))
    table = table_shape.table
    widths = [3.15, 1.05, 1.1, 1.1, 1.2, 1.2, 1.1, 1.2, 1.53]
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w)

    for j, h in enumerate(headers):
        set_cell(
            table.cell(0, j),
            h,
            size=10,
            bold=True,
            color=WHITE,
            fill=NAVY,
            align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT,
        )

    for i, rec in enumerate(body, start=1):
        tot_nr = rec["NEW"] + rec["RENEW"]
        n_mix, r_mix = mix_pair(rec["NEW"], rec["RENEW"])
        fill = WHITE if i % 2 else RGBColor(0xEB, 0xF2, 0xF7)
        values = [
            (rec["l6"], NAVY, PP_ALIGN.LEFT, False),
            (fmt_num(rec["NEW"]), NAVY, PP_ALIGN.RIGHT, False),
            (fmt_pct(rec["yoy_new"]), yoy_color(rec["yoy_new"]), PP_ALIGN.RIGHT, False),
            (fmt_num(rec["RENEW"]), NAVY, PP_ALIGN.RIGHT, False),
            (fmt_pct(rec["yoy_renew"]), yoy_color(rec["yoy_renew"]), PP_ALIGN.RIGHT, False),
            (fmt_num(rec["total"] or tot_nr), NAVY, PP_ALIGN.RIGHT, True),
            (f"{n_mix}%" if tot_nr else "—", NAVY, PP_ALIGN.RIGHT, False),
            (f"{r_mix}%" if tot_nr else "—", NAVY, PP_ALIGN.RIGHT, False),
            (fmt_num(rec["UNKNOWN"]), MUTED if rec["UNKNOWN"] == 0 else NAVY, PP_ALIGN.RIGHT, False),
        ]
        for j, (text, color, align, bold) in enumerate(values):
            set_cell(table.cell(i, j), text, size=10 if j == 0 else 11, bold=bold, color=color, fill=fill, align=align)

    tot_nr = region["NEW"] + region["RENEW"]
    n_mix_tot, r_mix_tot = mix_pair(region["NEW"], region["RENEW"])
    total_row = [
        ("Region total", WHITE, PP_ALIGN.LEFT),
        (fmt_num(region["NEW"]), WHITE, PP_ALIGN.RIGHT),
        (fmt_pct(region["yoy_new"]), WHITE, PP_ALIGN.RIGHT),
        (fmt_num(region["RENEW"]), WHITE, PP_ALIGN.RIGHT),
        (fmt_pct(region["yoy_renew"]), WHITE, PP_ALIGN.RIGHT),
        (fmt_num(grand_total), WHITE, PP_ALIGN.RIGHT),
        (f"{n_mix_tot}%", WHITE, PP_ALIGN.RIGHT),
        (f"{r_mix_tot}%", WHITE, PP_ALIGN.RIGHT),
        (fmt_num(region["UNKNOWN"]), WHITE, PP_ALIGN.RIGHT),
    ]
    last = nrows - 1
    for j, (text, color, align) in enumerate(total_row):
        set_cell(table.cell(last, j), text, size=11, bold=True, color=color, fill=NAVY_MID, align=align)

    add_textbox(
        s,
        Inches(0.4),
        Inches(6.55),
        Inches(12.5),
        Inches(0.42),
        "Reported Actual bookings grand total is "
        + fmt_num(grand_total)
        + f" (NEW {fmt_num(region['NEW'])} + RENEW {fmt_num(region['RENEW'])} + unknown {fmt_num(region['UNKNOWN'])} "
        "round to 1,812). Component rows are already rounded in the source. "
        "Upper Plains 4 RENEW YoY (+2,732.9%) is from a small prior-year base and is shown as reported.",
        size=11,
        color=SLATE,
    )

    s = prs.slides.add_slide(blank)
    add_shape(s, 0, 0, prs.slide_width, prs.slide_height, OFF_WHITE)
    add_header_footer(s, prs, 4, pages, footer)
    add_textbox(
        s,
        Inches(0.4),
        Inches(0.82),
        Inches(12.5),
        Inches(0.36),
        "Actual bookings mix by L6 and contribution to region NEW / RENEW",
        size=20,
        bold=True,
        color=NAVY,
    )

    # Bar charts plot the first category at the bottom; reverse so the largest L6 is on top.
    mix_rows = list(reversed(chart_rows))
    mix_data = CategoryChartData()
    mix_data.categories = [r["short"] for r in mix_rows]
    mix_new, mix_renew = zip(*(mix_pair(r["NEW"], r["RENEW"]) for r in mix_rows))
    mix_data.add_series("NEW share", list(mix_new))
    mix_data.add_series("RENEW share", list(mix_renew))
    chart = s.shapes.add_chart(
        XL_CHART_TYPE.BAR_STACKED,
        Inches(0.25),
        Inches(1.2),
        Inches(7.4),
        Inches(5.5),
        mix_data,
    ).chart
    style_chart(chart, stacked=True)

    # contribution callouts
    panel = add_shape(s, Inches(7.85), Inches(1.35), Inches(5.05), Inches(5.2), WHITE, rounded=True, adj=0.04)
    _disable_shadow(panel)
    add_textbox(s, Inches(8.1), Inches(1.5), Inches(4.6), Inches(0.32), "CONTRIBUTION", size=11, bold=True, color=CYAN)
    add_textbox(
        s,
        Inches(8.1),
        Inches(1.82),
        Inches(4.6),
        Inches(0.7),
        "Share of region NEW and RENEW coming from each L6.",
        size=12,
        color=SLATE,
    )

    contrib = sorted(chart_rows, key=lambda r: r["NEW"] + r["RENEW"], reverse=True)
    y = Inches(2.55)
    add_textbox(s, Inches(8.1), y, Inches(2.0), Inches(0.28), "L6", size=10, bold=True, color=MUTED)
    add_textbox(s, Inches(10.15), y, Inches(1.15), Inches(0.28), "% of NEW", size=10, bold=True, color=CYAN, align=PP_ALIGN.RIGHT)
    add_textbox(s, Inches(11.3), y, Inches(1.35), Inches(0.28), "% of RENEW", size=10, bold=True, color=RENEW_BLUE, align=PP_ALIGN.RIGHT)
    y += Inches(0.32)
    for rec in contrib:
        n_c = rec["NEW"] / region["NEW"] * 100 if region["NEW"] else 0
        r_c = rec["RENEW"] / region["RENEW"] * 100 if region["RENEW"] else 0
        add_textbox(s, Inches(8.1), y, Inches(2.0), Inches(0.28), rec["short"], size=12, color=NAVY)
        add_textbox(s, Inches(10.15), y, Inches(1.15), Inches(0.28), f"{n_c:.0f}%", size=12, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        add_textbox(s, Inches(11.3), y, Inches(1.35), Inches(0.28), f"{r_c:.0f}%", size=12, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
        y += Inches(0.36)

    add_textbox(
        s,
        Inches(8.1),
        Inches(5.85),
        Inches(4.6),
        Inches(0.5),
        f"PS Dakotas 1 is {top_renew['RENEW'] / region['RENEW'] * 100:.0f}% of region RENEW. "
        f"{top_new['short']} is {top_new['NEW'] / region['NEW'] * 100:.0f}% of region NEW.",
        size=12,
        color=SLATE,
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(out_path)
    return data


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--xlsx",
        default="",
    )
    parser.add_argument(
        "--out",
        default=str(Path(__file__).resolve().parents[1] / "deliverables" / "NEW_and_RENEW_by_L6.pptx"),
    )
    args = parser.parse_args()
    candidates = [
        Path(args.xlsx) if args.xlsx else None,
        Path("/home/ubuntu/.cursor/projects/agent-repos-cxvx/uploads/Yearly-OrderLifecycle_DailyBookings_2b72.xlsx"),
        Path(__file__).resolve().parents[1] / "deliverables" / "Yearly-OrderLifecycle_DailyBookings.xlsx",
    ]
    xlsx = next((p for p in candidates if p and p.exists()), None)
    if xlsx is None:
        raise SystemExit("Could not find the yearly bookings Excel. Pass --xlsx.")
    data = build(xlsx, Path(args.out))
    print(f"Wrote {args.out}")
    print("L6 count:", len(data["by_l6"]))
    print("NEW", data["region"]["NEW"], "RENEW", data["region"]["RENEW"], "UNK", data["region"]["UNKNOWN"])


if __name__ == "__main__":
    main()
