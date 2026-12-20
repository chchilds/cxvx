#!/usr/bin/env python3
"""Build the Children's Nebraska Year 1 executive summary PPTX.

Sources: 90-day delivery plan, monthly status reviews (Feb–Jun 2026),
QBR 1, activity tracker, and 90-day project tracker.
"""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree


# --- theme -----------------------------------------------------------------
NAVY = RGBColor(0x04, 0x1C, 0x2C)
NAVY_MID = RGBColor(0x0B, 0x2E, 0x45)
CYAN = RGBColor(0x00, 0x97, 0xC4)
CYAN_DK = RGBColor(0x00, 0x78, 0xA8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
OFF = RGBColor(0xF4, 0xF7, 0xFA)
CARD = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1B, 0x25, 0x2F)
MUTED = RGBColor(0x5B, 0x67, 0x75)
LINE = RGBColor(0xD5, 0xDE, 0xE7)
GREEN = RGBColor(0x1B, 0x7A, 0x4A)
GREEN_BG = RGBColor(0xE6, 0xF5, 0xEC)
AMBER = RGBColor(0xB8, 0x6E, 0x00)
AMBER_BG = RGBColor(0xFD, 0xF3, 0xDC)
RED = RGBColor(0xB4, 0x23, 0x18)
RED_BG = RGBColor(0xFB, 0xE8, 0xE6)
BLUE_BG = RGBColor(0xE6, 0xF4, 0xFA)
SLATE = RGBColor(0x3D, 0x4F, 0x5F)

FONT = "Calibri"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

OUT = Path(__file__).resolve().parent / "F39374_Childrens_Nebraska_Year1_Executive_Summary.pptx"


def set_no_line(shape) -> None:
    shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except Exception:
        pass


def fill(shape, color: RGBColor) -> None:
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    set_no_line(shape)


def round_rect(slide, l, t, w, h, color, adj=0.08):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    fill(sh, color)
    try:
        sh.adjustments[0] = adj
    except Exception:
        pass
    return sh


def rect(slide, l, t, w, h, color):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    fill(sh, color)
    return sh


def _set_run(run, text, size, color, bold=False, italic=False, font=FONT):
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    # Force latin/cs/ea typeface so LibreOffice and PowerPoint agree
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "cs", "ea"):
        el = rPr.find(qn(f"a:{tag}"))
        if el is None:
            el = etree.SubElement(rPr, qn(f"a:{tag}"))
        el.set("typeface", font)


def textbox(
    slide,
    l,
    t,
    w,
    h,
    text,
    size=12,
    color=INK,
    bold=False,
    italic=False,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    wrap=True,
    margin=0.06,
):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    _set_run(p.add_run(), text, size, color, bold, italic)
    return box


def multiline(
    slide,
    l,
    t,
    w,
    h,
    lines,
    default_size=12,
    default_color=INK,
    align=PP_ALIGN.LEFT,
    anchor=MSO_ANCHOR.TOP,
    spacing=6,
    margin=0.08,
):
    """lines: list of str or dicts with keys text,size,color,bold,italic."""
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    for i, line in enumerate(lines):
        if isinstance(line, str):
            line = {"text": line}
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = line.get("align", align)
        p.space_before = Pt(line.get("before", 0))
        p.space_after = Pt(line.get("after", spacing))
        p.line_spacing = 1.05
        _set_run(
            p.add_run(),
            line.get("text", ""),
            line.get("size", default_size),
            line.get("color", default_color),
            line.get("bold", False),
            line.get("italic", False),
        )
    return box


def pill(slide, l, t, w, h, label, fg, bg, size=10):
    sh = round_rect(slide, l, t, w, h, bg, adj=0.5)
    textbox(slide, l, t, w, h, label, size=size, color=fg, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin=0.02)
    return sh


def footer(slide, page, total=5, dark=False):
    c = RGBColor(0x9A, 0xB0, 0xC0) if dark else MUTED
    line_c = RGBColor(0x1A, 0x3A, 0x52) if dark else LINE
    rect(slide, Inches(0.42), Inches(7.18), Inches(12.5), Inches(0.012), line_c)
    textbox(
        slide,
        Inches(0.42),
        Inches(7.20),
        Inches(9.4),
        Inches(0.26),
        "Cisco Confidential  ·  Children's Nebraska  ·  PID F39374  ·  Lifecycle Services",
        size=10,
        color=c,
        anchor=MSO_ANCHOR.MIDDLE,
        margin=0,
    )
    textbox(
        slide,
        Inches(10.0),
        Inches(7.20),
        Inches(2.9),
        Inches(0.26),
        f"Year 1 Executive Summary   {page} / {total}",
        size=10,
        color=c,
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.MIDDLE,
        margin=0,
    )


def notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


def header_bar(slide, kicker, title):
    rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), CYAN)
    rect(slide, Inches(0), Inches(0.08), SLIDE_W, Inches(0.92), NAVY)
    textbox(slide, Inches(0.42), Inches(0.12), Inches(12.5), Inches(0.26), kicker, size=11, color=CYAN, bold=True, margin=0)
    textbox(slide, Inches(0.42), Inches(0.36), Inches(12.5), Inches(0.52), title, size=26, color=WHITE, bold=True, margin=0)


def kpi_tile(slide, l, t, w, h, value, label, sub=""):
    round_rect(slide, l, t, w, h, WHITE, adj=0.08)
    rect(slide, l, t, Inches(0.08), h, CYAN)
    textbox(slide, l + Inches(0.18), t + Inches(0.12), w - Inches(0.28), Inches(0.46), value, size=22, color=WHITE if False else NAVY, bold=True, margin=0)
    textbox(slide, l + Inches(0.18), t + Inches(0.54), w - Inches(0.28), Inches(0.32), label, size=11, color=INK, bold=True, margin=0)
    if sub:
        textbox(slide, l + Inches(0.18), t + Inches(0.82), w - Inches(0.28), Inches(0.28), sub, size=10, color=MUTED, margin=0)


# --- slides ----------------------------------------------------------------
def slide_1(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    rect(slide, 0, 0, SLIDE_W, Inches(0.10), CYAN)

    textbox(slide, Inches(0.48), Inches(0.28), Inches(12.4), Inches(0.28),
            "CISCO LIFECYCLE SERVICES  ·  PID F39374  ·  AS OF 9 DECEMBER 2026",
            size=11, color=CYAN, bold=True, margin=0)

    textbox(slide, Inches(0.48), Inches(0.62), Inches(12.4), Inches(0.62),
            "Children's Nebraska", size=36, color=WHITE, bold=True, margin=0)
    textbox(slide, Inches(0.48), Inches(1.22), Inches(12.4), Inches(0.40),
            "Data Center & Wireless Delivery  —  Year 1 Executive Summary",
            size=20, color=RGBColor(0xC5, 0xE8, 0xF5), margin=0)

    multiline(
        slide,
        Inches(0.48), Inches(1.72), Inches(12.4), Inches(0.72),
        [
            {"text": "Year 1 established a single wireless and data-center operating baseline, completed two SD-WAN clinic cutovers,", "size": 15, "color": WHITE, "after": 2},
            {"text": "and is now entering a hospital-mandated year-end change freeze before Year 2 SDA and WLC upgrades.", "size": 15, "color": WHITE, "after": 0},
        ],
        spacing=0,
        margin=0,
    )

    pill(slide, Inches(0.48), Inches(2.50), Inches(2.55), Inches(0.32), "ON TRACK INTO YEAR 2", WHITE, GREEN, size=10)
    pill(slide, Inches(3.16), Inches(2.50), Inches(3.55), Inches(0.32), "CLINICAL FREEZE  13 DEC – 4 JAN", NAVY, RGBColor(0xF6, 0xC3, 0x4A), size=10)
    pill(slide, Inches(6.84), Inches(2.50), Inches(2.85), Inches(0.32), "ISE WORKSTREAM ON HOLD", WHITE, RED, size=10)

    kpis = [
        ("500+", "Access points tuned", "Hospital + clinic RF"),
        ("95%+", "Wireless client health", "June  ·  91% in May"),
        ("6", "Wi-Fi 7 WLCs delivered", "March hardware arrival"),
        ("2", "Data centers baselined", "MDC and STC"),
        ("1,200+", "Nodes in Cisco IQ", "Onboarded August"),
    ]
    x0, w, gap = 0.48, 2.38, 0.14
    for i, (val, lab, sub) in enumerate(kpis):
        l = Inches(x0 + i * (w + gap))
        t = Inches(3.02)
        h = Inches(1.42)
        round_rect(slide, l, t, Inches(w), h, RGBColor(0x0E, 0x35, 0x4F), adj=0.08)
        rect(slide, l, t, Inches(0.08), h, CYAN)
        textbox(slide, l + Inches(0.18), t + Inches(0.12), Inches(w - 0.28), Inches(0.48), val, size=26, color=WHITE, bold=True, margin=0)
        textbox(slide, l + Inches(0.18), t + Inches(0.62), Inches(w - 0.28), Inches(0.32), lab, size=12, color=WHITE, bold=True, margin=0)
        textbox(slide, l + Inches(0.18), t + Inches(0.96), Inches(w - 0.28), Inches(0.30), sub, size=11, color=RGBColor(0x9B, 0xC9, 0xDC), margin=0)

    # bottom meta cards
    round_rect(slide, Inches(0.48), Inches(4.62), Inches(6.05), Inches(2.28), RGBColor(0x0E, 0x35, 0x4F), adj=0.06)
    multiline(
        slide,
        Inches(0.62), Inches(4.72), Inches(5.75), Inches(2.08),
        [
            {"text": "ENGAGEMENT", "size": 11, "color": CYAN, "bold": True, "after": 4},
            {"text": "3-year Lifecycle Services charter opened 15 Jan 2026 across SD-WAN, wireless, campus/SDA, data center, and security governance.", "size": 13, "color": WHITE, "after": 8},
            {"text": "This deck consolidates monthly status reviews (Feb–Jun), QBR 1 (1 Jun), the 90-day delivery plan, and the Year 1 activity / change-window tracker.", "size": 13, "color": RGBColor(0xC5, 0xE8, 0xF5), "after": 0},
        ],
        margin=0.08,
    )

    round_rect(slide, Inches(6.70), Inches(4.62), Inches(6.15), Inches(2.28), RGBColor(0x0E, 0x35, 0x4F), adj=0.06)
    multiline(
        slide,
        Inches(6.84), Inches(4.72), Inches(5.85), Inches(2.08),
        [
            {"text": "ACCOUNTABILITY", "size": 11, "color": CYAN, "bold": True, "after": 4},
            {"text": "Cisco  ·  Fernanda Estradas, Customer PM (handover to Lori Wise)  ·  Juan Leon Leon, R&S  ·  Oliver Jancevski, Wireless", "size": 13, "color": WHITE, "after": 8},
            {"text": "Children's Nebraska  ·  Bob Miszuk, Ashley Burch, Scotty Turner, Tony Adams, Kevin McDonald", "size": 13, "color": RGBColor(0xC5, 0xE8, 0xF5), "after": 0},
        ],
        margin=0.08,
    )

    footer(slide, 1, dark=True)
    notes(
        slide,
        "Sources: Delivery Plan v0.1; MSR Feb 27, Mar 27, Apr 24; QBR 1 Jun 1; MSR 4 June summary; "
        "Activity Tracker (through Nov 2026); 90-Day Project Tracker.\n"
        "KPIs: 500+ APs and 6 Wi-Fi 7 WLCs from March MSR / QBR 1; 95%+ June client health (91% May) from MSR 4 summary; "
        "MDC/STC from March MSR; 1,200+ Cisco IQ nodes from Activity Tracker (5–14 Aug).",
    )


def workstream_card(slide, l, t, w, h, tag, status, status_fg, status_bg, body_lines):
    round_rect(slide, l, t, w, h, WHITE, adj=0.06)
    rect(slide, l, t, Inches(0.08), h, status_fg)
    pill(slide, l + Inches(0.22), t + Inches(0.14), Inches(1.55), Inches(0.26), status, status_fg, status_bg, size=9)
    textbox(slide, l + Inches(1.85), t + Inches(0.12), w - Inches(2.05), Inches(0.30), tag, size=14, color=NAVY, bold=True, margin=0, anchor=MSO_ANCHOR.MIDDLE)
    multiline(slide, l + Inches(0.14), t + Inches(0.46), w - Inches(0.22), h - Inches(0.52), body_lines, default_size=12, default_color=INK, spacing=3, margin=0.08)


def slide_2(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SLIDE_W, SLIDE_H, OFF)
    header_bar(slide, "PROGRAM HEALTH", "Workstream scorecard  —  what Year 1 actually closed")

    cards = [
        (
            0.42, 1.18,
            "WIRELESS / RF", "IN PROGRESS", AMBER, AMBER_BG,
            [
                {"text": "Unified RF profile; 500+ APs; high-density surveys (PICU, OR, inpatient towers); CleanAir / RRM 16–17 May; VoWiFi 802.11k/v/r 18–19 Jul.", "size": 12, "after": 4},
                {"text": "Still open: HA WLC design and SSID consolidation. Golden-image window 13–14 Mar 2027 (CW-WIFI-03).", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
        (
            6.78, 1.18,
            "ROUTING & DATA CENTER", "COMPLETE", GREEN, GREEN_BG,
            [
                {"text": "Catalyst Center storage critical at 78% — TAC cleanup late April; DC baseline MDC/STC complete May; L2/L3 maps delivered.", "size": 12, "after": 4},
                {"text": "EVPN completed 29 Apr after a routing-loop rollback. Nexus 9000 vPC / telemetry window 13–14 Jun.", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
        (
            0.42, 3.22,
            "CATALYST SD-WAN", "PHASE 1+2 DONE", GREEN, GREEN_BG,
            [
                {"text": "Phase 1 regional outpatient cutover 18–19 Apr (legacy IPsec → overlay, sub-second BFD). Phase 2 urgent care 12–13 Sep with telehealth / PACS QoS.", "size": 12, "after": 4},
                {"text": "June: 3 critical CVEs identified; SASTRE kickoff and TACACS / backup plan issued. Upgrade path still in planning.", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
        (
            6.78, 3.22,
            "SECURITY / ISE", "ON HOLD", RED, RED_BG,
            [
                {"text": "Guest persistence improved (1-day → 3-day timer) in March. Policy cleanup started, then stopped after the Cisco security engineer departed.", "size": 12, "after": 4},
                {"text": "QBR 1 (1 Jun): customer confirmed third-party ISE deployment. Cisco resource request canceled. Workstream closed in the June summary.", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
        (
            0.42, 5.26,
            "SDA / CAMPUS FABRIC", "YEAR 2 PILOT", CYAN_DK, BLUE_BG,
            [
                {"text": "SDA blueprint complete 23–30 Oct: Clinical Care, Medical IoT, Facilities, Guest VNs and SGT model. SWIM golden-image scan 7–8 Nov.", "size": 12, "after": 4},
                {"text": "Pilot cutover CW-SDA-01: 20–21 Feb 2027, ambulatory block, 10 PM–5 AM CT. Rollback MOP lab-tested. Medium clinical risk.", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
        (
            6.78, 5.26,
            "GOVERNANCE", "ACTIVE", CYAN_DK, BLUE_BG,
            [
                {"text": "Monthly PSIRT scrubs through November. 100% of deliverables in DocExchange. Cisco IQ portal live (1,200+ nodes).", "size": 12, "after": 4},
                {"text": "PM shadowing Fernanda Estradas → Lori Wise (12 Nov–1 Dec). Clinical freeze 13 Dec 2026 – 4 Jan 2027; production changes frozen.", "size": 12, "color": MUTED, "after": 0},
            ],
        ),
    ]
    for x, y, tag, st, fg, bg, lines in cards:
        workstream_card(slide, Inches(x), Inches(y), Inches(6.14), Inches(1.92), tag, st, fg, bg, lines)

    footer(slide, 2)
    notes(
        slide,
        "Wireless open items from 90-day tracker (still In Progress as of Aug) and Activity Tracker planned windows.\n"
        "R&S completions from QBR 1 and 90-day tracker (CatC health, DC baseline, L2/L3, CML sizing).\n"
        "ISE hold: QBR 1 minutes 1 Jun and June MSR 4 summary ('security workstream has been closed').",
    )


def slide_3(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SLIDE_W, SLIDE_H, OFF)
    header_bar(slide, "YEAR 1 ARC", "From 90-day plan to operating baseline")

    # timeline spine
    rect(slide, Inches(0.70), Inches(1.58), Inches(11.95), Inches(0.06), CYAN)
    nodes = [
        (0.55, "FEB", "Kickoff", "90-day plan live\nCatC health check"),
        (2.55, "MAR", "MSR 1", "6 WLCs arrive\n500+ APs · ISE guest"),
        (4.55, "APR", "MSR 2", "EVPN + SD-WAN 1\nWLC memory reboot"),
        (6.55, "MAY", "Baseline", "DC audit closed\nRRM / CleanAir"),
        (8.55, "JUN", "QBR 1", "Wi-Fi 95%+\nISE stream closed"),
        (10.55, "JUL–NOV", "Scale", "VoWiFi · IQ · SDA\nSD-WAN phase 2"),
    ]
    for x, mon, tag, body in nodes:
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.72), Inches(1.48), Inches(0.26), Inches(0.26))
        fill(oval, NAVY)
        textbox(slide, Inches(x), Inches(1.80), Inches(1.85), Inches(0.24), mon, size=12, color=CYAN, bold=True, align=PP_ALIGN.CENTER, margin=0)
        textbox(slide, Inches(x), Inches(2.02), Inches(1.85), Inches(0.24), tag, size=13, color=NAVY, bold=True, align=PP_ALIGN.CENTER, margin=0)
        multiline(
            slide,
            Inches(x), Inches(2.26), Inches(1.85), Inches(0.70),
            [{"text": line, "size": 11, "color": MUTED, "align": PP_ALIGN.CENTER, "after": 0} for line in body.split("\n")],
            spacing=0,
            margin=0,
        )

    # three narrative columns
    cols = [
        (
            "What the 90-day plan set out to do",
            [
                "One integrated plan for wireless RF/roaming/HA and data-center routing — not two separate projects.",
                "Phase 1: RF tuning, AP stability, DC audit, topology, BGP/EVPN baseline.",
                "Phase 2: HA-SSO WLCs, SSID consolidation, CoPP, AAA/logging, Nexus automation.",
                "Phase 3: multicast readiness, Wi-Fi 6E/7 cutover, runbooks, knowledge transfer.",
            ],
        ),
        (
            "What actually landed",
            [
                "Phase 1 largely delivered: RF standard, DC baseline, CatC recovered, EVPN in production, CML sized (40 nodes).",
                "Wireless HA and SSID cutover slipped past the original mid-April go-live; clinical windows and a WLC memory leak drove the delay.",
                "SD-WAN (chartered in the 3-year LCS, not the 12-page 90-day plan) completed two clinic cutovers.",
                "ISE Phase 1 started, then stopped by customer decision.",
            ],
        ),
        (
            "Issues that were closed",
            [
                "CatC storage 78% critical → TAC cleanup late April; upgrades resumed after a confirmed Cisco switch bug.",
                "WLC memory leak → hospital controller reboot 29 Apr / 11 May; monitoring continued.",
                "AP DHCP onboarding failures → resolved and documented in June (MSR 4).",
                "EVPN first cutover rolled back on a suspected loop; completed 29 Apr.",
            ],
        ),
    ]
    for i, (title, bullets) in enumerate(cols):
        x = Inches(0.42 + i * 4.24)
        round_rect(slide, x, Inches(3.10), Inches(4.08), Inches(3.90), WHITE, adj=0.05)
        rect(slide, x, Inches(3.10), Inches(4.08), Inches(0.08), CYAN)
        textbox(slide, x + Inches(0.16), Inches(3.26), Inches(3.76), Inches(0.40), title, size=14, color=NAVY, bold=True, margin=0)
        lines = []
        for b in bullets:
            lines.append({"text": "•  " + b, "size": 12, "color": INK, "after": 7})
        multiline(slide, x + Inches(0.08), Inches(3.68), Inches(3.88), Inches(3.20), lines, spacing=2, margin=0.08)

    footer(slide, 3)
    notes(
        slide,
        "Original mid-April hardware/SSID go-live: March MSR slide 5. Delay narrative from April MSR (HA, memory leak, bug) and QBR 1.\n"
        "Jul–Nov items are from the Activity Tracker, not from a monthly review pack (no MSR 3 in the source set; June was a written summary).",
    )


def slide_4(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SLIDE_W, SLIDE_H, OFF)
    header_bar(slide, "RISK AND DECISIONS", "What leadership already decided  —  and what is still open")

    # left column - decisions
    round_rect(slide, Inches(0.42), Inches(1.18), Inches(6.14), Inches(5.82), WHITE, adj=0.04)
    rect(slide, Inches(0.42), Inches(1.18), Inches(6.14), Inches(0.50), NAVY)
    textbox(slide, Inches(0.58), Inches(1.22), Inches(5.80), Inches(0.42), "CONFIRMED DECISIONS", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE, margin=0)

    decisions = [
        ("ISE stays with the existing third-party vendor.",
         "QBR 1, 1 Jun. Cisco security-engineer request canceled. June summary records the security workstream as closed."),
        ("Switch upgrades resumed after a Cisco-confirmed bug.",
         "April MSR: stack / Fabric-in-a-Box failures were paused, then unpaused. CatC upgrades resumed after the storage cleanup."),
        ("Clinical calendars override project calendars.",
         "Feb MSR: customer emergencies keep dates flexible. All production windows are off-hours with rollback MOPs."),
        ("Year-end freeze is mandatory.",
         "CW-FREEZE-2026: 13 Dec 2026 – 4 Jan 2027. Zero hands-on production change. Break-glass only with Hospital VP of IT."),
        ("Collaboration / UC is a later conversation, not Year 1 scope.",
         "QBR 1 action: Mitch Sanford, Kurt, Ashley Burch to assess Cisco collaboration interest."),
    ]
    y = 1.78
    for title, body in decisions:
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.64), Inches(y + 0.06), Inches(0.16), Inches(0.16))
        fill(oval, GREEN)
        textbox(slide, Inches(0.92), Inches(y), Inches(5.40), Inches(0.28), title, size=13, color=NAVY, bold=True, margin=0)
        textbox(slide, Inches(0.92), Inches(y + 0.28), Inches(5.40), Inches(0.52), body, size=12, color=MUTED, margin=0)
        y += 0.98

    # right column - open
    round_rect(slide, Inches(6.78), Inches(1.18), Inches(6.14), Inches(5.82), WHITE, adj=0.04)
    rect(slide, Inches(6.78), Inches(1.18), Inches(6.14), Inches(0.50), NAVY)
    textbox(slide, Inches(6.94), Inches(1.22), Inches(5.80), Inches(0.42), "OPEN ITEMS AND WATCH LIST", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE, margin=0)

    opens = [
        ("AMBER", AMBER, AMBER_BG, "HA WLC and SSID consolidation",
         "Design in progress since March. Depends on 17.12.x upgrade path. Window: 13–14 Mar 2027. SSID cutover waits on HA."),
        ("AMBER", AMBER, AMBER_BG, "Original 90-day Phase 2/3 not started",
         "Nutanix integration, CoPP, BGP/VXLAN tuning, runbooks, and knowledge-transfer sessions remain 'Not Started' on the 90-day tracker."),
        ("AMBER", AMBER, AMBER_BG, "SD-WAN CVEs and CatC firmware",
         "3 critical SD-WAN CVEs flagged in June. CatC/UCS vulnerability MOP was still awaiting access as of 25 Aug."),
        ("HOLD", RED, RED_BG, "ISE policy, profiling, four-node HA",
         "Guest timer is the only ISE deliverable marked complete. Remaining ISE work is with the third party — Cisco has no active security resource."),
        ("WATCH", CYAN_DK, BLUE_BG, "CML lab capacity",
         "40-node sizing complete March. QBR 1: additional CPU/memory still required for expanded scenario testing."),
    ]
    y = 1.80
    for tag, fg, bg, title, body in opens:
        pill(slide, Inches(6.98), Inches(y), Inches(0.92), Inches(0.24), tag, fg, bg, size=9)
        textbox(slide, Inches(8.00), Inches(y - 0.02), Inches(4.70), Inches(0.28), title, size=13, color=NAVY, bold=True, margin=0)
        textbox(slide, Inches(6.98), Inches(y + 0.28), Inches(5.70), Inches(0.52), body, size=12, color=MUTED, margin=0)
        y += 0.98

    footer(slide, 4)
    notes(
        slide,
        "Do not present ISE as a Cisco delivery failure — it is a confirmed customer decision to stay with the incumbent vendor.\n"
        "Phase 2/3 'not started' is from the 90-day tracker Status column. Year 2 SDA may supersede some of those items — that is an explicit ask on slide 5.",
    )


def slide_5(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SLIDE_W, SLIDE_H, OFF)
    header_bar(slide, "NEXT 90 DAYS", "Freeze, then two clinical windows  —  and five asks of leadership")

    # three horizon cards
    horizons = [
        (NAVY, WHITE, CYAN, "NOW", "CW-FREEZE-2026  ·  13 Dec – 4 Jan",
         "Mandatory hospital clinical change freeze. Zero production changes on inpatient or clinic networks.",
         "Cisco work shifts to offline Year 2 architecture, Cisco IQ reporting, and SDA pilot preparation. Emergency break-glass requires Hospital VP of IT approval."),
        (RGBColor(0x0B, 0x2E, 0x45), WHITE, RGBColor(0xF6, 0xC3, 0x4A), "20–21 FEB 2027", "CW-SDA-01  ·  10 PM–5 AM CT",
         "SDA fabric edge pilot in the ambulatory clinic building. VN isolation and Medical IoT SGT profiling.",
         "Includes MDF/BDF stacks (e.g. ELK-F01-XMDF-ACC-01) and Catalyst 9300/9400. Full VLAN fallback MOP lab-tested. Medium clinical risk — staged pilot zone."),
        (CYAN_DK, WHITE, WHITE, "13–14 MAR 2027", "CW-WIFI-03  ·  1 AM–5 AM CT",
         "Catalyst 9800 HA cluster upgraded to the golden maintenance release. AP image pre-download for a hitless rolling reboot.",
         "SSO N+1 failover test and AP rollback partition verified in the MOP. Low clinical risk if pre-download completes. Unlocks SSID consolidation."),
    ]
    for i, (bg, fg, accent, when, win, lead, detail) in enumerate(horizons):
        x = Inches(0.42 + i * 4.24)
        round_rect(slide, x, Inches(1.18), Inches(4.08), Inches(2.72), bg, adj=0.05)
        rect(slide, x, Inches(1.18), Inches(0.10), Inches(2.72), accent)
        textbox(slide, x + Inches(0.22), Inches(1.28), Inches(3.70), Inches(0.26), when, size=11, color=accent, bold=True, margin=0)
        textbox(slide, x + Inches(0.22), Inches(1.52), Inches(3.70), Inches(0.28), win, size=12, color=fg, bold=True, margin=0)
        textbox(slide, x + Inches(0.22), Inches(1.86), Inches(3.70), Inches(0.72), lead, size=13, color=fg, margin=0)
        textbox(slide, x + Inches(0.22), Inches(2.58), Inches(3.70), Inches(1.18), detail, size=12, color=RGBColor(0xC5, 0xE8, 0xF5) if bg != CYAN_DK else RGBColor(0xE6, 0xF4, 0xFA), margin=0)

    # asks — full-width numbered rows, one decision per line
    round_rect(slide, Inches(0.42), Inches(4.06), Inches(12.50), Inches(2.94), WHITE, adj=0.04)
    rect(slide, Inches(0.42), Inches(4.06), Inches(12.50), Inches(0.08), CYAN)
    textbox(slide, Inches(0.62), Inches(4.18), Inches(12.10), Inches(0.30), "FIVE ASKS OF LEADERSHIP", size=14, color=NAVY, bold=True, margin=0)

    asks = [
        ("1", "Confirm freeze governance", "Endorse CW-FREEZE-2026 and the VP-of-IT break-glass path so no informal production changes land over the holidays."),
        ("2", "Close the PM handover", "Finish Fernanda Estradas → Lori Wise transfer of 3-year SDC governance, financial tracking, and the monthly PSIRT cadence."),
        ("3", "Approve the SDA pilot MOP", "Sign the 20–21 Feb ambulatory scope, VN/SGT model, and lab-tested rollback before the freeze lifts."),
        ("4", "Set Year 2 priority", "Decide whether leftover 90-day work (Nutanix, CoPP, BGP/VXLAN, runbooks, KT) still belongs in Year 2, or yields to SDA and WLC."),
        ("5", "Close the UC parking lot", "Give Ashley Burch / Mitch Sanford a yes or no on the QBR 1 collaboration item so it does not linger as implied scope."),
    ]
    for i, (n, title, body) in enumerate(asks):
        y = Inches(4.52 + i * 0.46)
        oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.62), y + Inches(0.04), Inches(0.26), Inches(0.26))
        fill(oval, NAVY)
        textbox(slide, Inches(0.62), y + Inches(0.04), Inches(0.26), Inches(0.26), n, size=11, color=WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin=0)
        textbox(slide, Inches(1.00), y, Inches(3.20), Inches(0.34), title, size=13, color=NAVY, bold=True, margin=0, anchor=MSO_ANCHOR.MIDDLE, wrap=False)
        textbox(slide, Inches(4.30), y, Inches(8.40), Inches(0.34), body, size=12, color=MUTED, margin=0, anchor=MSO_ANCHOR.MIDDLE)

    footer(slide, 5)
    notes(
        slide,
        "Ask 4 is the strategic choice: the 90-day plan still has Phase 2/3 open, while the Activity Tracker has already moved the program onto SDA and WLC Year 2 windows.\n"
        "Windows and freeze dates are from Activity Tracker sheet 2 (Maintenance & Change Windows).",
    )


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    # Remove default slide if the blank layout add doesn't include one
    slide_1(prs)
    slide_2(prs)
    slide_3(prs)
    slide_4(prs)
    slide_5(prs)
    # Drop the unused leftover slide that Presentation() may create
    # python-pptx starts empty when we only add_slide, so no extra.
    prs.core_properties.title = "Children's Nebraska — Year 1 Executive Summary (PID F39374)"
    prs.core_properties.author = "Cisco Lifecycle Services"
    prs.core_properties.subject = "Data Center and Wireless Delivery Plan — executive synthesis of monthly reviews"
    prs.core_properties.category = "Cisco Confidential"
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Wrote {OUT} ({OUT.stat().st_size} bytes), {len(prs.slides)} slides")


if __name__ == "__main__":
    build()
