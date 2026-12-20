#!/usr/bin/env python3
"""Build a 6-slide synthesis of F15082 Black & Veatch LCS status reports."""

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import nsmap, qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu, Inches, Pt

# Widescreen 16:9
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY = RGBColor(0x04, 0x2C, 0x53)
NAVY_DEEP = RGBColor(0x02, 0x1C, 0x38)
CYAN = RGBColor(0x04, 0x9F, 0xD9)
CYAN_DK = RGBColor(0x00, 0x73, 0xA8)
GREEN = RGBColor(0x5C, 0xB8, 0x46)
ORANGE = RGBColor(0xE8, 0x7A, 0x12)
GOLD = RGBColor(0xD4, 0xA0, 0x17)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
OFF_WHITE = RGBColor(0xF5, 0xF7, 0xFA)
LIGHT = RGBColor(0xE8, 0xEE, 0xF4)
GRAY = RGBColor(0x5A, 0x67, 0x72)
DARK = RGBColor(0x1B, 0x2A, 0x3A)
MUTED = RGBColor(0x7A, 0x88, 0x94)
RED = RGBColor(0xC4, 0x3D, 0x3D)


def set_run(run, size=14, bold=False, color=DARK, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_textbox(slide, l, t, w, h, text, size=14, bold=False, color=DARK, align=PP_ALIGN.LEFT, font="Calibri", anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}.get(anchor, "t"))
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run(run, size=size, bold=bold, color=color, font=font)
    return box


def add_rect(slide, l, t, w, h, fill, line=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
    sh.shadow.inherit = False
    return sh


def add_round(slide, l, t, w, h, fill, line=None, adj=0.08):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(1)
    sh.adjustments[0] = adj
    sh.shadow.inherit = False
    return sh


def set_shape_text(shape, lines, sizes, bolds, colors, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.clear()
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}.get(anchor, "ctr"))
    except Exception:
        pass
    for i, text in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(2)
        p.line_spacing = spacing
        run = p.add_run()
        run.text = text
        set_run(run, size=sizes[i] if i < len(sizes) else sizes[-1],
                bold=bolds[i] if i < len(bolds) else False,
                color=colors[i] if i < len(colors) else DARK)


def add_footer(slide, page, total=6):
    add_rect(slide, 0, Inches(7.28), SLIDE_W, Inches(0.22), NAVY)
    add_textbox(slide, Inches(0.4), Inches(7.28), Inches(9), Inches(0.22),
                "F15082 Black & Veatch LCS  |  Status report synthesis  |  Confidential",
                size=9, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, Inches(11.4), Inches(7.28), Inches(1.5), Inches(0.22),
                f"{page}  /  {total}", size=9, color=WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def add_header_bar(slide, title, subtitle=None):
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.92), NAVY)
    add_rect(slide, 0, Inches(0.92), SLIDE_W, Inches(0.06), CYAN)
    add_textbox(slide, Inches(0.4), Inches(0.12), Inches(11.5), Inches(0.42),
                title, size=22, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        add_textbox(slide, Inches(0.4), Inches(0.50), Inches(12.2), Inches(0.32),
                    subtitle, size=12, color=RGBColor(0xB8, 0xD4, 0xEA), anchor=MSO_ANCHOR.TOP)


def add_bullet_block(slide, l, t, w, h, items, size=12, color=DARK, bullet_color=CYAN):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(6)
        p.level = 0
        p.line_spacing = 1.08
        run = p.add_run()
        run.text = "▸  " + item
        set_run(run, size=size, color=color)
    return box


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------
    # SLIDE 1 — Title
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, NAVY_DEEP)
    add_rect(s, 0, 0, Inches(0.18), SLIDE_H, CYAN)
    add_rect(s, 0, Inches(6.95), SLIDE_W, Inches(0.55), NAVY)

    add_textbox(s, Inches(0.7), Inches(0.55), Inches(12), Inches(0.32),
                "CISCO LIFECYCLE SERVICES  ·  PID F15082", size=13, bold=True, color=CYAN)
    add_textbox(s, Inches(0.7), Inches(1.05), Inches(12), Inches(1.5),
                "Black & Veatch\nNetwork Infrastructure Optimization",
                size=34, bold=True, color=WHITE)
    add_textbox(s, Inches(0.7), Inches(2.75), Inches(11.5), Inches(0.45),
                "Bi-weekly status report synthesis  ·  December 2025 – July 2026",
                size=18, color=RGBColor(0xC5, 0xD8, 0xE8))

    # KPI chips
    chips = [
        ("15", "Bi-weekly status reports"),
        ("3", "Domains: SDA · SD-WAN · ACI"),
        ("100%", "Budget used as of 29 Jul 2026"),
        ("14 Aug", "Closing session, 2026"),
    ]
    x = Inches(0.7)
    for val, label in chips:
        card = add_round(s, x, Inches(3.55), Inches(2.75), Inches(1.55), RGBColor(0x0A, 0x3A, 0x68), adj=0.10)
        tf = card.text_frame
        tf.word_wrap = True
        tf.clear()
        tf.margin_left = Inches(0.18)
        tf.margin_right = Inches(0.14)
        tf.margin_top = Inches(0.18)
        tf.margin_bottom = Inches(0.12)
        try:
            tf._txBody.bodyPr.set("anchor", "t")
        except Exception:
            pass
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = val
        set_run(run, size=26, bold=True, color=WHITE)
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        p2.space_before = Pt(6)
        run2 = p2.add_run()
        run2.text = label
        set_run(run2, size=12, color=RGBColor(0xB8, 0xD4, 0xEA))
        x += Inches(3.0)

    add_textbox(s, Inches(0.7), Inches(5.35), Inches(11.8), Inches(1.35),
                "Customer Program Manager: Eduardo Fonseca Pichardo\n"
                "Synthesized from F15082 bi-weekly reports (18 Dec 2025 through 29 Jul 2026) "
                "and the 14 Aug 2026 closing session.\n"
                "Sources retain original task status; spelling of product names is normalized (Zscaler, Mumbai).",
                size=13, color=RGBColor(0xA8, 0xC0, 0xD4))

    add_textbox(s, Inches(0.7), Inches(7.02), Inches(8), Inches(0.35),
                "Confidential  ·  For Black & Veatch / Cisco LCS use", size=11, color=RGBColor(0x8A, 0xA8, 0xBE),
                anchor=MSO_ANCHOR.MIDDLE)
    add_textbox(s, Inches(9.5), Inches(7.02), Inches(3.4), Inches(0.35),
                "1  /  6", size=11, color=WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)

    # ------------------------------------------------------------------
    # SLIDE 2 — Executive snapshot
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, OFF_WHITE)
    add_header_bar(s, "Executive snapshot",
                   "Where the engagement stood at the last bi-weekly (29 Jul 2026) and at close (14 Aug 2026)")

    # Four status tiles
    tiles = [
        (GREEN, "COMPLETE", "ACI", "Discovery, best-practice alignment, vzAny / NDO support. Service marked complete 15 Jul."),
        (GREEN, "COMPLETE", "SD-WAN", "Policies, Zscaler RCA, Orlando migration, Mumbai–Azure, India MW. Service marked complete 15 Jul."),
        (CYAN, "CLOSED JUL", "SDA", "Templates, profiles, runbook, firmware MOPs, Netconf. Last open item on 29 Jul: wireless parameter documentation (SR 700574630)."),
        (ORANGE, "BUDGET", "100% / 90%", "Budget fully consumed by 29 Jul with 10% of the 6 Sep 2025 – 5 Sep 2026 calendar remaining."),
    ]
    x = Inches(0.35)
    for color, kicker, title, body in tiles:
        add_round(s, x, Inches(1.18), Inches(3.05), Inches(2.55), WHITE, LIGHT, adj=0.06)
        bar = add_rect(s, x, Inches(1.18), Inches(3.05), Inches(0.08), color)
        add_textbox(s, x + Inches(0.14), Inches(1.32), Inches(2.75), Inches(0.26),
                    kicker, size=10, bold=True, color=color)
        add_textbox(s, x + Inches(0.14), Inches(1.54), Inches(2.75), Inches(0.36),
                    title, size=16, bold=True, color=NAVY)
        add_textbox(s, x + Inches(0.14), Inches(1.92), Inches(2.75), Inches(1.55),
                    body, size=11, color=GRAY)
        x += Inches(3.22)

    # Bottom narrative
    add_round(s, Inches(0.35), Inches(3.90), Inches(12.6), Inches(3.18), WHITE, LIGHT, adj=0.04)
    add_textbox(s, Inches(0.55), Inches(4.05), Inches(12.2), Inches(0.35),
                "What the 15 reports show", size=16, bold=True, color=NAVY)

    left_items = [
        "Original aims: clean up Catalyst Center templates/profiles and introduce SDA best practices; redesign and implement the global SD-WAN in phases; later add ACI assessment.",
        "4 Dec 2025 priority shift to day-to-day operations after a maintenance-window incident, then return to the original standardization backlog.",
        "SD-WAN global redesign was halted then cancelled after Feb KC testing — variability was attributed to the Windows image, not network design.",
    ]
    right_items = [
        "Work re-centered on operational stability: Zscaler traffic, control-policy changes (KC / Americas / APAC), site migrations, Azure on-ramp, and structured change management with proactive TAC.",
        "Primary workstream outcomes were completed by July 2026. Closing session (14 Aug) recorded a shift to proactive TAC and structured change management.",
        "Contract window on consumption slides: 6 Sep 2025 – 5 Sep 2026. Closing deck lists start 18 Sep 2025 and end 14 Aug 2026.",
    ]
    add_bullet_block(s, Inches(0.55), Inches(4.42), Inches(6.1), Inches(2.5), left_items, size=12)
    add_bullet_block(s, Inches(6.75), Inches(4.42), Inches(6.0), Inches(2.5), right_items, size=12)
    add_footer(s, 2)

    # ------------------------------------------------------------------
    # SLIDE 3 — Timeline
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, OFF_WHITE)
    add_header_bar(s, "Engagement timeline",
                   "How the backlog moved from cleanup and POC through closeout")

    # Horizontal spine
    add_rect(s, Inches(0.55), Inches(1.72), Inches(12.2), Inches(0.06), CYAN)

    phases = [
        ("Dec 2025 – Jan 2026", CYAN, [
            "Dylan Wilson joins SD-WAN.",
            "SDA switch-add incident (SR 700193631).",
            "Cisco shutdown 22 Dec 2025 – 2 Jan 2026.",
            "Unused templates and profiles identified (13 Jan).",
            "Americas SD-WAN policies consolidated.",
            "Cisco IQ recommended (not tracked later).",
        ]),
        ("Feb – Mar 2026", GREEN, [
            "SDA template, profile, and SSID cleanup complete.",
            "Device-to-site profile audit complete.",
            "KC test (20 Feb) shows variability; redesign cancelled.",
            "Zscaler RCA closed; SIG-tunnel work with Signature.",
            "CEO printer issue closed (SR 700312124).",
            "ACI engineer requested.",
        ]),
        ("Apr – May 2026", ORANGE, [
            "Tag Kalat assigned to ACI; first session 27 Apr.",
            "Orlando migration successful.",
            "Mumbai–Azure link completed 30 Apr.",
            "Network Profile Consolidation Runbook (3 Apr).",
            "India maintenance window successful.",
            "Firmware-upgrade MOPs issued.",
        ]),
        ("Jun – Aug 2026", NAVY, [
            "ACI discovery completed; service closed mid-July.",
            "Catalyst Center 2.3.5 → 2.3.7.",
            "Netconf template completed.",
            "Jose Molano leaves SD-WAN; Dylan Wilson continues.",
            "SD-WAN service marked complete 15 Jul.",
            "Closing session 14 Aug 2026.",
        ]),
    ]
    x = Inches(0.40)
    for title, color, bullets in phases:
        add_round(s, x + Inches(1.325), Inches(1.52), Inches(0.40), Inches(0.40), color, adj=0.5)
        add_round(s, x, Inches(2.15), Inches(3.05), Inches(4.85), WHITE, LIGHT, adj=0.05)
        add_rect(s, x, Inches(2.15), Inches(3.05), Inches(0.08), color)
        add_textbox(s, x + Inches(0.14), Inches(2.32), Inches(2.78), Inches(0.55),
                    title, size=14, bold=True, color=NAVY)
        add_bullet_block(s, x + Inches(0.10), Inches(2.88), Inches(2.85), Inches(3.95),
                         bullets, size=12)
        x += Inches(3.22)

    add_footer(s, 3)

    # ------------------------------------------------------------------
    # SLIDE 4 — Workstream outcomes
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, OFF_WHITE)
    add_header_bar(s, "Workstream outcomes",
                   "Completed deliverables by domain, as recorded in the bi-weekly tables and the closing session")

    columns = [
        (CYAN, "SD-WAN", "Jose Molano · Dylan Wilson", [
            "POC servers identified; KC and APAC performance testing.",
            "Zscaler traffic RCA and routing support.",
            "Americas data-policy consolidation; KC control-policy changes.",
            "Orlando site migration; Mumbai direct Azure link (30 Apr).",
            "vManage statistics-database recommendation; SNMPv3 / syslog.",
            "Traffic segregation, DC configuration groups, Azure Cloud OnRamp.",
            "AAR / QoS treated via configuration prompts (formal task later closed as not required).",
        ]),
        (GREEN, "SDA", "Cesar Porcayo", [
            "Unused templates and network profiles identified and cleaned up.",
            "Device-to-site profile audit; post-cleanup re-audit (27 Mar).",
            "Network Profile Consolidation Runbook (3 Apr).",
            "Firmware-upgrade MOPs (Americas and APJC).",
            "Catalyst Center 2.3.5 → 2.3.7 preparation.",
            "Netconf template and best-practice recommendations.",
            "Wireless guidance against TAC SR 700574630 (params documented at close).",
            "Printer support with Signature Service (SR 700312124).",
        ]),
        (NAVY, "ACI + Signature", "Tag Kalat · Ramon Javier · Matt Wilson", [
            "ACI engineer assigned April; first session 27 Apr (Matt Wilson).",
            "Discovery completed; best-practice alignment shared.",
            "Support on vzAny and NDO; environment questions answered.",
            "Signature: Zscaler SIG-tunnel RCA; SD-WAN vulnerability comms.",
            "Critical CEO printer connectivity restored (SR 700312124).",
            "ACI service marked complete 15 Jul 2026.",
        ]),
    ]
    x = Inches(0.35)
    for color, title, people, bullets in columns:
        add_round(s, x, Inches(1.15), Inches(4.15), Inches(5.90), WHITE, LIGHT, adj=0.04)
        hdr = add_rect(s, x, Inches(1.15), Inches(4.15), Inches(0.85), color)
        add_textbox(s, x + Inches(0.16), Inches(1.18), Inches(3.85), Inches(0.42),
                    title, size=18, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
        add_textbox(s, x + Inches(0.16), Inches(1.55), Inches(3.85), Inches(0.38),
                    people, size=11, color=WHITE, anchor=MSO_ANCHOR.TOP)
        add_bullet_block(s, x + Inches(0.12), Inches(2.10), Inches(3.90), Inches(4.75),
                         bullets, size=11)
        x += Inches(4.30)

    add_footer(s, 4)

    # ------------------------------------------------------------------
    # SLIDE 5 — Pivots, incidents, consumption
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, OFF_WHITE)
    add_header_bar(s, "Pivots, incidents, and consumption",
                   "Budget ran ahead of calendar for the entire measured period (Feb–Jul 2026)")

    # Left: incidents table-like cards
    incidents = [
        ("Dec 2025", "SDA switch-add incident (SR 700193631). Guidance: plan MWs, write MOPs, open proactive TAC, do not pull the project team in ad hoc."),
        ("4 Dec 2025", "Priorities shifted to watch day-to-day operations; after the MW and a few sessions the team returned to the original backlog."),
        ("20 Feb 2026", "KC throughput testing showed variability. Global SD-WAN redesign halted, then cancelled — likely Windows image, not design."),
        ("Mar 2026", "Printer flooding MW closed SR 700312124. vManage stats DB rec issued. SNMPv3 and syslog added."),
        ("Jun 2026", "Jose Molano leaves the SD-WAN team. Wireless SR 700574630 and Netconf become the last SDA outcomes."),
        ("Not completed in-scope", "A single wireline/wireless profile and a phased migration of all sites to Switching Profile: SDA / Wireless – All Sites remained not started; called out for a future engagement."),
    ]
    y = Inches(1.15)
    for kicker, text in incidents:
        add_round(s, Inches(0.35), y, Inches(7.35), Inches(0.88), WHITE, LIGHT, adj=0.08)
        add_rect(s, Inches(0.35), y, Inches(0.10), Inches(0.88), CYAN)
        add_textbox(s, Inches(0.58), y + Inches(0.06), Inches(7.0), Inches(0.26),
                    kicker, size=11, bold=True, color=CYAN)
        add_textbox(s, Inches(0.58), y + Inches(0.30), Inches(7.0), Inches(0.52),
                    text, size=11, color=DARK)
        y += Inches(0.95)

    # Right: chart
    add_round(s, Inches(7.85), Inches(1.15), Inches(5.12), Inches(5.85), WHITE, LIGHT, adj=0.04)
    add_textbox(s, Inches(8.05), Inches(1.25), Inches(4.75), Inches(0.35),
                "Time vs. budget (%)", size=14, bold=True, color=NAVY)

    chart_data = CategoryChartData()
    chart_data.categories = [
        "2/26", "3/12", "3/26", "4/13", "4/23", "5/7",
        "5/21", "6/4", "6/21", "7/2", "7/15", "7/29",
    ]
    chart_data.add_series("Time elapsed %", (48, 52, 55, 59, 63, 67, 71, 75, 79, 82, 86, 90))
    chart_data.add_series("Budget consumed %", (53, 59, 63, 68, 72, 78, 83, 87, 91, 95, 98, 100))

    chart = s.shapes.add_chart(
        XL_CHART_TYPE.LINE, Inches(7.95), Inches(1.55), Inches(4.90), Inches(4.25), chart_data
    ).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    plot = chart.plots[0]
    plot.has_data_labels = False
    series_colors = [CYAN, GREEN]
    for i, series in enumerate(chart.series):
        series.format.line.color.rgb = series_colors[i]
        series.format.line.width = Pt(2.25)
    chart.value_axis.minimum_scale = 0
    chart.value_axis.maximum_scale = 110
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.tick_labels.font.size = Pt(9)
    chart.value_axis.tick_labels.font.color.rgb = GRAY
    chart.category_axis.tick_labels.font.size = Pt(8)
    chart.category_axis.tick_labels.font.color.rgb = GRAY
    # Rotate category labels so 12 dates remain readable
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ns_c = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    ax = chart.category_axis._element
    txPr = ax.find(f"{{{ns_c}}}txPr")
    if txPr is None:
        txPr = OxmlElement("c:txPr")
        ax.append(txPr)
        bodyPr = OxmlElement("a:bodyPr")
        bodyPr.set("rot", "-2700000")
        txPr.append(bodyPr)
        txPr.append(OxmlElement("a:lstStyle"))
        p = OxmlElement("a:p")
        pPr = OxmlElement("a:pPr")
        pPr.append(OxmlElement("a:defRPr"))
        p.append(pPr)
        p.append(OxmlElement("a:endParaRPr"))
        txPr.append(p)
    else:
        bodyPr = txPr.find(f"{{{ns_a}}}bodyPr")
        if bodyPr is not None:
            bodyPr.set("rot", "-2700000")

    add_textbox(s, Inches(8.05), Inches(5.80), Inches(4.75), Inches(1.05),
                "Source: bi-weekly consumption charts. Feb 12 already at 47% budget / 44% time. By 29 Jul budget was 100% with 90% of the year elapsed.",
                size=11, color=GRAY)
    add_footer(s, 5)

    # ------------------------------------------------------------------
    # SLIDE 6 — Closeout and next
    # ------------------------------------------------------------------
    s = prs.slides.add_slide(blank)
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, OFF_WHITE)
    add_header_bar(s, "Closeout status and next considerations",
                   "Closing session 14 Aug 2026  ·  Eduardo Fonseca Pichardo, Customer Program Manager")

    # Three outcome pillars
    pillars = [
        (CYAN, "Standardized operations", "SDA NetOps standardized: audited templates, consolidated profiles, Netconf practices, firmware MOPs, and a profile-consolidation runbook."),
        (GREEN, "Optimized performance", "SD-WAN: Zscaler issues resolved, KC policies adjusted, Orlando migrated, Mumbai–Azure connected, Cloud OnRamp supported."),
        (NAVY, "Enhanced reliability", "ACI discovery and best-practice alignment; complex Zscaler tunnel issues resolved; CEO printer connectivity restored."),
    ]
    x = Inches(0.35)
    for color, title, body in pillars:
        add_round(s, x, Inches(1.15), Inches(4.15), Inches(2.05), WHITE, LIGHT, adj=0.05)
        add_rect(s, x, Inches(1.15), Inches(0.12), Inches(2.05), color)
        add_textbox(s, x + Inches(0.28), Inches(1.25), Inches(3.70), Inches(0.40),
                    title, size=14, bold=True, color=NAVY)
        add_textbox(s, x + Inches(0.28), Inches(1.68), Inches(3.70), Inches(1.35),
                    body, size=12, color=GRAY)
        x += Inches(4.30)

    # Future + team
    add_round(s, Inches(0.35), Inches(3.40), Inches(6.35), Inches(3.60), WHITE, LIGHT, adj=0.04)
    add_textbox(s, Inches(0.55), Inches(3.52), Inches(6.0), Inches(0.35),
                "Considerations for a future engagement", size=15, bold=True, color=NAVY)
    add_bullet_block(s, Inches(0.55), Inches(3.95), Inches(5.95), Inches(2.85), [
        "Wireless — first follow-on theme in the closing deck. On 29 Jul the last SDA item was Cisco wireless-parameter documentation (SR 700574630).",
        "SDA automation — raised in January (Miguel Espinoza’s return was tied to it). A single wireline/wireless profile and all-site profile migration were never started.",
        "Keep the operating model that the MW incident produced: known change calendar, MOPs, and proactive TAC rather than ad-hoc project-team support.",
        "Cisco IQ was recommended on 15 Jan 2026; subsequent reports do not record implementation.",
    ], size=12)

    add_round(s, Inches(6.90), Inches(3.40), Inches(6.05), Inches(3.60), WHITE, LIGHT, adj=0.04)
    add_textbox(s, Inches(7.10), Inches(3.52), Inches(5.65), Inches(0.35),
                "Core delivery team (from status reports)", size=15, bold=True, color=NAVY)

    team_rows = [
        ("Program", "Eduardo Fonseca (PM)"),
        ("Signature", "Ramon Javier"),
        ("SD-WAN", "J. Molano, D. Wilson · A. Sinha, K. Verhoff, D. Bryant"),
        ("SDA", "C. Porcayo · K. Verhoff, M. Wilson · A. Trivedi, N. Gaikwad"),
        ("ACI", "Tag Kalat · Matt Wilson"),
        ("Mgmt", "B. Boister, D. Bryant, R. Goerg, T. Moore"),
        ("29 Jul", "ACI and SD-WAN complete; SDA last wireless docs"),
    ]
    ty = Inches(3.92)
    for label, value in team_rows:
        add_textbox(s, Inches(7.10), ty, Inches(1.30), Inches(0.40),
                    label, size=12, bold=True, color=CYAN)
        add_textbox(s, Inches(8.40), ty, Inches(4.30), Inches(0.40),
                    value, size=12, color=DARK)
        ty += Inches(0.42)

    add_footer(s, 6)

    out = "/agent/repos/cxvx/deliverables/F15082_Black_and_Veatch_LCS_Status_Summary.pptx"
    prs.save(out)
    print("Wrote", out)


if __name__ == "__main__":
    build()
