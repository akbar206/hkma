"""
HKMA IT Security Awareness Training Deck Generator (Updated December 2026)
Requirements: pip install python-pptx
Optional: Place 'hkma_cover_photo.png' in the same folder to embed the official HKMA entrance photo on Slide 1.
Run: python generate_hkma_security_deck.py
Output: HKMA_IT_Security_and_You_Dec2026.pptx (17 slides)
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.dml.line import LineFormat
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

C_PLUM       = RGBColor(74, 21, 75)     # #4A154B - HKMA Primary Plum
C_VIOLET     = RGBColor(124, 58, 237)   # #7C3AED - Modern Accent Violet
C_NAVY       = RGBColor(15, 23, 42)     # #0F172A - Deep Slate Navy
C_BG         = RGBColor(248, 250, 252)  # #F8FAFC - Clean Off-White Canvas
C_WHITE      = RGBColor(255, 255, 255)  # #FFFFFF
C_LAVENDER   = RGBColor(245, 243, 255)  # #F5F3FF - Soft Tint
C_BALL_BG    = RGBColor(241, 239, 244)  # #F1EFF4 - Timeline Ball Fill
C_BORDER     = RGBColor(226, 232, 240)  # #E2E8F0 - Subtle Divider
C_TEXT       = RGBColor(30, 41, 59)     # #1E293B - Body Charcoal
C_MUTED      = RGBColor(100, 116, 139)  # #64748B - Secondary Text
C_RED        = RGBColor(220, 38, 38)    # #DC2626 - Danger / Phishing
C_RED_BG     = RGBColor(254, 242, 242)  # #FEF2F2
C_AMBER      = RGBColor(217, 119, 6)    # #D97706 - Warning / Caution
C_AMBER_BG   = RGBColor(255, 251, 235)  # #FFFBEB
C_GREEN      = RGBColor(5, 150, 105)    # #059669 - Safe / Approved
C_GREEN_BG   = RGBColor(236, 253, 245)  # #ECFDF5
C_BLUE       = RGBColor(2, 132, 199)    # #0284C7 - Info / Reference
C_BLUE_BG    = RGBColor(240, 249, 255)  # #F0F9FF
C_OUTLOOK    = RGBColor(15, 82, 186)    # #0F52BA - Classic Outlook Title Bar
C_GOLD       = RGBColor(245, 158, 11)   # #F59E0B - Accent Gold

FONT_MAIN = "Calibri"
TOTAL_SLIDES = 17


def new_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def blank_slide(prs, bg_color=C_WHITE):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = bg_color
    return slide


def set_notes(slide, text):
    """Attach source citations and trainer notes to PowerPoint speaker notes."""
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text


def set_shape_alpha(shape, alpha_pct):
    """Apply true fill transparency (0..100 opacity percentage) in PowerPoint XML."""
    sp_pr = shape._element.spPr
    solid_fill = sp_pr.find(qn("a:solidFill"))
    if solid_fill is not None and len(solid_fill) > 0:
        color_el = solid_fill[0]
        for old in color_el.findall(qn("a:alpha")):
            color_el.remove(old)
        val = int(max(0, min(100, alpha_pct)) * 1000)
        color_el.append(parse_xml(f'<a:alpha xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="{val}"/>'))


def add_rect(slide, x, y, w, h, fill_color=None, border_color=None,
             border_pt=1, rounded=False, radius=0.06, opacity=100, dash_style=None):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        shp.adjustments[0] = radius
    if fill_color is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
        if opacity < 100:
            set_shape_alpha(shp, opacity)
    else:
        shp.fill.background()
    if border_color is not None:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
        if dash_style is not None:
            shp.line.dash_style = dash_style
    else:
        shp.line.fill.background()
    return shp


def add_oval(slide, x, y, w, h, fill_color=None, border_color=None, border_pt=1.5, dash_style=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_color is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
    else:
        shp.fill.background()
    if border_color is not None:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
        if dash_style is not None:
            shp.line.dash_style = dash_style
    else:
        shp.line.fill.background()
    return shp


def add_icon_badge(slide, x, y, glyph, bg_color=C_LAVENDER, text_color=C_PLUM, size_in=0.42):
    add_oval(slide, x, y, size_in, size_in, fill_color=bg_color)
    add_text(slide, x, y + 0.01, size_in, size_in - 0.02, glyph,
             size=14, bold=True, color=text_color,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)


def add_text(slide, x, y, w, h, text, size=12, bold=False, italic=False,
             color=C_TEXT, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
             url=None, margin=0.04, font_name=FONT_MAIN):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    if url:
        run.hyperlink.address = url
    return tb


def add_bullets(slide, x, y, w, h, items, size=11.5, color=C_TEXT,
                bullet_char="• ", space_after=6, bold_prefix=True, prefix_color=C_PLUM):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.15
        if isinstance(item, tuple):
            prefix, body = item
            r1 = p.add_run()
            r1.text = f"{bullet_char}{prefix} "
            r1.font.name = FONT_MAIN
            r1.font.size = Pt(size)
            r1.font.bold = bold_prefix
            r1.font.color.rgb = prefix_color
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_MAIN
            r2.font.size = Pt(size)
            r2.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = f"{bullet_char}{item}"
            r.font.name = FONT_MAIN
            r.font.size = Pt(size)
            r.font.color.rgb = color
    return tb


def add_badge(slide, x, y, w, h, text, bg_color=C_LAVENDER, text_color=C_PLUM, size=9.5):
    shp = add_rect(slide, x, y, w, h, fill_color=bg_color, rounded=True, radius=0.45)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_MAIN
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = text_color
    return shp


def add_chrome(slide, slide_num, section, title, subtitle):
    """Signature HKMA template chrome: purple straight vertical line on the left + clean header/footer."""
    add_rect(slide, 0.36, 0.28, 0.08, 0.98, fill_color=C_PLUM)
    add_rect(slide, 0.36, 1.02, 0.08, 0.24, fill_color=C_VIOLET)

    add_oval(slide, 12.35, 0.28, 0.42, 0.42, fill_color=C_LAVENDER, border_color=C_PLUM, border_pt=1.5)
    add_text(slide, 12.35, 0.30, 0.42, 0.38, "✿", size=16, bold=True, color=C_PLUM,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    add_text(slide, 0.60, 0.26, 6.0, 0.24, section.upper(), size=9.5, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 0.60, 0.50, 11.4, 0.46, title, size=23, bold=True, color=C_NAVY, margin=0)
    add_text(slide, 0.60, 0.97, 11.6, 0.30, subtitle, size=12, color=C_MUTED, margin=0)
    add_rect(slide, 0.60, 1.38, 12.133, 0.015, fill_color=C_BORDER)

    add_rect(slide, 0.60, 7.08, 12.133, 0.01, fill_color=C_BORDER)
    add_text(slide, 0.60, 7.12, 8.5, 0.28,
             "Hong Kong Monetary Authority  |  IT Division (IT Security)  |  December 2026",
             size=9, color=C_MUTED, margin=0)
    add_text(slide, 11.2, 7.12, 1.533, 0.28,
             f"{slide_num:02d} / {TOTAL_SLIDES:02d}",
             size=9.5, bold=True, color=C_PLUM, align=PP_ALIGN.RIGHT, margin=0)


def add_card(slide, x, y, w, h, accent_color=None, fill_color=C_WHITE,
             border_color=C_BORDER, rounded=True):
    card = add_rect(slide, x, y, w, h, fill_color=fill_color,
                    border_color=border_color, border_pt=1, rounded=rounded, radius=0.04)
    if accent_color is not None:
        add_rect(slide, x + 0.08, y, w - 0.16, 0.06, fill_color=accent_color)
    return card


def build_slide_01_cover(prs):
    """Authentic HKMA cover: full photo with translucent white title band directly ON the image + signature left purple line."""
    slide = blank_slide(prs, bg_color=C_WHITE)

    cover_img = "hkma_cover_photo.png"
    if os.path.exists(cover_img):
        slide.shapes.add_picture(cover_img, Inches(0), Inches(0), width=Inches(13.333), height=Inches(6.62))
    else:
        add_rect(slide, 0, 0, 13.333, 6.62, fill_color=RGBColor(224, 231, 255))
        add_text(slide, 0.8, 1.8, 11.7, 1.0,
                 "HONG KONG MONETARY AUTHORITY · 香港金融管理局\n(Place hkma_cover_photo.png beside this script to embed entrance photo)",
                 size=20, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=0)

    # Translucent frosted white band directly OVER the bottom portion of the photo
    add_rect(slide, 0, 4.30, 13.333, 2.32, fill_color=C_WHITE, opacity=78)

    # Signature left purple straight line directly on the translucent band
    add_rect(slide, 0.50, 4.54, 0.09, 1.84, fill_color=C_PLUM)
    add_rect(slide, 0.50, 5.90, 0.09, 0.48, fill_color=C_VIOLET)

    # Title text ON the translucent band over the photo
    add_text(slide, 0.84, 4.54, 11.8, 0.72, "IT Security and You", size=40, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 0.84, 5.38, 8.0, 0.38, "December 2026", size=18, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 0.84, 5.80, 8.0, 0.38, "IT Division (IT Security)", size=18, bold=True, color=C_NAVY, margin=0)

    # Signature HKMA purple-to-lavender ribbon & clean Bauhinia emblem footer
    add_rect(slide, 0, 6.62, 6.5, 0.14, fill_color=C_PLUM)
    add_rect(slide, 6.5, 6.62, 4.0, 0.14, fill_color=C_VIOLET)
    add_rect(slide, 10.5, 6.62, 2.833, 0.14, fill_color=C_LAVENDER)

    add_oval(slide, 0.50, 6.86, 0.46, 0.46, fill_color=C_LAVENDER, border_color=C_PLUM, border_pt=1.5)
    add_text(slide, 0.50, 6.88, 0.46, 0.42, "✿", size=18, bold=True, color=C_PLUM,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 1.10, 6.86, 6.0, 0.46,
             "HONG KONG MONETARY AUTHORITY\n香港金融管理局", size=10.5, bold=True, color=C_NAVY, margin=0)
    add_text(slide, 11.4, 6.95, 1.333, 0.30, "01 / 17", size=10.5, bold=True, color=C_PLUM, align=PP_ALIGN.RIGHT, margin=0)

    set_notes(slide, "HKMA IT Security Awareness Training — December 2026 Edition. Internal alignment: IT Security Policy v5.1.")


def build_slide_02_timeline(prs):
    """7-case dash-dot circular ball timeline (dates inside balls) + bottom red Nov 30 HK Gov response box."""
    slide = blank_slide(prs)
    add_chrome(slide, 2, "Threat Landscape",
               "IT Security: The Cat and Mouse Game (2024–Nov 2026)",
               "Selected global and Hong Kong cybersecurity incidents and developments.")

    events = [
        ("Feb\n2024", "DEEPFAKE", "Arup (Hong Kong)",
         "HK$200M transferred after 15 wire instructions on a fraudulent deepfake video conference.", C_RED, True),
        ("Apr\n2026", "INSIDER / VENDOR", "Hospital Authority",
         "Personal data of 56,000+ patients (names, HKID, surgical details) leaked in a contractor incident.", C_BLUE, False),
        ("Aug\n2026", "GLOBAL DISRUPTION", "Ransomware & Outages",
         "1,073 global ransomware attacks logged (NCC Group); Boston Scientific disrupted by cyber incident.", C_AMBER, True),
        ("Sep\n2026", "BREACH & RANSOM", "Gyazo & Keio Corp",
         "23.62M Gyazo user-related records exposed; Keio Corporation rail/group hit by ransomware.", C_PLUM, False),
        ("Oct\n2026", "EXPLOIT & CLOUD", "FortiBleed & IDCF",
         "86,644+ Fortinet devices compromised in 194 countries; IDCF Cloud ransomware hit 495 orgs.", C_RED, True),
        ("Oct\n2026", "CRYPTO INCIDENT", "Binance (Global)",
         "Approximately US$6.34B in digital assets impacted during a late-October security incident.", C_AMBER, False),
        ("Nov\n2026", "HK BREACH WAVE", "URBTIX · SOGO · CIC · QHMS",
         "URBTIX (~1.3M), SOGO (up to 820k), CIC (~500k) & QHMS potentially affected; PCPD 339 cases by Nov 29.", C_RED, True),
    ]

    ball_y = 3.38
    ball_d = 1.06

    for idx, (date_str, tag, org, desc, col, is_top) in enumerate(events):
        x = 0.56 + idx * 1.76
        cx = x + (1.66 - ball_d) / 2.0

        # Vertical stem from ball to top or bottom card
        stem_x = x + 0.82
        if is_top:
            add_rect(slide, stem_x, 3.12, 0.025, 0.28, fill_color=C_VIOLET)
        else:
            add_rect(slide, stem_x, ball_y + ball_d - 0.02, 0.025, 0.28, fill_color=C_VIOLET)

        # Signature Dash-Dot Circular Ball with Month/Year inside
        add_oval(slide, cx, ball_y, ball_d, ball_d,
                 fill_color=C_BALL_BG, border_color=C_PLUM, border_pt=2.5,
                 dash_style=MSO_LINE_DASH_STYLE.DASH_DOT)
        add_text(slide, cx + 0.04, ball_y + 0.04, ball_d - 0.08, ball_d - 0.08, date_str,
                 size=13.5, bold=True, color=C_PLUM,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

        # Top or Bottom Incident Card
        card_y = 1.54 if is_top else 4.70
        add_card(slide, x, card_y, 1.66, 1.60, fill_color=C_BG, border_color=C_BORDER)
        add_rect(slide, x, card_y, 1.66, 0.28, fill_color=col)
        add_text(slide, x + 0.04, card_y + 0.02, 1.58, 0.24, tag,
                 size=8.0, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
        add_text(slide, x + 0.07, card_y + 0.32, 1.52, 0.34, org,
                 size=9.5, bold=True, color=C_PLUM, align=PP_ALIGN.CENTER, margin=0)
        add_text(slide, x + 0.07, card_y + 0.68, 1.52, 0.88, desc,
                 size=8.3, color=C_TEXT, align=PP_ALIGN.CENTER, margin=0)

    # Bottom Red Government Response Box (separate from timeline cases)
    add_rect(slide, 0.56, 6.46, 12.21, 0.52, fill_color=C_RED_BG, border_color=C_RED, border_pt=1.2, rounded=True, radius=0.14)
    add_badge(slide, 0.70, 6.55, 2.35, 0.34, "30 NOV 2026 · HK GOV RESPONSE", bg_color=C_RED, text_color=C_WHITE, size=8.5)
    add_text(slide, 3.16, 6.50, 9.48, 0.44,
             "Following the November breach wave, the HK Government announced 18 cybersecurity measures (AI scans, contractor drills) and proposed PDPO amendments for mandatory breach reporting and administrative fines.",
             size=9.8, bold=False, color=RGBColor(127, 29, 29), valign=MSO_ANCHOR.MIDDLE, margin=0)

    set_notes(slide,
              "Sources: (1) Arup HK$200M deepfake conference call — HK LegCo LCQ12 (Jun 2024) & HKPF; "
              "(2) Hospital Authority Apr 2026 contractor data breach (56k+ records); "
              "(3) NCC Group Aug 2026 Threat Monitor (1,073 global ransomware attacks) & Boston Scientific incident; "
              "(4) Helpfeel/Gyazo Sep 2026 disclosure (23.62M user-related records) & Keio Corp ransomware; "
              "(5) FortiBleed Oct 2026 (86,644+ Fortinet devices across 194 countries) & IDCF Cloud (~495 orgs); "
              "(6) Binance Oct 2026 (~US$6.34B digital assets impacted); "
              "(7) HK Nov 2026 wave (URBTIX ~1.3M, SOGO up to 820k, CIC ~500k, QHMS) & PCPD 339 breach reports by Nov 29, 2026; "
              "(8) HKSAR Government 30 Nov 2026 18 measures & PDPO legislative proposals.")


def build_slide_03_hkcert_stats(prs):
    """Native Doughnut chart (60.7% Phishing) + human-factor block + complete 2023-2025 Area chart + 2026 YTD card."""
    slide = blank_slide(prs)
    add_chrome(slide, 3, "Hong Kong Threat Stats",
               "Phishing — The Human Factor in Cyber Attacks",
               "HKCERT Q3 2026 (4,404 incidents, +14.7% YoY) & Jan–Oct 2026 dataset (8,764 phishing cases, +19.7% YoY).")

    # Left: Doughnut Chart Panel
    add_card(slide, 0.6, 1.56, 4.05, 5.34, fill_color=C_BG)
    add_text(slide, 0.82, 1.70, 3.6, 0.25, "HKCERT · JULY–SEPTEMBER 2026", size=10, bold=True, color=C_MUTED, margin=0)
    add_text(slide, 0.82, 1.96, 3.6, 0.34, "4,404 Total Incidents", size=16, bold=True, color=C_NAVY, margin=0)

    donut_data = CategoryChartData()
    donut_data.categories = [
        "Phishing (2,672)",
        "Botnet (729)",
        "Other incidents (534)",
        "Vulnerable systems (469)",
    ]
    donut_data.add_series("Q3 2026", (2672, 729, 534, 469))
    donut_chart = slide.shapes.add_chart(
        XL_CHART_TYPE.DOUGHNUT, Inches(0.75), Inches(2.38), Inches(3.75), Inches(3.40), donut_data
    ).chart
    donut_chart.has_legend = True
    donut_chart.legend.position = 2  # bottom
    donut_chart.legend.font.size = Pt(9.2)
    for idx, pt in enumerate(donut_chart.plots[0].series[0].points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = [C_PLUM, RGBColor(148, 163, 184), C_AMBER, C_BLUE][idx]
    add_text(slide, 1.80, 3.56, 1.65, 0.68, "60.7%\nPhishing", size=13.5, bold=True, color=C_PLUM,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Center: Key Insight + 2x2 Entry Point Grid
    add_text(slide, 4.92, 1.64, 3.5, 0.24, "SERVICES IMPERSONATED", size=10, bold=True, color=C_VIOLET, margin=0)
    add_text(slide, 4.92, 1.92, 3.5, 0.72, "Phishing targets the human—not the firewall.", size=18, bold=True, color=C_NAVY, margin=0)
    add_text(slide, 4.92, 2.72, 3.5, 1.05,
             "In Q3 2026, ~46% of phishing incidents targeted social media & IM services, while 21% targeted banking, finance & e-payment services.",
             size=11, color=C_TEXT, margin=0)
    add_rect(slide, 4.92, 3.84, 3.5, 0.015, fill_color=C_BORDER)
    add_text(slide, 4.92, 3.98, 3.5, 0.25, "PHISHING CAN BE AN ENTRY POINT FOR", size=9.5, bold=True, color=C_MUTED, margin=0)
    for i, lbl in enumerate(["Malware", "Ransomware", "Account Compromise", "Data Breaches"]):
        bx = 4.92 + (i % 2) * 1.80
        by = 4.30 + (i // 2) * 0.70
        add_rect(slide, bx, by, 1.68, 0.56, fill_color=C_PLUM, rounded=True, radius=0.14)
        add_text(slide, bx, by, 1.68, 0.56, lbl, size=10.5, bold=True, color=C_WHITE,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_card(slide, 4.92, 5.88, 3.50, 1.02, fill_color=C_AMBER_BG, border_color=C_AMBER)
    add_text(slide, 5.08, 5.98, 3.18, 0.82,
             "⚠  PCPD (as of 29 Nov 2026): 339 HK breach notifications (+50.7% YoY; 165 involving hacker attacks).",
             size=10.2, bold=True, color=C_TEXT, margin=0)

    # Right: Full-Year 2023-2025 Area Chart + Separate 2026 YTD Box
    add_card(slide, 8.68, 1.56, 4.05, 5.34, fill_color=C_LAVENDER, border_color=C_VIOLET)
    add_text(slide, 8.90, 1.70, 3.6, 0.25, "FULL-YEAR HKCERT TREND", size=10, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 8.90, 1.96, 3.6, 0.34, "Annual Phishing (2023–2025)", size=15.5, bold=True, color=C_NAVY, margin=0)

    area_data = CategoryChartData()
    area_data.categories = ["2023", "2024", "2025"]
    area_data.add_series("Phishing", (3752, 7811, 8973))
    area_chart = slide.shapes.add_chart(
        XL_CHART_TYPE.AREA, Inches(8.85), Inches(2.42), Inches(3.72), Inches(2.85), area_data
    ).chart
    area_chart.has_legend = False
    area_series = area_chart.plots[0].series[0]
    area_series.format.fill.solid()
    area_series.format.fill.fore_color.rgb = C_PLUM
    area_chart.plots[0].has_data_labels = True
    area_chart.plots[0].data_labels.font.size = Pt(10)

    # Separate 2026 YTD comparison card (avoids partial-year dip distortion)
    add_card(slide, 8.90, 5.42, 3.61, 1.32, fill_color=C_WHITE, border_color=C_VIOLET)
    add_text(slide, 9.06, 5.52, 3.30, 0.24, "JAN–OCT 2026 YTD (10 MONTHS)", size=9.5, bold=True, color=C_VIOLET, margin=0)
    add_text(slide, 9.06, 5.80, 1.55, 0.44, "8,764", size=24, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 10.65, 5.90, 1.70, 0.30, "+19.7% YoY", size=12, bold=True, color=C_RED, align=PP_ALIGN.RIGHT, margin=0)
    add_text(slide, 9.06, 6.32, 3.30, 0.34, "vs. 7,319 cases in Jan–Oct 2025 (hkcert.org/statistic)",
             size=9.2, color=C_MUTED, url="https://www.hkcert.org/statistic", margin=0)

    set_notes(slide,
              "Sources: HKCERT Q3 2026 Quarterly Security Report (4,404 total incidents: 2,672 phishing = 60.7%, 729 botnet, 534 other incidents, 469 vulnerable systems); "
              "HKCERT Annual & Jan–Oct 2026 Phishing Dataset (2023: 3,752; 2024: 7,811; 2025: 8,973; Jan–Oct 2026: 8,764 vs 7,319 in Jan–Oct 2025); "
              "PCPD statement as of 29 Nov 2026 (339 notifications, +50.7% YoY, 165 involving hacker attacks).")


def build_slide_04_breach_costs(prs):
    """IBM Cost of a Data Breach Report 2026 (602 orgs, Mar 2025-Feb 2026)."""
    slide = blank_slide(prs)
    add_chrome(slide, 4, "Business Impact",
               "The Real Cost of Phishing & AI-Driven Breaches",
               "IBM Cost of a Data Breach Report 2026 (global average: US$4.99M, +12% YoY across 602 organisations).")

    add_rect(slide, 0.6, 1.60, 4.95, 5.26, fill_color=C_PLUM, rounded=True, radius=0.04)
    add_text(slide, 0.90, 1.84, 4.35, 0.28, "💲  COSTLIEST INITIAL ATTACK VECTOR", size=10.5, bold=True, color=RGBColor(233, 213, 255), margin=0)
    add_text(slide, 0.90, 2.20, 4.35, 0.85, "$5.29M", size=46, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 0.90, 3.12, 4.35, 0.88,
             "Voice and SMS phishing recorded the highest average breach cost among the initial attack vectors assessed, exceeding the US$4.99M global average.",
             size=11.2, color=RGBColor(243, 232, 255), margin=0)

    add_rect(slide, 0.90, 4.18, 4.35, 2.40, fill_color=RGBColor(59, 16, 61), rounded=True, radius=0.06)
    add_text(slide, 1.08, 4.30, 4.0, 0.26, "2026 OVERLAPPING CATEGORY AVERAGES (USD)", size=9.2, bold=True, color=RGBColor(233, 213, 255), margin=0)
    bars = [
        ("Global Average", "$4.99M", 2.95),
        ("Voice & SMS Phishing", "$5.29M", 3.20),
        ("Lifecycle >200 Days", "$5.65M", 3.45),
        ("AI-Enabled Breaches", "$6.00M", 3.72),
    ]
    for i, (lbl, val, bw) in enumerate(bars):
        by = 4.62 + i * 0.48
        add_text(slide, 1.08, by, 2.6, 0.22, lbl, size=9.5, color=C_WHITE, margin=0)
        add_text(slide, 3.80, by, 1.25, 0.22, val, size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.RIGHT, margin=0)
        add_rect(slide, 1.08, by + 0.24, 3.95, 0.11, fill_color=RGBColor(95, 39, 98), rounded=True, radius=0.4)
        add_rect(slide, 1.08, by + 0.24, bw, 0.11, fill_color=RGBColor(196, 181, 253), rounded=True, radius=0.4)

    rows = [
        ("25%", "One in Four Malicious Breaches Was AI-Enabled",
         "AI-enabled malicious breaches accounted for 25% of malicious incidents studied, pushing affected breach averages to US$6.00M.", C_PLUM),
        ("+56%", "Year-on-Year Increase in AI-Enabled Breaches",
         "Attackers increasingly leverage AI for voice cloning, tailored lures, and automated exploitation compared with the prior study.", C_VIOLET),
        ("247 Days", "Average Lifecycle to Identify & Contain a Breach",
         "Comprises 183 days to identify + 64 days to contain. Breaches exceeding 200 days averaged US$5.65M (Mar 2025–Feb 2026 research window).", C_AMBER),
    ]
    for i, (big_num, head, desc, col) in enumerate(rows):
        ry = 1.66 + i * 1.76
        add_text(slide, 5.85, ry + 0.12, 2.0, 0.65, big_num, size=32, bold=True, color=col, margin=0)
        add_text(slide, 7.95, ry + 0.08, 4.75, 0.40, head, size=14, bold=True, color=C_NAVY, margin=0)
        add_text(slide, 7.95, ry + 0.52, 4.75, 0.95, desc, size=11.3, color=C_TEXT, margin=0)
        if i < 2:
            add_rect(slide, 5.85, ry + 1.56, 6.85, 0.015, fill_color=C_BORDER)

    set_notes(slide,
              "Source: IBM & Ponemon Institute Cost of a Data Breach Report 2026 (602 organisations studied between Mar 2025 and Feb 2026). "
              "Global average: US$4.99M (+12% YoY); Voice & SMS phishing: US$5.29M; AI-enabled malicious breaches: 25% of malicious breaches (+56% YoY), US$6.00M; "
              "Mean lifecycle: 247 days (183 identify + 64 contain), >200 days US$5.65M. Category averages are overlapping study cohorts.")


def build_slide_05_attack_surface(prs):
    """Radial Hub-and-Spoke Attack Surface layout."""
    slide = blank_slide(prs)
    add_chrome(slide, 5, "Your Digital Footprint",
               "A Day in the Life: Your Digital Attack Surface",
               "Every device, messaging channel, and social account forms a connected entry point.")

    quads = [
        (0.60, 1.65, "✉  Communication Channels", C_PLUM, C_LAVENDER,
         "Work & personal email  •  WhatsApp / Telegram  •  SMS & voice calls"),
        (8.48, 1.65, "💻  Devices & Portable Media", C_BLUE, C_BLUE_BG,
         "Company laptop & VD  •  Mobile phone & tablet  •  USB / external drives"),
        (0.60, 4.42, "🌐  Social Media Footprint", C_VIOLET, C_LAVENDER,
         "LinkedIn OSINT  •  Facebook & Instagram  •  Public posts may fuel targeted phishing"),
        (8.48, 4.42, "☁  Work Environment", C_GREEN, C_GREEN_BG,
         "Office & home Wi-Fi  •  Company VPN  •  Cloud apps & code repositories"),
    ]
    for x, y, title, col, bg, body in quads:
        add_card(slide, x, y, 4.25, 2.28, accent_color=col, fill_color=bg)
        add_text(slide, x + 0.24, y + 0.28, 3.77, 0.40, title, size=14.5, bold=True, color=col, margin=0)
        add_text(slide, x + 0.24, y + 0.80, 3.77, 1.25, body, size=12.5, color=C_TEXT, margin=0)

    add_oval(slide, 5.20, 2.55, 2.93, 2.93, fill_color=C_LAVENDER, border_color=C_VIOLET, border_pt=2)
    add_oval(slide, 5.42, 2.77, 2.49, 2.49, fill_color=C_PLUM)
    add_text(slide, 5.55, 3.25, 2.23, 0.45, "👤", size=26, color=C_WHITE, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 5.55, 3.72, 2.23, 0.75, "Your Daily\nFootprint", size=17, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 5.55, 4.50, 2.23, 0.45, "One compromised account creates wider risks", size=9.2, color=RGBColor(233, 213, 255), align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 4.85, 5.66, 3.63, 1.00,
             "Never reuse corporate passwords or send internal HKMA files to personal accounts.",
             size=11.5, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=0)

    set_notes(slide, "Illustrates employee digital touchpoints across communications, devices, social OSINT exposure, and work networks.")


def build_slide_06_social_engineering(prs):
    """Unboxed 3-col motives split + 3 common technique bands + dark video bar."""
    slide = blank_slide(prs)
    add_chrome(slide, 6, "Social Engineering",
               "Why HKMA Is a High-Value Target",
               "Attackers may target employees across three common techniques to circumvent technical controls.")

    add_text(slide, 0.60, 1.62, 3.8, 0.26, "🏢  HIGH-VALUE TARGET", size=10, bold=True, color=C_PLUM, margin=0)
    add_text(slide, 0.60, 1.94, 3.8, 1.15, "Attackers target people to bypass technical security controls.", size=17, bold=True, color=C_NAVY, margin=0)

    add_rect(slide, 4.60, 1.66, 0.015, 1.55, fill_color=C_BORDER)
    add_text(slide, 4.82, 1.66, 3.7, 0.30, "💳  To Steal Money or Identity", size=12.5, bold=True, color=C_AMBER, margin=0)
    add_text(slide, 4.82, 2.02, 3.7, 1.15, "Fake shopping sites, fraudulent prize notifications, leave alerts, and too-good-to-be-true investment scams.", size=11.5, color=C_TEXT, margin=0)

    add_rect(slide, 8.70, 1.66, 0.015, 1.55, fill_color=C_BORDER)
    add_text(slide, 8.92, 1.66, 3.8, 0.30, "🛡  To Access Internal HKMA Data", size=12.5, bold=True, color=C_RED, margin=0)
    add_text(slide, 8.92, 2.02, 3.8, 1.15, "Tricking staff into entering credentials on fake portals or installing keyloggers and screen-capture malware.", size=11.5, color=C_TEXT, margin=0)
    add_rect(slide, 0.60, 3.38, 12.133, 0.015, fill_color=C_BORDER)

    vectors = [
        ("TECHNIQUE 01", "Email & SMS Phishing", "Mass or spear-phished HR/IT alerts with spoofed sender domains.", C_LAVENDER, C_PLUM, "✉"),
        ("TECHNIQUE 02", "Voice Phishing (Vishing)", "Urgent phone calls spoofing caller IDs or using AI-cloned voices.", C_AMBER_BG, C_AMBER, "📞"),
        ("TECHNIQUE 03", "AI Audio & Video Deepfakes", "AI-generated or manipulated audio and video impersonating executives.", C_RED_BG, C_RED, "🎥"),
    ]
    for i, (tag, title, desc, bg, col, glyph) in enumerate(vectors):
        x = 0.60 + i * 4.11
        add_rect(slide, x, 3.60, 3.91, 2.15, fill_color=bg, rounded=True, radius=0.05)
        add_text(slide, x + 0.25, 3.78, 2.6, 0.26, tag, size=10, bold=True, color=col, margin=0)
        add_text(slide, x + 3.10, 3.72, 0.6, 0.40, glyph, size=18, color=col, align=PP_ALIGN.RIGHT, margin=0)
        add_text(slide, x + 0.25, 4.14, 3.41, 0.38, title, size=15, bold=True, color=C_NAVY, margin=0)
        add_text(slide, x + 0.25, 4.60, 3.41, 1.00, desc, size=11.5, color=C_TEXT, margin=0)

    add_rect(slide, 0.60, 5.96, 12.133, 0.92, fill_color=C_NAVY, rounded=True, radius=0.06)
    add_icon_badge(slide, 0.85, 6.16, "▶", bg_color=C_VIOLET, text_color=C_WHITE, size_in=0.50)
    add_text(slide, 1.52, 6.08, 7.2, 0.28, "TRAINING VIDEO · Social Engineering & Phishing Awareness", size=11, bold=True, color=RGBColor(196, 181, 253), margin=0)
    add_text(slide, 1.52, 6.38, 7.2, 0.34, "Watch: Social Engineering & Phishing Awareness", size=13, bold=True, color=C_WHITE, margin=0)
    add_rect(slide, 9.65, 6.14, 2.80, 0.54, fill_color=C_VIOLET, rounded=True, radius=0.14)
    add_text(slide, 9.65, 6.14, 2.80, 0.54, "youtu.be/fHhNWAKw0bY  ↗", size=11, bold=True, color=C_WHITE,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, url="https://youtu.be/fHhNWAKw0bY", margin=0)

    set_notes(slide, "Training video link: https://youtu.be/fHhNWAKw0bY. Highlight how financial institutions face both personal fraud and targeted corporate reconnaissance.")


def build_slide_07_phishing_email(prs):
    """Authentic Outlook phishing window mockup (5 red flags matching attached Outlook format) + unboxed checklist."""
    slide = blank_slide(prs)
    add_chrome(slide, 7, "Phishing Anatomy — Part 1",
               "Spot the 5 Red Flags in Suspicious Outlook Emails",
               "Inspect real-world Outlook cues—spoofed subdomains, urgency, external banner, hover URL, and .pdf.exe traps.")

    # Left: Authentic Outlook Window
    add_card(slide, 0.6, 1.56, 7.35, 5.36, fill_color=C_WHITE, border_color=RGBColor(203, 213, 225))
    # Classic Blue Outlook Title Bar
    add_rect(slide, 0.6, 1.56, 7.35, 0.40, fill_color=C_OUTLOOK)
    add_rect(slide, 0.78, 1.65, 0.22, 0.22, fill_color=RGBColor(43, 125, 233), rounded=True, radius=0.15)
    add_text(slide, 0.78, 1.65, 0.22, 0.22, "O", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 1.08, 1.63, 2.0, 0.26, "Outlook", size=11.5, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 6.70, 1.63, 1.15, 0.26, "—   □   ✕", size=10.5, color=C_WHITE, align=PP_ALIGN.RIGHT, margin=0)

    # Action Toolbar
    add_rect(slide, 0.6, 1.96, 7.35, 0.42, fill_color=C_WHITE, border_color=C_BORDER)
    for bx, bw, lbl in [(4.25, 0.85, "↩ Reply"), (5.18, 1.02, "↩ Reply All"), (6.28, 0.96, "↪ Forward")]:
        add_rect(slide, bx, 2.03, bw, 0.28, fill_color=C_WHITE, border_color=RGBColor(203, 213, 225), rounded=True, radius=0.15)
        add_text(slide, bx, 2.03, bw, 0.28, lbl, size=9.5, bold=True, color=C_TEXT, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 7.30, 2.03, 0.50, 0.28, "•••", size=10, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Purple IT Avatar
    add_oval(slide, 0.82, 2.54, 0.62, 0.62, fill_color=RGBColor(142, 68, 173))
    add_text(slide, 0.82, 2.56, 0.62, 0.58, "IT", size=15, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # From + Flag 1
    add_text(slide, 1.56, 2.50, 0.65, 0.26, "From:", size=10, color=C_MUTED, margin=0)
    add_text(slide, 2.18, 2.50, 1.10, 0.26, "IT Division", size=10.5, bold=True, color=C_NAVY, margin=0)
    add_rect(slide, 3.26, 2.48, 3.85, 0.28, fill_color=C_RED_BG, border_color=C_RED, rounded=True, radius=0.15)
    add_text(slide, 3.30, 2.49, 3.77, 0.26, "<it_div@hkma.gov.hk.verify-mail.example>",
             size=9.2, color=RGBColor(153, 27, 27), font_name="Consolas", valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_oval(slide, 7.18, 2.48, 0.26, 0.26, fill_color=C_RED)
    add_text(slide, 7.18, 2.48, 0.26, 0.26, "1", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Subject + Flag 2
    add_text(slide, 1.56, 2.84, 0.72, 0.26, "Subject:", size=10, color=C_MUTED, margin=0)
    add_text(slide, 2.26, 2.84, 4.86, 0.26, "Mailbox storage limit exceeded: action required within 24 hours",
             size=10, bold=True, color=C_NAVY, margin=0)
    add_oval(slide, 7.18, 2.83, 0.26, 0.26, fill_color=C_RED)
    add_text(slide, 7.18, 2.83, 0.26, 0.26, "2", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # To + Internet Email pill (Flag 3)
    add_text(slide, 1.56, 3.16, 2.5, 0.24, "To:   Colleague", size=10, color=C_TEXT, margin=0)
    add_rect(slide, 1.56, 3.44, 1.52, 0.28, fill_color=RGBColor(241, 245, 249), border_color=C_RED, rounded=True, radius=0.12)
    add_rect(slide, 1.64, 3.49, 0.08, 0.18, fill_color=RGBColor(165, 180, 252))
    add_text(slide, 1.78, 3.45, 1.25, 0.26, "Internet Email", size=9.5, bold=True, color=C_TEXT, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_oval(slide, 3.16, 3.44, 0.26, 0.26, fill_color=C_RED)
    add_text(slide, 3.16, 3.44, 0.26, 0.26, "3", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # External Email notice + body
    add_text(slide, 0.82, 3.84, 6.90, 0.44,
             "**EXTERNAL EMAIL** This email is from an external sender. Please be cautious with links and attachments, and verify the sender's legitimacy before taking action.",
             size=9.8, color=C_TEXT, margin=0)
    add_text(slide, 0.82, 4.34, 6.90, 0.72,
             "Dear Colleague,\nYour mailbox storage has reached 95% of the allocated limit. To avoid interruption to email service, please sign in to your mailbox and confirm your account within 24 hours.",
             size=10, color=C_TEXT, margin=0)

    # Link + Hover URL Tooltip (Flag 4)
    add_text(slide, 0.82, 5.10, 3.2, 0.28, "https://hkma.gov.hk/mailbox", size=11, bold=True, color=RGBColor(29, 78, 216), margin=0)
    add_rect(slide, 1.65, 5.40, 3.25, 0.30, fill_color=C_WHITE, border_color=C_RED, rounded=True, radius=0.1)
    add_text(slide, 1.73, 5.42, 3.10, 0.26, "https://verify-mail.example/mailbox", size=9.5, color=C_NAVY, font_name="Consolas", valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_oval(slide, 4.98, 5.41, 0.26, 0.26, fill_color=C_RED)
    add_text(slide, 4.98, 5.41, 0.26, 0.26, "4", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Sign-off + Attachment (Flag 5)
    add_text(slide, 0.82, 5.80, 4.5, 0.40, "Thank you for your prompt attention.\nIT Division", size=9.8, color=C_TEXT, margin=0)
    add_rect(slide, 0.82, 6.26, 2.75, 0.38, fill_color=C_WHITE, border_color=C_RED, rounded=True, radius=0.14)
    add_text(slide, 0.94, 6.29, 2.52, 0.32, "📄  Mailbox_Update.pdf.exe   ⌄", size=10, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_oval(slide, 3.66, 6.31, 0.26, 0.26, fill_color=C_RED)
    add_text(slide, 3.66, 6.31, 0.26, 0.26, "5", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Signature Gold + Plum bottom accent bar
    add_rect(slide, 0.6, 6.82, 6.25, 0.10, fill_color=C_GOLD)
    add_rect(slide, 6.85, 6.82, 1.10, 0.10, fill_color=C_PLUM)

    # Right: 5 Unboxed Numbered Red Flags
    flags = [
        ("1. Spoofed Subdomain", "Look after the last dot: '@hkma.gov.hk.verify-mail.example' belongs to verify-mail.example, NOT HKMA.", C_RED, "@"),
        ("2. Urgent 24-Hour Pressure", "Artificial cutoff deadlines pressure fast mistakes—and AI phishing often has zero typos.", C_AMBER, "⏰"),
        ("3. Internet Email Banner", "Shows external origin. Exercise extra caution whenever an external mail claims to be IT or HR.", C_RED, "⚑"),
        ("4. Mismatched Hover URL", "Text says hkma.gov.hk/mailbox while hovering reveals verify-mail.example. Use saved bookmarks.", C_PLUM, "🔗"),
        ("5. Double-Extension File", "Mailbox_Update.pdf.exe disguises an executable program as a PDF—never open unexpected .exe files.", C_RED, "📎"),
    ]
    for i, (head, body, col, glyph) in enumerate(flags):
        yy = 1.60 + i * 1.07
        add_icon_badge(slide, 8.20, yy + 0.14, glyph, bg_color=C_LAVENDER, text_color=col, size_in=0.40)
        add_text(slide, 8.72, yy + 0.06, 4.00, 0.28, head, size=12, bold=True, color=C_NAVY, margin=0)
        add_text(slide, 8.72, yy + 0.36, 4.00, 0.62, body, size=10, color=C_TEXT, margin=0)
        if i < 4:
            add_rect(slide, 8.20, yy + 1.00, 4.52, 0.012, fill_color=C_BORDER)

    set_notes(slide, "Outlook phishing anatomy: highlight domain spoofing after the last dot, external banner caution, AI-polished grammar, hover verification, and double-extension executables.")


def build_slide_08_phishing_portal(prs):
    slide = blank_slide(prs)
    add_chrome(slide, 8, "Phishing Anatomy — Part 2",
               "Credential Harvesting: Fake Login Portals (eLAPS Trap)",
               "Clicking a phishing link often leads to a lookalike internal login page designed to steal your password.")
    add_card(slide, 0.6, 1.60, 7.15, 5.28)
    add_rect(slide, 0.6, 1.60, 7.15, 0.46, fill_color=RGBColor(51, 65, 85))
    add_rect(slide, 1.45, 1.68, 4.6, 0.30, fill_color=RGBColor(30, 41, 59), border_color=C_RED, rounded=True, radius=0.2)
    add_text(slide, 1.55, 1.70, 4.4, 0.26, "⚠ Not secure   |   http://172.28.173.81",
             size=10, bold=True, color=RGBColor(252, 165, 165), margin=0)
    add_badge(slide, 6.20, 1.69, 1.35, 0.28, "RED FLAG #1", bg_color=C_RED, text_color=C_WHITE, size=9)
    add_text(slide, 0.9, 2.26, 6.5, 0.3, "RESTRICTED", size=11, bold=True, color=C_RED, align=PP_ALIGN.CENTER, margin=0)
    add_rect(slide, 1.1, 2.64, 6.1, 0.42, fill_color=RGBColor(107, 142, 118), border_color=C_PLUM)
    add_text(slide, 1.25, 2.69, 3.5, 0.32, "Login to eLAPS", size=12, bold=True, color=C_WHITE, margin=0)
    add_badge(slide, 5.55, 2.71, 1.5, 0.28, "RED FLAG #2", bg_color=C_PLUM, text_color=C_WHITE, size=9)
    add_text(slide, 1.6, 3.43, 1.4, 0.35, "User ID :", size=12, bold=True, color=C_NAVY, align=PP_ALIGN.RIGHT, margin=0)
    add_rect(slide, 3.1, 3.43, 3.2, 0.36, fill_color=C_BG, border_color=C_BORDER)
    add_text(slide, 1.6, 3.96, 1.4, 0.35, "Password :", size=12, bold=True, color=C_NAVY, align=PP_ALIGN.RIGHT, margin=0)
    add_rect(slide, 3.1, 3.96, 3.2, 0.36, fill_color=C_BG, border_color=C_BORDER)
    add_text(slide, 3.1, 4.46, 3.4, 0.65, "(8–15 characters, case sensitive)\nClick here if you have forgotten your password",
             size=9.5, color=C_MUTED, margin=0)
    add_rect(slide, 2.3, 5.33, 1.4, 0.42, fill_color=C_GREEN_BG, border_color=C_GREEN, rounded=True, radius=0.1)
    add_text(slide, 2.3, 5.38, 1.4, 0.32, "Login", size=11, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER, margin=0)
    add_rect(slide, 4.0, 5.33, 1.4, 0.42, fill_color=C_RED_BG, border_color=C_RED, rounded=True, radius=0.1)
    add_text(slide, 4.0, 5.38, 1.4, 0.32, "Exit", size=11, bold=True, color=C_RED, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 0.9, 6.08, 6.5, 0.55,
             "Fake portals mimic official typography and password rules to harvest your active corporate credentials.",
             size=10, italic=True, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)

    add_text(slide, 8.05, 1.72, 4.6, 0.36, "🔓  Warning Signs on This Page", size=15, bold=True, color=C_RED, margin=0)
    add_bullets(slide, 8.02, 2.18, 4.65, 1.85, [
        ("1. Unexpected URL:", "The address (172.28.173.81) does not match the known, approved eLAPS login bookmark."),
        ("2. Unencrypted HTTP:", "Uses HTTP instead of HTTPS, exposing credentials in transit. Note: phishing sites can also use HTTPS, so a padlock alone never proves legitimacy."),
    ], size=11, space_after=10)
    add_rect(slide, 8.05, 4.08, 4.65, 0.015, fill_color=C_BORDER)

    add_card(slide, 8.05, 4.28, 4.68, 2.60, fill_color=C_GREEN_BG, border_color=C_GREEN)
    add_text(slide, 8.28, 4.46, 4.2, 0.36, "🛡  Safe Golden Rule", size=15, bold=True, color=C_GREEN, margin=0)
    add_bullets(slide, 8.26, 4.92, 4.25, 1.82, [
        ("Never Log In via Email Links:", "Open your browser and navigate using your saved HKMA intranet bookmark."),
        ("Entered Credentials?", "Contact Helpdesk Ext. 1488 immediately and follow the password-reset procedure."),
    ], size=11.2, space_after=10)

    set_notes(slide, "Note: 172.28.173.81 is an internal/RFC1918 demonstration address—teach staff to verify against approved intranet bookmarks rather than relying on IP guesses or HTTPS padlocks alone.")


def build_slide_09_genai_tools(prs):
    """Authentic HKMA Service Portal 'Which AI Tool Should I Use?' 8-row mapping table + 4-risk strip."""
    slide = blank_slide(prs)
    add_chrome(slide, 9, "Generative AI Governance",
               "Which AI Tool Should I Use? (HKMA Service Portal)",
               "Once data is submitted externally, HKMA loses full control over retention, model training, and jurisdiction.")

    # Compact 4-risk reminder bar
    add_card(slide, 0.60, 1.52, 12.133, 0.64, fill_color=C_RED_BG, border_color=C_RED)
    risks = [
        ("Data Retention:", "External tools may retain prompts & files per policy."),
        ("Model Training:", "Inputs may be used for training depending on settings."),
        ("Limited Deletion:", "Deleting a chat may not purge retained copies."),
        ("Loss of Control:", "Follow HKMA data classification rules."),
    ]
    for i, (h, b) in enumerate(risks):
        rx = 0.74 + i * 3.00
        add_text(slide, rx, 1.58, 2.88, 0.22, h, size=9.2, bold=True, color=C_RED, margin=0)
        add_text(slide, rx, 1.79, 2.88, 0.34, b, size=8.6, color=RGBColor(127, 29, 29), margin=0)

    # 8-row HKMA Service Portal Mapping Table
    add_card(slide, 0.60, 2.28, 12.133, 4.66, fill_color=C_WHITE, border_color=C_BORDER)
    add_rect(slide, 0.60, 2.28, 12.133, 0.38, fill_color=C_NAVY)
    add_text(slide, 0.80, 2.34, 4.30, 0.26, "CAPABILITY", size=9.5, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 5.20, 2.34, 2.90, 0.26, "POPULAR EXTERNAL AI TOOL", size=9.5, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 8.15, 2.34, 0.60, 0.26, "USE", size=9.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 8.85, 2.34, 3.70, 0.26, "APPROVED INTERNAL HKMA TOOL", size=9.5, bold=True, color=C_WHITE, margin=0)

    rows = [
        ("✨ Generic Productivity", "Drafting, summaries, Q&A on notes/reports", "ChatGPT & others", "SARA (sensitive data)  |  GAIS Chat (non-sensitive)", True),
        ("✏ Document & Email Editing", "Draft, edit, rewrite documents & emails", "Microsoft Copilot", "NOVA  |  SARA Edit / Compose", True),
        ("🖥 Presentation Generation", "Generate slides in HTML format", "Microsoft Copilot", "SARA Slide Generator", True),
        ("🖼 Image Generation", "Create & edit prototypes / visuals", "NanoBanana, Midjourney", "Image Generator (GenAI Studio)", False),
        ("🎙 Meeting Transcript & Summary", "English/Chinese minutes & summaries", "N/A (External prohibited)", "Meeting Assistant (GenAI Studio)", False),
        ("🔍 Deep Research", "Compare sources & gather cited answers", "Perplexity", "Deep Research Agent (GenAI Studio)", False),
        ("⚙ AI Workflow", "Build multi-step AI agents & workflows", "Manus AI, N8N & others", "Dify", False),
        ("</ > Coding Help", "IDE & Antigravity-style coding support", "Claude Code, Cursor & others", "Remote IDE", False),
    ]
    for i, (cap, sub, ext, internal, sens_ok) in enumerate(rows):
        ry = 2.68 + i * 0.53
        if i > 0:
            add_rect(slide, 0.72, ry, 11.89, 0.01, fill_color=C_BORDER)
        add_text(slide, 0.80, ry + 0.04, 4.30, 0.22, cap, size=10, bold=True, color=C_NAVY, margin=0)
        add_text(slide, 0.80, ry + 0.26, 4.30, 0.20, sub, size=8.5, color=C_MUTED, margin=0)
        add_text(slide, 5.20, ry + 0.12, 2.90, 0.28, ext, size=9.5, color=C_TEXT, margin=0)
        add_text(slide, 8.15, ry + 0.10, 0.60, 0.30, "→", size=12, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER, margin=0)
        pill_bg = C_GREEN_BG if sens_ok else C_BG
        pill_bd = C_GREEN if sens_ok else C_BORDER
        pill_fg = C_GREEN if sens_ok else C_NAVY
        add_rect(slide, 8.85, ry + 0.08, 3.68, 0.36, fill_color=pill_bg, border_color=pill_bd, rounded=True, radius=0.12)
        add_text(slide, 8.95, ry + 0.09, 3.48, 0.34, internal, size=9.2, bold=True, color=pill_fg, valign=MSO_ANCHOR.MIDDLE, margin=0)

    set_notes(slide, "Source: HKMA Innovation Hub / 01 Service Portal ('Which AI Tool Should I Use?'). Highlight SARA (sensitive) vs GAIS Chat (non-sensitive), NOVA, GenAI Studio tools, Dify, and Remote IDE.")


def build_slide_10_agentic_ai(prs):
    """OpenClaw Feb 2026 context compaction reconstruction + Conventional vs Agentic AI table."""
    slide = blank_slide(prs)
    add_chrome(slide, 10, "Case Study: Agentic AI",
               "When AI Agents Act Without Approval: OpenClaw Incident",
               "Prompt instructions alone fail under context compaction—technical permissions govern what agents can actually destroy.")

    # Left: Illustrative Reconstruction
    add_card(slide, 0.60, 1.60, 5.85, 5.28, fill_color=RGBColor(236, 229, 221), border_color=C_BORDER)
    add_rect(slide, 0.60, 1.60, 5.85, 0.48, fill_color=RGBColor(7, 94, 84))
    add_text(slide, 0.80, 1.68, 4.1, 0.32, "🤖  OpenClaw Incident (Feb 2026 · Summer Yue)", size=11.5, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 4.85, 1.70, 1.40, 0.28, "~200 emails deleted", size=9.2, bold=True, color=RGBColor(167, 243, 208), align=PP_ALIGN.RIGHT, margin=0)

    add_text(slide, 0.80, 2.16, 5.45, 0.24, "ILLUSTRATIVE RECONSTRUCTION BASED ON PUBLICLY REPORTED INCIDENT",
             size=8.5, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)

    steps = [
        (True,  RGBColor(220, 248, 198), C_NAVY, "1. Human instruction: Propose changes and confirm before acting."),
        (False, C_AMBER_BG, C_AMBER, "2. Context compaction: Long inbox session compressed context—dropping the confirmation rule while mailbox write/delete permissions stayed active."),
        (False, C_WHITE, C_RED, "3. Action: Bulk-trashing inbox messages without approval..."),
        (True,  C_RED, C_WHITE, "STOP — Repeated manual stop commands ignored until process killed"),
    ]
    ys = [2.48, 3.30, 4.62, 5.48]
    hs = [0.68, 1.18, 0.72, 0.80]
    for (is_user, bg, fg, txt), by, bh in zip(steps, ys, hs):
        bx = 1.40 if is_user else 0.82
        bw = 4.82
        add_rect(slide, bx, by, bw, bh, fill_color=bg, border_color=C_BORDER, rounded=True, radius=0.14)
        add_text(slide, bx + 0.14, by + 0.08, bw - 0.28, bh - 0.16, txt, size=10.2, bold=is_user, color=fg, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Right: Comparison Table + System-Level Rule
    add_card(slide, 6.72, 1.60, 6.01, 3.82)
    add_rect(slide, 6.72, 1.60, 6.01, 0.48, fill_color=C_NAVY)
    add_text(slide, 6.90, 1.70, 1.6, 0.28, "DIMENSION", size=10, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 8.55, 1.70, 1.95, 0.28, "CONVENTIONAL AI", size=10, bold=True, color=RGBColor(196, 181, 253), margin=0)
    add_text(slide, 10.60, 1.70, 2.0, 0.28, "AGENTIC AI SYSTEM", size=10, bold=True, color=RGBColor(252, 211, 77), margin=0)

    rows = [
        ("Function", "Generates responses and content", "Performs multi-step tasks using tools"),
        ("Access", "Often limited to supplied info", "May hold delegated system permissions"),
        ("Main Risks", "Incorrect outputs & data disclosure", "Unauthorised actions, data loss & leaks"),
        ("Controls", "Data handling & output verification", "Least privilege, scoped tokens & enforced approvals"),
    ]
    for i, (dim, gen, ag) in enumerate(rows):
        ry = 2.16 + i * 0.80
        add_text(slide, 6.90, ry + 0.08, 1.55, 0.60, dim, size=10.8, bold=True, color=C_PLUM, margin=0)
        add_text(slide, 8.55, ry + 0.08, 1.95, 0.60, gen, size=10, color=C_TEXT, margin=0)
        add_text(slide, 10.60, ry + 0.08, 2.00, 0.60, ag, size=10, bold=True, color=C_NAVY, margin=0)
        if i < 3:
            add_rect(slide, 6.90, ry + 0.72, 5.65, 0.015, fill_color=C_BORDER)

    add_card(slide, 6.72, 5.60, 6.01, 1.28, fill_color=C_NAVY, border_color=C_NAVY)
    add_text(slide, 6.96, 5.78, 5.55, 0.92,
             "🛡  System-Level Rule: Prompt restrictions alone are insufficient. Enforce least privilege and mandatory human approval at the system level for destructive actions.",
             size=11.2, bold=True, color=C_WHITE, margin=0)

    set_notes(slide, "Source: Publicly reported OpenClaw incident (Summer Yue, Feb 2026) involving ~200 deleted emails after context compaction dropped prompt constraints while write/delete permissions remained active.")


def build_slide_11_im_deepfake(prs):
    slide = blank_slide(prs)
    add_chrome(slide, 11, "Instant Messaging & Deepfakes",
               "Use of Instant Messaging Tools & Deepfake Defense",
               "Never store, process, or transmit classified HKMA information on unauthorised IM tools or personal mobile devices.")
    add_card(slide, 0.6, 1.56, 3.65, 1.36, fill_color=C_GREEN_BG, border_color=C_GREEN)
    add_text(slide, 0.80, 1.70, 3.25, 0.35, "✓  HKMA NexChat", size=14, bold=True, color=C_GREEN, margin=0)
    add_text(slide, 0.80, 2.10, 3.25, 0.65, "Unclassified information only.\nSetup via Helpdesk Ext. 1488.", size=11, color=C_TEXT, margin=0)

    add_card(slide, 4.45, 1.56, 3.65, 1.36, fill_color=C_AMBER_BG, border_color=C_AMBER)
    add_text(slide, 4.65, 1.70, 3.25, 0.35, "⚠  WhatsApp · WeChat · Telegram", size=14, bold=True, color=C_AMBER, margin=0)
    add_text(slide, 4.65, 2.10, 3.25, 0.65, "Informal + unclassified chat only.\nNEVER share classified data.", size=11, color=C_TEXT, margin=0)

    add_card(slide, 0.6, 3.12, 7.50, 3.76)
    add_rect(slide, 4.35, 3.12, 0.015, 3.76, fill_color=C_BORDER)
    add_text(slide, 0.85, 3.30, 3.2, 0.32, "✓  DOs", size=13, bold=True, color=C_GREEN, margin=0)
    add_bullets(slide, 0.82, 3.68, 3.30, 3.05, [
        "Share unclassified info only.",
        "Use strictly for informal comms.",
        "Install only from official app stores.",
        "Enable PIN / biometric lock on IM & phone.",
        "Verify IM web login URLs before scanning QR.",
    ], size=10.5, bullet_char="✓ ", space_after=8)

    add_rect(slide, 4.365, 3.12, 3.735, 3.76, fill_color=C_RED_BG)
    add_text(slide, 4.62, 3.30, 3.2, 0.32, "✕  DON'Ts", size=13, bold=True, color=C_RED, margin=0)
    add_bullets(slide, 4.58, 3.68, 3.30, 3.05, [
        "NEVER store, process, or send classified data on IM or mobile devices.",
        "NEVER use unauthorised IM tools inside Corporate Virtual Desktop (VD).",
        "NEVER use IM tools with dubious reputation or known security issues.",
    ], size=10.5, bullet_char="✕ ", space_after=11)

    add_card(slide, 8.32, 1.56, 4.41, 5.32, fill_color=C_NAVY, border_color=C_NAVY)
    add_text(slide, 8.55, 1.72, 1.75, 0.24, "+852 6••• ••••", size=9.5, font_name="Consolas", color=RGBColor(148, 163, 184), margin=0)
    add_text(slide, 10.30, 1.72, 2.22, 0.24, "Illustrative impersonation scenario", size=8.8, bold=True, color=RGBColor(248, 113, 113), align=PP_ALIGN.RIGHT, margin=0)
    add_text(slide, 8.55, 2.02, 3.95, 0.26, "ARUP CASE (2024) · HK$200M LOSS", size=9.8, bold=True, color=RGBColor(248, 113, 113), margin=0)
    add_text(slide, 8.55, 2.30, 3.95, 0.60, "Fraudsters Used Pre-Recorded AI Deepfake Video Participants", size=14, bold=True, color=C_WHITE, margin=0)
    bubbles = [
        "\"Hi, it's the Director. I've changed my number — save this one.\"",
        "\"Are you at your desk? I need something handled urgently and confidentially.\"",
        "\"Don't mention this to the team yet. Can you join a quick video call?\"",
    ]
    for i, msg in enumerate(bubbles):
        by = 3.02 + i * 0.56
        add_rect(slide, 8.55, by, 3.95, 0.44, fill_color=RGBColor(30, 41, 59),
                 border_color=RGBColor(71, 85, 105), rounded=True, radius=0.15)
        add_text(slide, 8.68, by + 0.05, 3.70, 0.34, msg, size=9.2, color=RGBColor(226, 232, 240), margin=0)
    add_text(slide, 8.55, 4.74, 3.95, 0.28,
             "New number • Urgency • Secrecy • Channel switch",
             size=9.5, bold=True, color=RGBColor(252, 165, 165), align=PP_ALIGN.CENTER, margin=0)
    add_rect(slide, 8.55, 5.14, 3.95, 1.52, fill_color=C_PLUM, rounded=True, radius=0.08)
    add_text(slide, 8.75, 5.26, 3.55, 0.28, "📞  HOW TO VERIFY", size=10, bold=True, color=RGBColor(233, 213, 255), margin=0)
    add_text(slide, 8.75, 5.56, 3.55, 0.98,
             "A video call is NOT proof of identity. Always verify unusual requests through an independently initiated channel using a known official number.",
             size=10.8, bold=True, color=C_WHITE, margin=0)

    set_notes(slide, "Source: HKSAR LegCo LCQ12 (Jun 2024) noting fraudsters in the 2024 Arup HK$200M incident used pre-recorded deepfake video footage; DPO G3 rules 10.3(a) & 11.5(b) on classified data boundaries.")


def build_slide_12_accounts_devices(prs):
    """Horizontal Swimlanes (Account & Access, Your Device, Data Boundaries)."""
    slide = blank_slide(prs)
    add_chrome(slide, 12, "Core Principles — Access & Devices",
               "Account Access, Device Hygiene & Data Boundaries",
               "Three daily operational guardrails that protect HKMA endpoints and sensitive data.")

    lanes = [
        ("PILLAR 01", "Account & Access", C_PLUM, C_LAVENDER, "🔑", [
            ("Least Privilege", "Grant access strictly on a need-to-know basis."),
            ("Periodic Review", "Document and review granted privileges regularly."),
            ("Timely Revocation", "Revoke temporary/emergency rights after inactivity or completion."),
        ]),
        ("PILLAR 02", "Your Device", C_BLUE, C_BLUE_BG, "💻", [
            ("Screen & Cable Lock", "Lock screen when stepping away; attach a cable lock when unattended."),
            ("IT-Approved Updates", "Install IT-approved updates promptly when prompted and follow IT patching guidance."),
            ("Security Logging", "HKMA laptop/VD usage is subject to monitoring; policy violations are logged."),
        ]),
        ("PILLAR 03", "Data Boundaries", C_RED, C_RED_BG, "🚫", [
            ("No Personal Email", "Never use personal/external email for work or forward internal data."),
            ("No Personal Storage", "Never store HKMA files on personal USBs or unapproved cloud drives."),
            ("Immediate Alert", "Lost device or suspected breach? Call Helpdesk Ext. 1488 right away."),
        ]),
    ]
    for i, (tag, title, col, tint, glyph, pts) in enumerate(lanes):
        ly = 1.60 + i * 1.80
        add_card(slide, 0.60, ly, 12.133, 1.62, fill_color=tint)
        add_rect(slide, 0.60, ly, 2.35, 1.62, fill_color=col)
        add_text(slide, 0.80, ly + 0.34, 1.95, 0.28, f"{glyph}  {tag}", size=10, bold=True, color=RGBColor(241, 245, 249), margin=0)
        add_text(slide, 0.80, ly + 0.68, 1.95, 0.65, title, size=16.5, bold=True, color=C_WHITE, margin=0)

        for j, (h, b) in enumerate(pts):
            px = 3.15 + j * 3.18
            if j > 0:
                add_rect(slide, px - 0.14, ly + 0.24, 0.015, 1.14, fill_color=C_BORDER)
            add_text(slide, px, ly + 0.30, 2.90, 0.32, h, size=12.5, bold=True, color=C_NAVY, margin=0)
            add_text(slide, px, ly + 0.68, 2.90, 0.78, b, size=10.8, color=C_TEXT, margin=0)

    set_notes(slide, "Internal standard alignment: HKMA IT Security Policy v5.1.")


def build_slide_13_passwords(prs):
    """NIST SP 800-63B-4 aligned password, passphrase & MFA guidance."""
    slide = blank_slide(prs)
    add_chrome(slide, 13, "Core Principles — Passwords & MFA",
               "Passwords, Passphrases & Multi-Factor Authentication",
               "Aligned with NIST SP 800-63B-4: focus on length (15+ characters), uniqueness, approved managers, and MFA.")

    rules = [
        ("01", "Replace Default Passwords", "Immediately change vendor-supplied passwords ('admin', 'default', 'password')."),
        ("02", "Unique Passwords Per Account", "Never reuse corporate passwords on external websites or personal services."),
        ("03", "No Plaintext or Sticky Notes", "Never store passwords in unsecured locations or plaintext files on shared drives."),
        ("04", "Approved Managers & MFA", "Use an HKMA-approved password manager and never approve unexpected MFA requests."),
    ]
    for i, (num, head, desc) in enumerate(rules):
        ry = 1.66 + i * 1.32
        add_text(slide, 0.60, ry + 0.08, 0.55, 0.45, num, size=19, bold=True, color=C_PLUM, margin=0)
        add_text(slide, 1.22, ry + 0.06, 4.45, 0.32, head, size=13, bold=True, color=C_NAVY, margin=0)
        add_text(slide, 1.22, ry + 0.40, 4.45, 0.72, desc, size=10.8, color=C_TEXT, margin=0)
        if i < 3:
            add_rect(slide, 0.60, ry + 1.18, 5.05, 0.015, fill_color=C_BORDER)

    # Weak Practices
    add_card(slide, 5.95, 1.60, 6.78, 2.48, fill_color=C_RED_BG, border_color=C_RED)
    add_text(slide, 6.20, 1.74, 3.6, 0.32, "✕  Weak Password Practices", size=13, bold=True, color=C_RED, margin=0)
    add_text(slide, 9.50, 1.76, 3.00, 0.28, "Easily guessed or credential-stuffed", size=9.8, bold=True, color=C_RED, align=PP_ALIGN.RIGHT, margin=0)
    weak = ["Password1", "CompanyName2026", "Qwerty!23", "JohnDoe!2026", "1234abcd", "P@ssw0rd!"]
    for idx, pw in enumerate(weak):
        wx = 6.20 + (idx % 3) * 2.12
        wy = 2.18 + (idx // 3) * 0.56
        add_rect(slide, wx, wy, 2.00, 0.44, fill_color=C_WHITE, border_color=C_RED, rounded=True, radius=0.1)
        add_text(slide, wx, wy, 2.00, 0.44, pw, size=10.5, color=C_RED, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font_name="Consolas", margin=0)
    add_text(slide, 6.20, 3.36, 6.28, 0.58,
             "Predictable patterns, names/dates, simple symbol swaps (@ for a), reused logins, and single-factor access fail quickly against automated attacks.",
             size=10.2, color=RGBColor(127, 29, 29), margin=0)

    # Strong Practices
    add_card(slide, 5.95, 4.26, 6.78, 2.62, fill_color=C_GREEN_BG, border_color=C_GREEN)
    add_text(slide, 6.20, 4.40, 4.0, 0.32, "🔒  Strong Practices (NIST SP 800-63B-4)", size=13, bold=True, color=C_GREEN, margin=0)
    add_text(slide, 10.10, 4.42, 2.40, 0.28, "Length + Uniqueness + MFA", size=9.8, bold=True, color=C_GREEN, align=PP_ALIGN.RIGHT, margin=0)
    cards = [
        ("15+ Chars", "Minimum single-factor target"),
        ("Random Words", "Unrelated memorable passphrase"),
        ("Unique Only", "Never shared across sites"),
        ("MFA Enabled", "Reject unexpected prompts"),
    ]
    for idx, (title, sub) in enumerate(cards):
        wx = 6.20 + idx * 1.59
        add_rect(slide, wx, 4.86, 1.48, 1.05, fill_color=C_WHITE, border_color=C_GREEN, rounded=True, radius=0.1)
        add_text(slide, wx + 0.04, 4.96, 1.40, 0.34, title, size=11.5, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER, margin=0)
        add_text(slide, wx + 0.06, 5.34, 1.36, 0.48, sub, size=9.2, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 6.20, 6.08, 6.28, 0.64,
             "Note: Never use any publicly known training examples (such as 'correct horse battery staple') as a real password.",
             size=10.2, bold=True, color=RGBColor(6, 78, 59), margin=0)

    set_notes(slide, "Source: NIST SP 800-63B-4 (Digital Identity Guidelines) — recommends 15+ characters for password-only accounts, removes arbitrary composition rules, bans breached/common examples, and stresses MFA.")


def build_slide_14_comms_reporting(prs):
    slide = blank_slide(prs)
    add_chrome(slide, 14, "Core Principles — Comms & Reporting",
               "Secure Communication & Incident Escalation",
               "Protect external transfers and choose the right reporting action depending on whether you interacted with a threat.")

    add_card(slide, 0.6, 1.60, 12.133, 1.80, fill_color=C_GREEN_BG, border_color=C_GREEN)
    cols = [
        ("🎥  Unique Meeting IDs", "Set a unique ID & passcode per meeting; verify participants before starting."),
        ("🗜  Approved Transfer / Archive", "Use ICLNet or approved encrypted archives (email body stays unencrypted; share password separately)."),
        ("🛡  SR Data Handling", "Observe Security Regulations (SR) for encryption in storage, transit & distribution."),
        ("✉  No Files in Teams", "Do NOT use meeting software (Teams) for file distribution—use approved email/channels."),
    ]
    for i, (h, b) in enumerate(cols):
        cx = 0.85 + i * 2.98
        if i > 0:
            add_rect(slide, cx - 0.14, 1.84, 0.015, 1.32, fill_color=RGBColor(167, 243, 208))
        add_text(slide, cx, 1.82, 2.74, 0.32, h, size=11.5, bold=True, color=C_GREEN, margin=0)
        add_text(slide, cx, 2.22, 2.74, 1.00, b, size=10.2, color=C_TEXT, margin=0)

    # Bottom Left: Unclicked Suspicious Email Workflow
    add_card(slide, 0.6, 3.66, 7.05, 3.22)
    add_text(slide, 0.85, 3.84, 6.5, 0.36, "📨  Received a Suspicious Email (Did NOT Click)?", size=14, bold=True, color=C_AMBER, margin=0)
    add_rect(slide, 0.85, 4.34, 6.55, 0.42, fill_color=RGBColor(29, 78, 216), rounded=True, radius=0.08)
    add_text(slide, 1.05, 4.40, 6.0, 0.30, "File     Home (Active)     Send / Receive     View", size=10.5, bold=True, color=C_WHITE, margin=0)
    add_card(slide, 0.85, 4.92, 3.05, 1.72, fill_color=C_AMBER_BG, border_color=C_AMBER)
    add_text(slide, 1.02, 5.06, 2.7, 0.26, "STEP 1 · OUTLOOK RIBBON", size=9.5, bold=True, color=C_AMBER, margin=0)
    add_text(slide, 1.02, 5.38, 2.7, 1.05, "Use Advanced → Report Spam", size=14, bold=True, color=C_NAVY, margin=0)
    add_text(slide, 3.96, 5.56, 0.34, 0.40, "→", size=20, bold=True, color=C_AMBER, align=PP_ALIGN.CENTER, margin=0)
    add_card(slide, 4.35, 4.92, 3.05, 1.72, fill_color=C_AMBER_BG, border_color=C_AMBER)
    add_text(slide, 4.52, 5.06, 2.7, 0.26, "STEP 2 · SUBMIT", size=9.5, bold=True, color=C_AMBER, margin=0)
    add_text(slide, 4.52, 5.38, 2.7, 1.05, "Select reason (optional) & click OK to forward headers to IT Security.", size=11.5, color=C_TEXT, margin=0)

    # Bottom Right: Immediate Helpdesk Escalation
    add_rect(slide, 7.90, 3.66, 4.833, 3.22, fill_color=C_PLUM, rounded=True, radius=0.04)
    add_text(slide, 8.20, 3.88, 4.2, 0.28, "🎧  IMMEDIATE HELPDESK ACTION REQUIRED", size=10, bold=True, color=RGBColor(233, 213, 255), margin=0)
    add_bullets(slide, 8.16, 4.26, 4.30, 1.40, [
        ("Clicked link / opened file:", "Stop & call immediately"),
        ("Entered credentials:", "Call & follow password-reset steps"),
        ("Lost device / odd MFA prompt:", "Reject MFA & report"),
    ], size=10.8, color=RGBColor(243, 232, 255), prefix_color=C_WHITE, space_after=6)
    add_rect(slide, 8.20, 5.82, 4.23, 0.78, fill_color=C_WHITE, rounded=True, radius=0.12)
    add_text(slide, 8.40, 5.90, 2.1, 0.62, "TALK TO HELPDESK", size=11, bold=True, color=C_PLUM, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 10.20, 5.90, 2.05, 0.62, "☎ Ext. 1488", size=18, bold=True, color=C_PLUM, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, margin=0)

    set_notes(slide, "Note: ICLNet is HKICL's proprietary interbank communication network used by HKMA and banks for secure confidential exchanges.")


def build_slide_15_policy_framework(prs):
    """Statutory PDPO (DPP1-DPP6 + Nov 30 proposals) + SR + DPO S17/G3 + HKMA Policy v5.1."""
    slide = blank_slide(prs)
    add_chrome(slide, 15, "Governance & Compliance",
               "The Security Policy, Guidelines & 2026 Regulatory Updates",
               "HKMA's IT Security Policy operates within Hong Kong's statutory PDPO and Government IT security standards.")

    # Left: Statutory PDPO DPP1-DPP6 + Nov 30 2026 proposals
    add_card(slide, 0.60, 1.56, 4.10, 5.34, fill_color=C_AMBER_BG, border_color=C_AMBER)
    add_text(slide, 0.80, 1.70, 3.7, 0.32, "⚖  PDPO (Cap. 486) · 6 Principles", size=12, bold=True, color=C_AMBER, margin=0)
    principles = [
        ("DPP1", "Purpose and Manner of Collection"),
        ("DPP2", "Accuracy and Duration of Retention"),
        ("DPP3", "Use of Personal Data"),
        ("DPP4", "Security of Personal Data"),
        ("DPP5", "Information to be Generally Available"),
        ("DPP6", "Access to Personal Data"),
    ]
    for i, (n, lbl) in enumerate(principles):
        py = 2.10 + i * 0.44
        add_rect(slide, 0.80, py, 3.70, 0.36, fill_color=C_WHITE, border_color=C_AMBER, rounded=True, radius=0.12)
        add_badge(slide, 0.88, py + 0.05, 0.56, 0.26, n, bg_color=C_AMBER, text_color=C_WHITE, size=8.5)
        add_text(slide, 1.50, py + 0.04, 2.94, 0.28, lbl, size=9.5, bold=True, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=0)

    add_card(slide, 0.80, 4.86, 3.70, 1.88, fill_color=C_WHITE, border_color=C_AMBER)
    add_text(slide, 0.96, 4.98, 3.38, 0.24, "30 NOV 2026 · PROPOSED PDPO AMENDMENTS", size=9.2, bold=True, color=C_AMBER, margin=0)
    add_text(slide, 0.96, 5.26, 3.38, 1.38,
             "Covering mandatory breach reporting, administrative fines, direct data-processor regulation & retention rules (LegCo consultation scheduled 21 Dec 2026).",
             size=9.8, color=C_TEXT, margin=0)

    # Center: Gov Security Architecture
    add_card(slide, 4.92, 1.56, 2.38, 1.25, fill_color=C_BG, border_color=C_BORDER)
    add_text(slide, 5.04, 1.74, 2.14, 0.25, "REGULATIONS", size=9, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 5.04, 2.06, 2.14, 0.55, "Security Regulations (SR)", size=12, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=0)

    add_card(slide, 7.46, 1.56, 2.40, 1.25, fill_color=C_BLUE_BG, border_color=C_BLUE)
    add_text(slide, 7.58, 1.74, 2.16, 0.25, "DPO STANDARDS", size=9, bold=True, color=C_BLUE, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 7.58, 2.06, 2.16, 0.55, "Baseline (S17) & G3", size=12, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=0)

    add_card(slide, 4.92, 3.00, 4.94, 3.90, fill_color=C_GREEN_BG, border_color=C_GREEN)
    add_text(slide, 5.10, 3.16, 4.58, 0.28, "DPO / GOVCERT PRACTICE GUIDES", size=10, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER, margin=0)
    guides = ["IT Security Risk Mgmt", "Security Risk Audit", "Incident Handling", "Threat Management", "Cloud Security",
              "Data Loss Prevention", "Gateway Security", "Penetration Testing", "Web App Security"]
    for i, g in enumerate(guides):
        gx = 5.12 + (i % 3) * 1.55
        gy = 3.60 + (i // 3) * 1.04
        add_rect(slide, gx, gy, 1.44, 0.86, fill_color=C_WHITE, border_color=C_GREEN, rounded=True, radius=0.08)
        add_text(slide, gx + 0.06, gy + 0.06, 1.32, 0.74, g, size=9.6, bold=True, color=C_NAVY,
                 align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)

    # Right: HKMA Policy v5.1 Document Visual
    add_rect(slide, 10.08, 1.56, 2.65, 5.34, fill_color=C_WHITE, border_color=C_NAVY, border_pt=2, rounded=True, radius=0.04)
    add_oval(slide, 11.02, 1.98, 0.78, 0.78, fill_color=C_LAVENDER, border_color=C_PLUM, border_pt=2)
    add_text(slide, 11.02, 2.02, 0.78, 0.70, "✿", size=26, bold=True, color=C_PLUM, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 10.22, 2.88, 2.38, 0.35, "Hong Kong Monetary Authority", size=9.8, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 10.22, 3.68, 2.38, 0.65, "IT SECURITY POLICY", size=16, bold=True, color=C_NAVY, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 10.22, 4.38, 2.38, 0.35, "Version 5.1", size=13, bold=True, color=C_PLUM, align=PP_ALIGN.CENTER, margin=0)
    add_rect(slide, 10.35, 5.75, 2.12, 0.015, fill_color=C_BORDER)
    add_text(slide, 10.22, 5.90, 2.38, 0.65, "Mandatory for all staff, contractors, and HKMA systems.", size=9.6, color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)

    set_notes(slide, "Sources: Personal Data (Privacy) Ordinance (Cap. 486) Schedule 1 statutory headings (DPP1–DPP6); HKSAR Government 30 Nov 2026 proposed PDPO amendment framework ahead of 21 Dec 2026 LegCo briefing; HKMA IT Security Policy v5.1.")


def build_slide_16_resources(prs):
    """Left: HKMA Intranet Knowledge Centre (v5.1); Right: DPO Gov Network & HKPF CyberDefender/Scameter+."""
    slide = blank_slide(prs)
    add_chrome(slide, 16, "Official Resources",
               "Stay Informed & Protected: Official Portals",
               "Bookmark these internal and Hong Kong Government portals for policy guides, alerts, and scam checks.")

    add_card(slide, 0.60, 1.60, 5.85, 5.28)
    add_rect(slide, 0.60, 1.60, 5.85, 0.50, fill_color=RGBColor(49, 46, 74))
    add_text(slide, 0.82, 1.70, 4.1, 0.30, "📚  HKMA IT Security Knowledge Centre", size=12.5, bold=True, color=C_WHITE, margin=0)
    add_text(slide, 4.90, 1.72, 1.35, 0.26, "HKMA Intranet", size=9.5, color=RGBColor(233, 213, 255), align=PP_ALIGN.RIGHT, margin=0)
    add_rect(slide, 0.60, 2.10, 5.85, 0.44, fill_color=C_PLUM)
    add_text(slide, 0.82, 2.18, 5.4, 0.28, "Intranet → Policies & Guidelines → IT Policies and Guidelines", size=10.5, bold=True, color=C_WHITE, margin=0)

    add_text(slide, 0.86, 2.74, 2.5, 0.30, "Policy & Guides", size=12, bold=True, color=C_PLUM, margin=0)
    for i, item in enumerate(["IT Security Policy (v5.1)", "End-User Guidelines", "Digital Workplace Tips"]):
        add_rect(slide, 0.86, 3.16 + i * 0.68, 2.55, 0.52, fill_color=C_BG, border_color=C_BORDER, rounded=True, radius=0.08)
        add_text(slide, 1.00, 3.24 + i * 0.68, 2.25, 0.36, item, size=11, color=C_TEXT, valign=MSO_ANCHOR.MIDDLE, margin=0)

    add_text(slide, 3.65, 2.74, 2.5, 0.30, "Ongoing Updates", size=12, bold=True, color=C_PLUM, margin=0)
    for i, item in enumerate(["Weekly Reminders", "Half-Yearly Reminders", "Security Alerts"]):
        add_rect(slide, 3.65, 3.16 + i * 0.68, 2.55, 0.52, fill_color=C_LAVENDER, border_color=C_VIOLET, rounded=True, radius=0.08)
        add_text(slide, 3.79, 3.24 + i * 0.68, 2.25, 0.36, item, size=11, color=C_NAVY, valign=MSO_ANCHOR.MIDDLE, margin=0)

    add_rect(slide, 6.72, 1.60, 6.01, 2.48, fill_color=C_PLUM, rounded=True, radius=0.04)
    add_text(slide, 7.00, 1.80, 5.4, 0.26, "DIGITAL POLICY OFFICE (DPO) · GOV NETWORK", size=9.5, bold=True, color=RGBColor(233, 213, 255), margin=0)
    add_text(slide, 7.00, 2.10, 5.4, 0.38, "🛡  Anti-Phishing Resource Centre", size=17, bold=True, color=C_WHITE, margin=0)
    for i, tag in enumerate(["✓ Interactive Quizzes", "✓ Training Videos", "✓ Practical Guides"]):
        add_rect(slide, 7.00 + i * 1.84, 2.66, 1.72, 0.50, fill_color=RGBColor(95, 39, 98), rounded=True, radius=0.1)
        add_text(slide, 7.04 + i * 1.84, 2.66, 1.64, 0.50, tag, size=10, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 7.00, 3.44, 5.4, 0.36, "https://itginfo.ccgo.hksarg/content/aprc/  ↗", size=11, bold=True,
             color=RGBColor(125, 211, 252), url="https://itginfo.ccgo.hksarg/content/aprc/", margin=0)

    add_rect(slide, 6.72, 4.38, 6.01, 2.50, fill_color=C_NAVY, rounded=True, radius=0.04)
    add_text(slide, 7.00, 4.58, 5.4, 0.26, "HONG KONG POLICE FORCE (HKPF)", size=9.5, bold=True, color=RGBColor(125, 211, 252), margin=0)
    add_text(slide, 7.00, 4.88, 5.4, 0.38, "📡  CyberDefender & Scameter+ App", size=17, bold=True, color=C_WHITE, margin=0)
    for i, tag in enumerate(["✓ Scameter+ App", "✓ Scam Alerts", "✓ Tips for Parents"]):
        add_rect(slide, 7.00 + i * 1.84, 5.44, 1.72, 0.50, fill_color=RGBColor(30, 41, 59), rounded=True, radius=0.1)
        add_text(slide, 7.04 + i * 1.84, 5.44, 1.64, 0.50, tag, size=10, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, margin=0)
    add_text(slide, 7.00, 6.22, 3.2, 0.36, "https://cyberdefender.hk/  ↗", size=11, bold=True,
             color=RGBColor(125, 211, 252), url="https://cyberdefender.hk/", margin=0)
    add_text(slide, 10.20, 6.24, 2.25, 0.32, "HKCERT Advisories: hkcert.org", size=9.5,
             color=RGBColor(148, 163, 184), align=PP_ALIGN.RIGHT, url="https://www.hkcert.org/", margin=0)

    set_notes(slide, "Note: itginfo.ccgo.hksarg is accessible only on the HKSAR Government internal network (CCGO); CyberDefender and Scameter+ are official Hong Kong Police Force (HKPF) portals.")


def build_slide_17_closing(prs):
    """Dark navy closing slide: signature left purple bar, unboxed habit list + Plum Helpdesk panel."""
    slide = blank_slide(prs, bg_color=C_NAVY)
    add_rect(slide, 0.44, 0.66, 0.09, 1.05, fill_color=C_VIOLET)
    add_text(slide, 0.72, 0.66, 5.0, 0.28, "YOUR 5 DAILY HABITS", size=11, bold=True, color=RGBColor(216, 180, 254), margin=0)
    add_text(slide, 0.72, 1.00, 11.5, 0.65, "Security Starts With Your Next Click", size=34, bold=True, color=C_WHITE, margin=0)

    habits = [
        ("👁  01. Pause & Verify", "Check sender addresses, hover links, and confirm unusual requests independently."),
        ("🔑  02. Protect Credentials", "Use unique, strong passwords and never approve unexpected MFA requests."),
        ("🛡  03. Keep Data Inside", "Use approved internal tools and comply with HKMA data classification rules."),
        ("🔒  04. Lock & Patch", "Secure unattended devices and promptly follow IT Division update instructions."),
        ("📨  05. Report Fast", "Report suspicious messages immediately—early reporting helps contain incidents and minimise damage."),
    ]
    for i, (head, desc) in enumerate(habits):
        yy = 2.04 + i * 0.92
        add_text(slide, 0.72, yy + 0.08, 2.55, 0.60, head, size=12.5, bold=True,
                 color=RGBColor(216, 180, 254), valign=MSO_ANCHOR.MIDDLE, margin=0)
        add_text(slide, 3.35, yy + 0.08, 5.05, 0.60, desc, size=11,
                 color=RGBColor(226, 232, 240), valign=MSO_ANCHOR.MIDDLE, margin=0)
        if i < 4:
            add_rect(slide, 0.72, yy + 0.80, 7.68, 0.01, fill_color=RGBColor(51, 65, 85))

    add_rect(slide, 8.75, 2.02, 3.98, 4.46, fill_color=C_PLUM, rounded=True, radius=0.05)
    add_icon_badge(slide, 10.46, 2.28, "☎", bg_color=C_WHITE, text_color=C_PLUM, size_in=0.56)
    add_text(slide, 9.05, 2.95, 3.38, 0.35, "NEED HELP NOW?", size=11, bold=True,
             color=RGBColor(233, 213, 255), align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 9.05, 3.35, 3.38, 1.35,
             "Questions?  Suspicious Email?\nLost Device?  Unauthorised Access?",
             size=14.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER, margin=0)
    add_rect(slide, 9.24, 4.90, 3.0, 1.0, fill_color=C_WHITE, rounded=True, radius=0.12)
    add_text(slide, 9.24, 5.02, 3.0, 0.28, "IT HELPDESK", size=10, bold=True,
             color=C_MUTED, align=PP_ALIGN.CENTER, margin=0)
    add_text(slide, 9.24, 5.30, 3.0, 0.45, "Ext. 1488", size=24, bold=True,
             color=C_PLUM, align=PP_ALIGN.CENTER, margin=0)

    add_text(slide, 0.72, 7.02, 9.5, 0.28,
             "Hong Kong Monetary Authority  |  IT Division (IT Security)  |  Thank You",
             size=10, color=RGBColor(148, 163, 184), margin=0)
    add_text(slide, 11.2, 7.02, 1.53, 0.28, "17 / 17", size=10, bold=True,
             color=RGBColor(216, 180, 254), align=PP_ALIGN.RIGHT, margin=0)

    set_notes(slide, "Closing summary: reinforce Outlook Report Spam for unclicked suspicious emails and immediate calls to Helpdesk Ext. 1488 for clicked links, entered credentials, lost devices, or unexpected MFA prompts.")


def main():
    prs = new_presentation()
    build_slide_01_cover(prs)
    build_slide_02_timeline(prs)
    build_slide_03_hkcert_stats(prs)
    build_slide_04_breach_costs(prs)
    build_slide_05_attack_surface(prs)
    build_slide_06_social_engineering(prs)
    build_slide_07_phishing_email(prs)
    build_slide_08_phishing_portal(prs)
    build_slide_09_genai_tools(prs)
    build_slide_10_agentic_ai(prs)
    build_slide_11_im_deepfake(prs)
    build_slide_12_accounts_devices(prs)
    build_slide_13_passwords(prs)
    build_slide_14_comms_reporting(prs)
    build_slide_15_policy_framework(prs)
    build_slide_16_resources(prs)
    build_slide_17_closing(prs)

    out_path = "HKMA_IT_Security_and_You_Dec2026.pptx"
    prs.save(out_path)
    print(f"Generated {out_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
