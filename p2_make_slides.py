# -*- coding: utf-8 -*-
# ==============================================================================
# TTPU — Satellite Communication 2026/27 | Team 2 (Topic P2)
# Automated 16:9 PowerPoint Generator (14 slides + Speaker Notes)
# Reads all PNG figures & CSV tables directly from p2_outputs/ (or zip archive)
# Output: Team2_P2_Presentation.pptx (for 15 min talk + 5 min Q&A)
#
# Install first:  pip install python-pptx pillow pandas
# Run p2_link_budget.py before this script.
# ==============================================================================

import os
import zipfile
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ------------------------------------------------------------------------------
# 0. USER SETTINGS (fill GITHUB_URL if repo is already live)
# ------------------------------------------------------------------------------
GITHUB_URL = ""  # e.g., "https://github.com/username/ttpu-satcom-team2-p2"
OUTPUT_PPTX = "Team2_P2_Presentation.pptx"
OUTPUT_DIR = "p2_outputs"

# Auto-extract zip if running in a fresh Colab session
if not os.path.isdir(OUTPUT_DIR) or not os.listdir(OUTPUT_DIR):
    for candidate in ("team2_p2_outputs.zip", "team2_p2_outputs (1).zip"):
        if os.path.exists(candidate):
            os.makedirs(OUTPUT_DIR, exist_ok=True)
            with zipfile.ZipFile(candidate, "r") as zf:
                zf.extractall(OUTPUT_DIR)
            print(f"Extracted '{candidate}' -> '{OUTPUT_DIR}/'")
            break

if not os.path.isdir(OUTPUT_DIR):
    raise FileNotFoundError(
        f"Folder '{OUTPUT_DIR}/' not found. Run the calculation script first or upload team2_p2_outputs.zip."
    )

# ------------------------------------------------------------------------------
# 1. LOAD CSV DATA SAFELY
# ------------------------------------------------------------------------------
def load_csv(name):
    path = os.path.join(OUTPUT_DIR, name)
    return pd.read_csv(path) if os.path.exists(path) else None

df_ctx   = load_csv("karakalpakstan_context.csv")
df_geom  = load_csv("geometry_summary.csv")
df_itur  = load_csv("itur_p618_summary.csv")
df_lb    = load_csv("link_budget_results.csv")
df_cap   = load_csv("capacity_per_site.csv")
df_max   = load_csv("max_sites_per_beam.csv")
df_lat   = load_csv("latency_breakdown.csv")
df_tco   = load_csv("tco_per_site.csv")
df_dust  = load_csv("dust_storm_reference_mdpi2025.csv")
df_terms = load_csv("terminal_specs_reference.csv")
df_scen  = load_csv("max_sites_all_scenarios.csv")

def fmt_num(val, decimals=1, suffix="", prefix=""):
    if val is None or pd.isna(val):
        return "—"
    try:
        return f"{prefix}{float(val):,.{decimals}f}{suffix}"
    except (ValueError, TypeError):
        return str(val)

def safe_str(val):
    return "—" if val is None or pd.isna(val) else str(val)

# ------------------------------------------------------------------------------
# 2. DESIGN SYSTEM (WIDESCREEN 16:9, CLEAN TELECOM PALETTE)
# ------------------------------------------------------------------------------
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

NAVY    = RGBColor(0x0F, 0x2A, 0x4A)   # Title, headers, table headers
STEEL   = RGBColor(0x2E, 0x6D, 0xA4)   # GEO / secondary accent
CORAL   = RGBColor(0xC0, 0x50, 0x4D)   # LEO / highlight accent
AMBER   = RGBColor(0xD9, 0x77, 0x06)   # Warning / storm
GREEN   = RGBColor(0x1E, 0x84, 0x49)   # Positive / target
BG      = RGBColor(0xF5, 0xF7, 0xFA)   # Slide background
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
ZEBRA   = RGBColor(0xEA, 0xF0, 0xF6)
BORDER  = RGBColor(0xCB, 0xD5, 0xE1)
TEXT    = RGBColor(0x1E, 0x29, 0x3B)
MUTED   = RGBColor(0x64, 0x74, 0x8B)
LIGHT_BLUE = RGBColor(0xE0, 0xEC, 0xF8)
LIGHT_RED  = RGBColor(0xFB, 0xE9, 0xE7)
LIGHT_GRN  = RGBColor(0xE6, 0xF4, 0xEA)
LIGHT_AMB  = RGBColor(0xFE, 0xF3, 0xC7)

FONT_NAME = "Calibri"

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]
TOTAL_SLIDES = 14
SPLIT = {"fig3_acm_capacity_and_doppler.png": 0.478, "fig6_capacity_and_tco.png": 0.485}

# ------------------------------------------------------------------------------
# 3. REUSABLE LAYOUT HELPERS
# ------------------------------------------------------------------------------
def set_slide_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=0.75, rounded=False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            shp.adjustments[0] = 0.06
        except Exception:
            pass
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp

def add_textbox(slide, x, y, w, h, text="", font_size=12, color=TEXT,
                bold=False, italic=False, align=PP_ALIGN.LEFT,
                valign=MSO_ANCHOR.TOP, line_spacing=1.15):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    if text:
        for i, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            run = p.add_run()
            run.text = line
            run.font.name = FONT_NAME
            run.font.size = Pt(font_size)
            run.font.color.rgb = color
            run.font.bold = bold
            run.font.italic = italic
    return tb

def add_bullets(slide, x, y, w, h, items, font_size=11.5, color=TEXT, space_after=5, bullet_char="▪ "):
    """items: list of str or (bold_prefix, rest_str)"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.15
        if isinstance(item, tuple):
            rb = p.add_run()
            rb.text = bullet_char + item[0]
            rb.font.name = FONT_NAME
            rb.font.size = Pt(font_size)
            rb.font.bold = True
            rb.font.color.rgb = NAVY
            rr = p.add_run()
            rr.text = item[1]
            rr.font.name = FONT_NAME
            rr.font.size = Pt(font_size)
            rr.font.color.rgb = color
        else:
            r = p.add_run()
            r.text = bullet_char + item
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
    return tb

def add_card(slide, x, y, w, h, title, items=None, body_text=None,
             accent_color=STEEL, title_size=17, body_size=13, fill_color=WHITE):
    add_rect(slide, x, y, w, h, fill_color, border_color=BORDER, border_pt=0.75, rounded=False)
    add_rect(slide, x, y, w, 0.07, accent_color)
    add_textbox(slide, x + 0.14, y + 0.13, w - 0.28, 0.34,
                title, font_size=title_size, color=NAVY, bold=True)
    if items:
        add_bullets(slide, x + 0.14, y + 0.48, w - 0.28, h - 0.56,
                    items, font_size=body_size, color=TEXT, space_after=4.5)
    elif body_text:
        add_textbox(slide, x + 0.14, y + 0.48, w - 0.28, h - 0.56,
                    body_text, font_size=body_size, color=TEXT)

def add_kpi_card(slide, x, y, w, h, label, value, subtext="", accent_color=NAVY):
    add_rect(slide, x, y, w, h, WHITE, border_color=BORDER, border_pt=0.75)
    add_rect(slide, x, y, 0.08, h, accent_color)
    add_textbox(slide, x + 0.18, y + 0.10, w - 0.26, 0.26,
                label, font_size=12, color=MUTED, bold=True)
    add_textbox(slide, x + 0.18, y + 0.34, w - 0.26, 0.42,
                value, font_size=21, color=accent_color, bold=True)
    if subtext:
        add_textbox(slide, x + 0.18, y + 0.76, w - 0.26, 0.26,
                    subtext, font_size=12, color=TEXT)

def add_header_footer(slide, num, section_tag, title, presenter_note=""):
    set_slide_bg(slide, BG)
    # Top header bar
    add_rect(slide, 0, 0, 13.333, 0.90, NAVY)
    add_rect(slide, 0, 0.90, 13.333, 0.05, CORAL)
    add_textbox(slide, 0.50, 0.10, 8.5, 0.24,
                section_tag.upper(), font_size=11, color=RGBColor(0x93, 0xC5, 0xFD), bold=True)
    add_textbox(slide, 0.50, 0.31, 10.7, 0.50,
                title, font_size=25, color=WHITE, bold=True, valign=MSO_ANCHOR.MIDDLE)
    if presenter_note:
        add_rect(slide, 11.15, 0.24, 1.72, 0.42, RGBColor(0x1E, 0x3F, 0x66), rounded=True)
        add_textbox(slide, 11.15, 0.24, 1.72, 0.42,
                    presenter_note, font_size=12, color=WHITE, bold=True,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    # Footer bar
    add_rect(slide, 0, 7.12, 13.333, 0.015, BORDER)
    add_textbox(slide, 0.50, 7.16, 10.0, 0.28,
                "TTPU  |  Satellite Communication 2026/27  |  Team 2 — P2: Karakalpakstan Rural Mobile Backhaul",
                font_size=10, color=MUTED)
    add_textbox(slide, 11.7, 7.16, 1.15, 0.28,
                f"{num} / {TOTAL_SLIDES}", font_size=11, color=NAVY, bold=True, align=PP_ALIGN.RIGHT)

def add_picture_fit(slide, filename, box_x, box_y, max_w, max_h, half=None):
    path = os.path.join(OUTPUT_DIR, filename)
    if half and os.path.exists(path):  # use one panel of a two-panel figure
        with Image.open(path) as im:
            w, hh = im.size
            box = (0, 0, int(w * SPLIT[filename]), hh) if half == "left" else (int(w * SPLIT[filename]), 0, w, hh)
            path = os.path.join(OUTPUT_DIR, f"panel_{half}_{filename}")
            im.crop(box).save(path)
    if not os.path.exists(path):
        add_rect(slide, box_x, box_y, max_w, max_h, ZEBRA, border_color=BORDER)
        add_textbox(slide, box_x, box_y, max_w, max_h,
                    f"Missing image: {filename}", font_size=11, color=CORAL,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        return
    with Image.open(path) as im:
        w_px, h_px = im.size
    aspect = w_px / h_px
    box_aspect = max_w / max_h
    if aspect >= box_aspect:
        w_in = max_w
        h_in = max_w / aspect
    else:
        h_in = max_h
        w_in = max_h * aspect
    left = box_x + (max_w - w_in) / 2.0
    top = box_y + (max_h - h_in) / 2.0
    # Crisp white backdrop frame
    add_rect(slide, left - 0.04, top - 0.04, w_in + 0.08, h_in + 0.08, WHITE, border_color=BORDER, border_pt=0.6)
    slide.shapes.add_picture(path, Inches(left), Inches(top), width=Inches(w_in), height=Inches(h_in))

def add_styled_table(slide, x, y, w, h, headers, rows, col_widths,
                     header_font=13, body_font=13, alignments=None, highlight_rows=None):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = shape.table
    # Normalize widths cleanly to fit w
    scale = w / sum(col_widths)
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = Inches(cw * scale)

    row_h = h / n_rows
    for i in range(n_rows):
        tbl.rows[i].height = Inches(row_h)

    if alignments is None:
        alignments = [PP_ALIGN.LEFT] + [PP_ALIGN.CENTER] * (n_cols - 1)
    highlight_rows = highlight_rows or {}

    # Header
    for j, h_text in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.06)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        p = cell.text_frame.paragraphs[0]
        p.alignment = alignments[j]
        r = p.add_run()
        r.text = str(h_text)
        r.font.name = FONT_NAME
        r.font.size = Pt(header_font)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # Body rows
    for i, r_data in enumerate(rows):
        bg = highlight_rows.get(i, WHITE if i % 2 == 0 else ZEBRA)
        for j, val in enumerate(r_data):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.025)
            cell.margin_bottom = Inches(0.025)
            p = cell.text_frame.paragraphs[0]
            p.alignment = alignments[j]
            r = p.add_run()
            r.text = safe_str(val)
            r.font.name = FONT_NAME
            r.font.size = Pt(body_font)
            r.font.bold = (j == 0)
            r.font.color.rgb = TEXT
    return tbl

def add_notes(slide, text):
    ns = slide.notes_slide
    ns.notes_text_frame.text = text

def add_diagram_row(slide, y, row_label, label_color, nodes, node_fills):
    add_textbox(slide, 0.50, y + 0.25, 1.15, 0.55,
                row_label, font_size=13, color=label_color, bold=True, valign=MSO_ANCHOR.MIDDLE)
    x = 1.68
    node_w, node_h = 1.84, 0.98
    arrow_w, gap = 0.28, 0.08
    for idx, ((ntitle, nsub), nfill) in enumerate(zip(nodes, node_fills)):
        shp = add_rect(slide, x, y, node_w, node_h, nfill, border_color=label_color, border_pt=1.0, rounded=True)
        add_textbox(slide, x + 0.06, y + 0.06, node_w - 0.12, 0.34,
                    ntitle, font_size=13, color=NAVY, bold=True,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, x + 0.06, y + 0.40, node_w - 0.12, 0.52,
                    nsub, font_size=12, color=TEXT,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP)
        x += node_w + gap
        if idx < len(nodes) - 1:
            arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y + 0.35), Inches(arrow_w), Inches(0.26))
            arr.fill.solid()
            arr.fill.fore_color.rgb = label_color
            arr.line.fill.background()
            arr.shadow.inherit = False
            x += arrow_w + gap

# ==============================================================================
# SLIDE 1 — TITLE SLIDE
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_slide_bg(s1, NAVY)
# Decorative geometric accents
add_rect(s1, 0, 0, 0.26, 7.5, CORAL)
add_rect(s1, 10.1, 0, 3.233, 7.5, RGBColor(0x14, 0x35, 0x5C))
add_rect(s1, 0.95, 1.32, 2.35, 0.36, CORAL, rounded=True)
add_textbox(s1, 0.95, 1.32, 2.35, 0.36,
            "TEAM 2  |  TOPIC P2", font_size=12, color=WHITE, bold=True,
            align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

add_textbox(s1, 0.95, 1.92, 8.85, 1.85,
            "Satellite Backhaul for Rural Mobile Coverage in Karakalpakstan",
            font_size=36, color=WHITE, bold=True, line_spacing=1.12)
add_textbox(s1, 0.95, 3.68, 8.6, 0.72,
            "GEO HTS (Ka-band) vs. LEO (Ku-band): Link Budget, Capacity per Site, Latency, Rain/Dust Resilience & 3-Year TCO",
            font_size=16, color=RGBColor(0xBF, 0xDB, 0xFE), line_spacing=1.25)

add_rect(s1, 0.95, 4.72, 8.3, 0.03, RGBColor(0x47, 0x6B, 0x94))
add_textbox(s1, 0.95, 4.95, 8.6, 0.36,
            "Turin Polytechnic University in Tashkent (TTPU)  •  ACCE Department",
            font_size=12.5, color=WHITE, bold=True)
add_textbox(s1, 0.95, 5.32, 8.6, 0.34,
            "Satellite Communication  •  MSc Telecommunications Engineering 2026/27",
            font_size=13, color=RGBColor(0xCB, 0xD5, 0xE1))
add_textbox(s1, 0.95, 5.72, 8.6, 0.34,
            "Instructor: Dr. Shahbozbek Abdunabiev  •  Final Seminar (15 min + 5 min Q&A)",
            font_size=12, color=RGBColor(0x94, 0xA3, 0xB8))

# Right panel: Team card
add_rect(s1, 10.45, 1.85, 2.52, 3.95, RGBColor(0x0F, 0x2A, 0x4A),
         border_color=RGBColor(0x47, 0x6B, 0x94), border_pt=1.0, rounded=True)
add_textbox(s1, 10.65, 2.08, 2.15, 0.34,
            "TEAM 2 MEMBERS", font_size=12, color=RGBColor(0xF5,0xA6,0xA0), bold=True)
add_textbox(s1, 10.65, 2.52, 2.15, 1.25,
            "Behruz Boboqulov\n\nBobirjon Karimov\n\nSobirjon Ortikov",
            font_size=12.5, color=WHITE, bold=True, line_spacing=1.18)
add_rect(s1, 10.65, 4.02, 2.12, 0.02, RGBColor(0x47, 0x6B, 0x94))
add_textbox(s1, 10.65, 4.18, 2.15, 0.95,
            "Reference Site:\nMuynak, Karakalpakstan\n43.77°N, 59.03°E (41 m)\n\nDecember 23, 2026",
            font_size=12, color=RGBColor(0xCB, 0xD5, 0xE1), line_spacing=1.22)

add_notes(s1, (
    "TIMING: 0:00–0:30 (Behruz opens).\n"
    "Welcome Dr. Abdunabiev and colleagues. We are Team 2 presenting Topic P2: "
    "designing and comparing satellite backhaul options for rural mobile sites in Karakalpakstan, "
    "using Muynak as our representative remote site."
))

# ==============================================================================
# SLIDES 2-14
# ==============================================================================
def new(num, tag, title, who):
    s = prs.slides.add_slide(BLANK)
    add_header_footer(s, num, tag, title, who)
    return s

def lb(scen, link):
    return df_lb[(df_lb["Scenario"] == scen) & (df_lb["Link"] == link)].iloc[0]

S_CLR, S_999, S_STM, S_9999 = ("Clear sky", "ITU-Rpy p=0.1% + dust",
                               "Storm (R=12 mm/h + dust)", "ITU-Rpy p=0.01% + dust")

# 2 -----------------------------------------------------------------------------
s = new(2, "Overview", "Roadmap and speakers", "Behruz • 0.5 min")
for i, (n, t, desc, clr, ref) in enumerate([
    ("01", "Problem and design", "Karakalpakstan, requirements, GEO and LEO options", STEEL, "Slides 3–4"),
    ("02", "Orbit and delay", "Range, Doppler shift, round-trip delay", STEEL, "Slides 5–6"),
    ("03", "Weather and link budget", "Rain, dust, Es/N0 and margins", CORAL, "Slides 7–9"),
    ("04", "Capacity", "Sites per beam in each weather case", CORAL, "Slide 10"),
    ("05", "Cost and decision", "Terminals, 3-year cost, recommendation", GREEN, "Slides 11–14")]):
    x = 0.5 + i * 2.51
    add_rect(s, x, 1.35, 2.30, 3.2, WHITE, border_color=BORDER)
    add_textbox(s, x + 0.14, 1.5, 1.0, 0.5, n, font_size=28, color=clr, bold=True)
    add_textbox(s, x + 0.14, 2.1, 2.05, 0.65, t, font_size=16, color=NAVY, bold=True)
    add_textbox(s, x + 0.14, 2.85, 2.05, 1.0, desc, font_size=14)
    add_textbox(s, x + 0.14, 4.02, 2.05, 0.35, ref, font_size=13, color=clr, bold=True)
for i, (n, role, clr) in enumerate([
    ("Behruz Boboqulov", "Problem, design, terminals\nSlides 1–4 and 11", STEEL),
    ("Bobirjon Karimov", "Orbit, delay, weather, link budget\nSlides 5–9", CORAL),
    ("Sobirjon Ortikov", "Capacity, cost, recommendation\nSlides 10 and 12–14", GREEN)]):
    x = 0.5 + i * 4.18
    add_rect(s, x, 4.95, 3.97, 1.7, ZEBRA, rounded=True)
    add_textbox(s, x + 0.2, 5.08, 3.6, 0.4, n, font_size=17, color=clr, bold=True)
    add_textbox(s, x + 0.2, 5.55, 3.6, 0.9, role, font_size=14)
add_notes(s, "0:30–1:00 (Behruz). We answer every question in the P2 brief: GEO or LEO, capacity per site, delay, terminal cost, rain and dust.")

# 3 -----------------------------------------------------------------------------
s = new(3, "Problem", "Why satellite backhaul in Karakalpakstan?", "Behruz • 1.2 min")
for i, (a, b, c, clr) in enumerate([
    ("MUYNAK DENSITY", "0.95 / km²", "36,000 people", CORAL), ("KUNGRAD DENSITY", "2.15 / km²", "159,800 people", STEEL),
    ("ARALKUM SEABED", "5.5M ha", "Source of salt and dust", AMBER), ("TARGET PER SITE", "10 / 3 Mbps", "Net downlink / uplink", GREEN)]):
    add_kpi_card(s, 0.5 + i * 3.14, 1.25, 2.92, 1.12, a, b, c, clr)
add_card(s, 0.5, 2.68, 6.02, 1.98, "Reference site: Muynak", items=[
    ("Position: ", "43.77°N, 59.03°E, about 200 km from Nukus by road"),
    ("Availability: ", "99.9% target, 99.99% stress check"),
    ("Traffic: ", "about 1.05 TB per site per month")], accent_color=STEEL, body_size=16)
add_card(s, 6.81, 2.68, 6.02, 1.98, "Harsh environment", items=[
    ("Climate: ", "from −20°C to more than +45°C"),
    ("Salt and dust: ", "crust on dishes and flat panels"),
    ("Power: ", "weak grids or solar with batteries")], accent_color=AMBER, body_size=16)
add_card(s, 0.5, 4.95, 12.33, 1.92, "Regulation in Uzbekistan", items=[
    ("October 2025: ", "decree PP-313 gives satellite operators five-year tax benefits from January 2026"),
    ("September 2026: ", "memorandum with Eutelsat OneWeb; local partner UZSAT, activation expected soon"),
    ("Risk: ", "we found no confirmation that a commercial LEO service was active")], accent_color=CORAL, body_size=16)
add_notes(s, "1:00–2:12 (Behruz). Muynak has less than one person per square kilometre, so fibre serves very few users. GEO capacity for mobile backhaul is already contracted by UZ-SAT from SES. LEO is supported by a decree and a memorandum, but service timing is still a risk.")

# 4 -----------------------------------------------------------------------------
s = new(4, "Architecture", "Two ways to connect the village tower", "Behruz • 1.3 min")
add_rect(s, 0.40, 1.2, 12.53, 2.72, WHITE, border_color=BORDER)
add_diagram_row(s, 1.40, "GEO HTS\nKa-band", STEEL, [("Rural 4G site", "LTE + IPsec\n25% overhead"), ("1.2 m dish", "10 W\nEl 39.5°"), ("GEO satellite", "35,786 km\n20 / 30 GHz"), ("Ka gateway", "ACM and\npriority"), ("Mobile core", "Tashkent")], [ZEBRA, LIGHT_BLUE, LIGHT_BLUE, ZEBRA, ZEBRA])
add_diagram_row(s, 2.68, "LEO\nKu-band", CORAL, [("Rural 4G site", "LTE + IPsec\n25% overhead"), ("0.6 m array", "4 W, tracking\nEl ≥ 25°"), ("LEO satellite", "463 km\n12 / 14 GHz"), ("LEO gateway", "Handover\nand routing"), ("Mobile core", "Tashkent")], [ZEBRA, LIGHT_RED, LIGHT_RED, ZEBRA, ZEBRA])
add_card(s, 0.5, 4.2, 6.02, 2.65, "GEO HTS model (60°E)", items=[
    "52 dBW satellite EIRP, 30 / 10 Msps carriers", "Fixed pointing and almost no Doppler",
    "Long delay and strong fading at 30 GHz", "Real satellites nearby: Al Yah 1, KazSat-3, Intelsat 39"], accent_color=STEEL, body_size=16)
add_card(s, 6.81, 4.2, 6.02, 2.65, "LEO model (Starlink class)", items=[
    "35 dBW satellite EIRP, 100 / 20 Msps carriers", "Low delay and mild fading",
    "Needs tracking and frequent handover", "Gateway must be within about 1,630 km for one hop"], accent_color=CORAL, body_size=16)
add_notes(s, "2:12–3:30 (Behruz). Both options use the same path. The satellite values are design assumptions. For a single LEO hop, the gateway must be inside the same coverage area. OneWeb has a station near Almaty, about 1,440 km from Muynak. Otherwise the traffic uses inter-satellite links. OneWeb at 1,200 km is included for geometry and delay.")

# 5 -----------------------------------------------------------------------------
s = new(5, "Geometry", "At 25° elevation, LEO is 39 times closer than GEO", "Bobirjon • 1.0 min")
g_rows = [[r["System"].replace("=", " ").replace("hist.", "former"), fmt_num(r["Alt_km"], 0), fmt_num(r["Range_km"], 1), fmt_num(r["RTT_phys_ms"], 1), fmt_num(r["Max_Doppler_12GHz_kHz"], 1)] for _, r in df_geom.iterrows()]
add_styled_table(s, 0.5, 1.25, 12.33, 3.35, ["System and elevation", "Altitude [km]", "Range [km]", "Propagation RTT [ms]", "Doppler at 12 GHz [kHz]"], g_rows, [4.3, 1.8, 1.9, 2.2, 2.3], header_font=14, body_font=14, highlight_rows={0: LIGHT_BLUE, 2: LIGHT_RED})
add_card(s, 0.5, 4.9, 3.92, 1.95, "Less path loss", body_text="At 25° elevation, the shorter LEO path saves more than 31 dB. A 0.6 m panel is enough.", accent_color=STEEL, body_size=16)
add_card(s, 4.7, 4.9, 3.92, 1.95, "More Doppler", body_text="A lower orbit moves faster: 258 kHz at 463 km, compared with 253 kHz at 550 km.", accent_color=CORAL, body_size=16)
add_card(s, 8.91, 4.9, 3.92, 1.95, "OneWeb at 1,200 km", body_text="Wider coverage and less Doppler, but a longer path of 2,205 km at 25°.", accent_color=GREEN, body_size=16)
add_notes(s, "3:30–4:30 (Bobirjon). GEO elevation is 39.5 degrees, almost due south. We use 25 degrees for all LEO systems so the comparison is fair. OneWeb was designed for 55 degrees minimum. At that angle its range is 1,412 km and its propagation round trip is 18.8 ms. At 14 GHz the Doppler is about 301 kHz.")

# 6 -----------------------------------------------------------------------------
s = new(6, "Latency", "LEO meets the voice delay target, GEO does not", "Bobirjon • 1.0 min")
add_picture_fit(s, "fig5_latency_breakdown.png", 0.5, 1.25, 7.55, 3.55)
add_card(s, 8.35, 1.25, 4.48, 3.55, "What it means", items=[
    ("Voice: ", "ITU-T G.114 prefers 150 ms or less one way"),
    ("GEO: ", "302 ms one way, noticeable in calls"),
    ("LEO: ", "20 to 34 ms one way"),
    ("Downloads: ", "GEO needs TCP acceleration")], accent_color=GREEN, body_size=16)
l_rows = [[r["System"].replace("=", " "), fmt_num(r["Propagation_RTT_ms"], 1), fmt_num(r["Modem_FEC_Proc_ms"] + r["Gateway_Core_ms"] + r["Queue_Handover_ms"], 0), fmt_num(r["Total_E2E_RTT_ms"], 1), fmt_num(r["One_Way_ms"], 1)] for _, r in df_lat.iterrows()]
add_styled_table(s, 0.5, 5.0, 12.33, 1.95, ["System", "Propagation RTT [ms]", "Processing (assumed) [ms]", "Total RTT [ms]", "One way [ms]"], l_rows, [4.2, 2.2, 2.5, 1.8, 1.7], highlight_rows={0: LIGHT_AMB, 2: LIGHT_GRN})
add_notes(s, "4:30–5:30 (Bobirjon). The propagation time is calculated from distance. The modem, gateway and queue times are our assumptions. GEO is twice the 150 ms target but below the 400 ms limit. The 463 km LEO round trip is about 13 times lower than GEO.")

# 7 -----------------------------------------------------------------------------
s = new(7, "Propagation", "Rain is mild here, but extreme dust can cut the link", "Bobirjon • 1.3 min")
add_textbox(s, 0.5, 1.12, 6.0, 0.36, "Loss at Muynak, ITU-R models", font_size=15, color=NAVY, bold=True)
i_rows = [[r["Link"].replace("GEO HTS", "GEO"), fmt_num(r["f_GHz"], 0, " GHz"), fmt_num(r["A_tot_99.9pct_dB"], 1, " dB"), fmt_num(r["A_tot_99.99pct_dB"], 1, " dB")] for _, r in df_itur.iterrows()]
add_styled_table(s, 0.5, 1.55, 6.02, 2.45, ["Link", "Frequency", "99.9%", "99.99%"], i_rows, [1.9, 1.4, 1.3, 1.4], header_font=14, body_font=14, highlight_rows={1: LIGHT_AMB})
add_textbox(s, 6.81, 1.12, 6.0, 0.36, "Dust loss per link, published study", font_size=15, color=NAVY, bold=True)
d_rows = [[r["Storm_Class"], fmt_num(r["Visibility_km"], 2, " km"), fmt_num(r["Atten_14.4GHz_DL_dB"], 1, " dB"), fmt_num(r["Atten_22GHz_UL_dB"], 1, " dB")] for _, r in df_dust.iterrows()]
add_styled_table(s, 6.81, 1.55, 6.02, 2.45, ["Storm", "Visibility", "14.4 GHz", "22 GHz"], d_rows, [1.6, 1.5, 1.4, 1.4], header_font=14, body_font=14, highlight_rows={2: LIGHT_RED})
add_card(s, 0.5, 4.3, 3.92, 2.4, "Dry climate", body_text="Rain rate exceeded 0.01% of the year is 11.9 mm/h. Even so, the 30 GHz uplink loses 14.6 dB at 99.99%.", accent_color=STEEL, body_size=16)
add_card(s, 4.7, 4.3, 3.92, 2.4, "Dust", body_text="Our model uses light dust of about 1 km visibility. Below 0.1 km, both systems can fail for a short time.", accent_color=AMBER, body_size=16)
add_card(s, 8.91, 4.3, 3.92, 2.4, "Wet salt film", body_text="We add 0.5 dB on the GEO dish and 0.3 dB on the LEO panel. Regular cleaning is needed.", accent_color=CORAL, body_size=16)
add_textbox(s, 0.5, 6.78, 12.33, 0.3, "Sources: ITU-Rpy 0.4.0 (P.618-13, P.837-7, P.838-3); Electronics 2025, 14(22), 4377", font_size=11, color=MUTED)
add_notes(s, "5:30–6:50 (Bobirjon). The climate is dry, but 30 GHz is sensitive. The dust study measured ground links at 14.4 and 22 GHz. Loss also raises the sky noise on the downlink, which lowers G/T. The uplink G/T stays almost constant because the satellite already sees the warm Earth.")

# 8 -----------------------------------------------------------------------------
s = new(8, "Link budget", "The GEO 30 GHz uplink is the weak point", "Bobirjon • 1.5 min")
k_rows = []
for link in ["GEO HTS Ka DL", "GEO HTS Ka UL", "LEO Ku DL", "LEO Ku UL"]:
    k_rows.append([link.replace("GEO HTS", "GEO")] + [f"{lb(sc, link)['Es/N0_eff_dB']:.1f} dB, {lb(sc, link)['MODCOD']}".replace("-", "−") for sc in (S_CLR, S_999, S_STM, S_9999)])
add_styled_table(s, 0.5, 1.25, 12.33, 2.3, ["Es/N0 and DVB-S2 mode", "Clear sky", "99.9% + dust", "Storm", "99.99% + dust"], k_rows, [2.5, 2.4, 2.4, 2.4, 2.4], header_font=14, body_font=14, highlight_rows={1: LIGHT_RED})
add_picture_fit(s, "fig4_link_budget_summary.png", 0.5, 3.8, 6.4, 3.15)
add_card(s, 7.2, 3.8, 5.63, 3.15, "Findings", items=[
    ("99.9%: ", "all four links close"),
    ("Storm: ", "GEO uplink drops to QPSK 2/3, 13.2 Mbps"),
    ("99.99%: ", "GEO uplink keeps only 4.9 Mbps"),
    ("LEO: ", "stays at 16APSK or better"),
    ("Limit: ", "interference is not included")], accent_color=CORAL, body_size=16)
add_notes(s, "6:50–8:20 (Bobirjon). C/N0 = EIRP minus losses plus G/T plus 228.6. Example, GEO downlink in clear sky: 52 minus 210.0 minus 0.5 minus 1.2 plus 23.9 plus 228.6 gives 92.8 dBHz. Subtract 74.8 for 30 Msps and 1 dB modem loss: 17.0 dB. The storm case means 12 mm/h rain, dust and wet film. Satellite EIRP and G/T are assumptions. All inputs are in Table 6 of the report.")

# 9 -----------------------------------------------------------------------------
s = new(9, "Sensitivity", "Signal quality against elevation and rain", "Bobirjon • 1.2 min")
add_picture_fit(s, "fig1_esno_vs_elevation_leo_geo.png", 0.5, 1.25, 6.02, 3.75)
add_picture_fit(s, "fig2_esno_vs_rain_rate.png", 6.81, 1.25, 6.02, 3.75)
add_card(s, 0.5, 5.25, 6.02, 1.6, "Elevation", body_text="LEO improves as the satellite rises. Below 25°, the path, the weather loss and the scan loss all grow quickly.", accent_color=CORAL, body_size=16)
add_card(s, 6.81, 5.25, 6.02, 1.6, "Rain", body_text="The GEO uplink fails first. The LEO links still work at 40 mm/h, although at a lower data rate.", accent_color=STEEL, body_size=16)
add_notes(s, "8:20–9:30 (Bobirjon). Left: this is why we set 25 degrees as the minimum elevation. Right: outage begins below QPSK 1/4 at −2.35 dB.")

# 10 ----------------------------------------------------------------------------
s = new(10, "Capacity", "One LEO beam serves far more sites in bad weather", "Sobirjon • 1.3 min")
m_rows = [[r["Scenario"], f"{r['GEO_DL_net_Mbps']} / {r['GEO_UL_net_Mbps']}", fmt_num(r["GEO_Max_Sites"], 0), f"{r['LEO_DL_net_Mbps']} / {r['LEO_UL_net_Mbps']}", fmt_num(r["LEO_Max_Sites"], 0)] for _, r in df_scen.iterrows()]
add_styled_table(s, 0.5, 1.25, 12.33, 2.45, ["Weather case", "GEO beam DL / UL [Mbps]", "GEO sites", "LEO beam DL / UL [Mbps]", "LEO sites"], m_rows, [3.4, 3.0, 1.5, 3.0, 1.5], header_font=14, body_font=14, highlight_rows={1: LIGHT_GRN})
add_picture_fit(s, "fig3_acm_capacity_and_doppler.png", 0.5, 3.95, 5.6, 3.0, half="left")
add_card(s, 6.4, 3.95, 6.43, 3.0, "How we count sites", items=[
    ("Need: ", "each site takes 10 Mbps down and 3 Mbps up"),
    ("Overhead: ", "25% for GTP, IPsec and framing"),
    ("Example: ", "GEO at 99.9% gives 14.9 / 3 = 4 sites"),
    ("Bottleneck: ", "the uplink, in every bad-weather case")], accent_color=GREEN, body_size=16)
add_notes(s, "9:30–10:50 (Sobirjon). The number of sites is the smaller of downlink divided by 10 and uplink divided by 3, rounded down. GEO falls from 9 to 4, 3 and 1. LEO falls from 20 to 18 and 16. One site uses about 1.05 TB per month at 25 percent average use.")

# 11 ----------------------------------------------------------------------------
s = new(11, "Terminals", "LEO panels are lighter but can use more power", "Behruz • 1.1 min")
add_styled_table(s, 0.5, 1.25, 12.33, 2.95, ["Terminal", "Band", "Mass", "Power, average / peak", "Protection", "Price"], [
    ["Starlink Performance (Gen 3)", "LEO Ku", "5.2 kg", "75–100 W", "IP68/IP69K, −40 to +60°C", "About USD 1,999"],
    ["Hughes HL1120W (OneWeb)", "LEO Ku", "24.0 kg", "150 / 300 W", "Outdoor, −40 to +55°C", "On request"],
    ["Intellian OW11FL (OneWeb)", "LEO Ku", "20.5 kg", "250 / 380 W", "IP66, −40 to +55°C", "On request"],
    ["Global Skyware 1.2 m", "GEO Ka", "50.3 kg", "About 65 W (assumed)", "−50 to +80°C, salt fog 720 h", "On request"]],
    [3.0, 1.0, 1.0, 2.1, 2.9, 1.7], highlight_rows={0: LIGHT_RED, 3: LIGHT_BLUE})
add_card(s, 0.5, 4.55, 3.92, 2.25, "Installation", body_text="The Starlink panel weighs 5 kg and aligns itself. The GEO dish weighs 50 kg and needs precise pointing.", accent_color=STEEL, body_size=16)
add_card(s, 4.7, 4.55, 3.92, 2.25, "Off-grid power", body_text="A 90 W LEO panel uses about 38% more energy than a 65 W GEO terminal, so it needs more solar and battery.", accent_color=AMBER, body_size=16)
add_card(s, 8.91, 4.55, 3.92, 2.25, "Grid power", body_text="At USD 0.0912 per kWh, electricity costs only USD 52 (GEO) or 72 (LEO) per year.", accent_color=GREEN, body_size=16)
add_notes(s, "10:50–11:55 (Behruz). The tariff is 1,100 UZS per kWh from Resolution 243, converted at 12,058.04 UZS per dollar on 23 December 2026. The 65 W for the GEO terminal is our assumption.")

# 12 ----------------------------------------------------------------------------
s = new(12, "Cost", "Similar cost per site, but LEO has spare capacity", "Sobirjon • 1.3 min")
add_picture_fit(s, "fig6_capacity_and_tco.png", 0.5, 1.25, 5.0, 3.6, half="right")
c_rows = [[n, fmt_num(r["Total_CapEx_USD"], 0), fmt_num(r["Total_OpEx_yr"], 0), fmt_num(r["TCO_3yr_per_site_USD"], 0)] for n, (_, r) in zip(["GEO HTS, 1.2 m", "LEO, Starlink"], df_tco.iterrows())]
add_styled_table(s, 5.8, 1.25, 7.03, 1.5, ["USD per site", "Start cost", "Cost per year", "3-year total"], c_rows, [2.4, 1.5, 1.6, 1.6], header_font=14, body_font=14, highlight_rows={1: LIGHT_GRN})
add_card(s, 5.8, 3.0, 7.03, 1.85, "Cost per Mbps depends on use", items=[
    ("At the required 10 Mbps: ", "about USD 64 per Mbps per month for both"),
    ("At 10 sites per beam, 99.9%: ", "about USD 23 for LEO and 114 for GEO")], accent_color=GREEN, body_size=16)
add_card(s, 0.5, 5.1, 12.33, 1.8, "These are estimates, not offers", items=[
    ("GEO: ", "assumed USD 3,500 hardware, 1,800 installation and 450 per month"),
    ("LEO: ", "US price for hardware and the 2 TB plan (530 per month), which does not guarantee 27.8 Mbps")], accent_color=AMBER, body_size=16)
add_notes(s, "11:55–13:15 (Sobirjon). The 3-year totals are almost the same: 22,856 and 23,295 dollars. At exactly 10 megabits per second, the cost per megabit is also the same. LEO becomes about 5 times cheaper per megabit only if its extra capacity is used. We say this is an estimate because no local Starlink price exists and the plan has no guaranteed rate.")

# 13 ----------------------------------------------------------------------------
s = new(13, "Decision", "Recommendation: use LEO and GEO together", "Sobirjon • 1.2 min")
add_styled_table(s, 0.5, 1.25, 12.33, 1.95, ["Site type", "Backhaul", "Reason"], [
    ["Main 4G and VoLTE sites", "LEO Ku-band", "Low delay and more capacity in bad weather"],
    ["Low-traffic 2G and telemetry", "GEO HTS", "Lower power, simple pointing, GEO already in use here"],
    ["Critical sites", "LEO with GEO backup", "Service continues if one system fails"]], [3.6, 3.0, 5.7], header_font=14, body_font=14, highlight_rows={0: LIGHT_GRN})
add_card(s, 0.5, 3.5, 6.02, 3.35, "Risks and responses", items=[
    ("Licensing and timing: ", "start with GEO, test LEO in parallel"),
    ("LEO gateway: ", "confirm location and traffic route first"),
    ("Salt and corrosion: ", "salt-fog tested hardware, cleaning visits"),
    ("Extreme dust: ", "accept short outages, protect emergency calls"),
    ("GEO uplink fade: ", "16–25 W amplifier or 1.8 m dish")], accent_color=AMBER, body_size=16)
add_card(s, 6.81, 3.5, 6.02, 3.35, "Rollout plan", items=[
    ("Months 0–3: ", "pilot in Muynak with one GEO and one LEO site"),
    ("Months 3–9: ", "extend to 10 settlements"),
    ("Months 9–18: ", "automatic failover and planned maintenance"),
    ("Success: ", "99.9% uptime, delay below 80 ms on LEO, 10 / 3 Mbps per site")], accent_color=GREEN, body_size=16)
add_notes(s, "13:15–14:25 (Sobirjon). We do not choose only one system. LEO is better for busy 4G sites. GEO is already available through existing contracts and works well as backup. The pilot measures signal quality and dust before we expand.")

# 14 ----------------------------------------------------------------------------
s = new(14, "Closing", "Contributions, sources and questions", "All • 0.8 min")
add_styled_table(s, 0.5, 1.25, 12.33, 1.95, ["Member", "Contribution", "Slides"], [
    ["Behruz Boboqulov", "Context, regulation, architecture, terminals, electricity tariff", "1–4, 11"],
    ["Bobirjon Karimov", "Geometry, Doppler, latency, rain and dust, Python link budget, GitHub", "5–9"],
    ["Sobirjon Ortikov", "Capacity, 3-year cost, recommendation, final check", "10, 12–14"]], [2.8, 7.6, 1.9], header_font=14, body_font=14)
add_card(s, 0.5, 3.45, 6.02, 1.95, "Main sources", items=[
    "ITU-R P.618-13, P.676-12, P.837-7, P.838-3, P.840-8", "ETSI EN 302 307-1 and ITU-T G.114", "Full list of 18 sources in the report"], accent_color=STEEL, body_size=16)
repo_line = GITHUB_URL if GITHUB_URL.strip() else "[PASTE GITHUB LINK HERE]"
add_card(s, 6.81, 3.45, 6.02, 1.95, "Code on GitHub", items=[repo_line, "Collaborator: @shahb0z", "All tables and figures come from p2_link_budget.py"], accent_color=CORAL, body_size=16)
add_rect(s, 0.5, 5.7, 12.33, 1.15, NAVY)
add_textbox(s, 0.9, 5.7, 8.0, 1.15, "Thank you. Questions?", font_size=32, color=WHITE, bold=True, valign=MSO_ANCHOR.MIDDLE)
add_notes(s, "14:25–15:00 (all). Behruz: context, regulation, terminals. Bobirjon: link budget, noise temperature, rain and dust. Sobirjon: site counting, cost assumptions, why the uplink limits GEO.")

prs.save(OUTPUT_PPTX)
print(f"Saved {OUTPUT_PPTX} ({len(prs.slides)} slides)")
