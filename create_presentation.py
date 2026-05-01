from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Color Palette ──────────────────────────────────────────────────────────────
DARK_BG      = RGBColor(0x0D, 0x1B, 0x2A)   # deep navy
ACCENT       = RGBColor(0x00, 0xB4, 0xD8)   # vivid cyan
ACCENT2      = RGBColor(0x90, 0xE0, 0xEF)   # light cyan
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY   = RGBColor(0xE0, 0xE0, 0xE0)
DARK_CARD    = RGBColor(0x1B, 0x2E, 0x42)   # card background
HIGHLIGHT    = RGBColor(0xFF, 0xB7, 0x03)   # amber highlight

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H

blank_layout = prs.slide_layouts[6]   # completely blank

# ── Helper utilities ───────────────────────────────────────────────────────────

def add_rect(slide, l, t, w, h, fill_rgb, alpha=None):
    shape = slide.shapes.add_shape(1, l, t, w, h)   # MSO_SHAPE_TYPE.RECTANGLE = 1
    shape.line.fill.background()
    shape.line.width = 0
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = fill_rgb
    return shape

def add_text_box(slide, text, l, t, w, h,
                 font_size=18, bold=False, color=WHITE,
                 align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(l, t, w, h)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox

def add_accent_line(slide, l, t, w, h=Inches(0.04)):
    add_rect(slide, l, t, w, h, ACCENT)

def slide_bg(slide):
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, DARK_BG)

def add_footer(slide, text="Confidential  •  2026"):
    add_text_box(slide, text,
                 Inches(0.3), Inches(7.1), Inches(12.7), Inches(0.35),
                 font_size=9, color=RGBColor(0x88, 0x99, 0xAA),
                 align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 – COVER
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)

# Diagonal accent strip (top-right)
strip = slide.shapes.add_shape(1, Inches(8.5), 0, Inches(4.83), SLIDE_H)
strip.fill.solid()
strip.fill.fore_color.rgb = DARK_CARD
strip.line.fill.background()

# Cyan vertical bar
add_rect(slide, Inches(8.45), 0, Inches(0.08), SLIDE_H, ACCENT)

# Decorative dots grid (top-left)
for row in range(4):
    for col in range(6):
        dot = slide.shapes.add_shape(9,   # oval
            Inches(0.4 + col * 0.35),
            Inches(0.3 + row * 0.35),
            Inches(0.08), Inches(0.08))
        dot.fill.solid()
        dot.fill.fore_color.rgb = ACCENT2
        dot.line.fill.background()

# Company / event tag
add_text_box(slide, "BLACKBOX  AI  •  2026",
             Inches(0.5), Inches(1.8), Inches(7.5), Inches(0.5),
             font_size=11, color=ACCENT, bold=True, align=PP_ALIGN.LEFT)

# Main title
add_text_box(slide, "Transforming Business\nWith Intelligent Solutions",
             Inches(0.5), Inches(2.3), Inches(7.6), Inches(2.0),
             font_size=44, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

# Subtitle
add_text_box(slide, "A comprehensive overview of our strategy,\nproducts, and roadmap for 2026.",
             Inches(0.5), Inches(4.4), Inches(7.5), Inches(0.9),
             font_size=16, color=LIGHT_GRAY, align=PP_ALIGN.LEFT)

# Accent line under title
add_accent_line(slide, Inches(0.5), Inches(4.35), Inches(3.5))

# Right panel content
add_text_box(slide, "Presented by",
             Inches(8.8), Inches(2.2), Inches(4.0), Inches(0.4),
             font_size=11, color=ACCENT2, align=PP_ALIGN.LEFT)
add_text_box(slide, "Your Name\nCEO & Co-Founder",
             Inches(8.8), Inches(2.6), Inches(4.0), Inches(0.9),
             font_size=18, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_accent_line(slide, Inches(8.8), Inches(3.55), Inches(2.0))
add_text_box(slide, "May 2026",
             Inches(8.8), Inches(3.7), Inches(4.0), Inches(0.4),
             font_size=13, color=LIGHT_GRAY, align=PP_ALIGN.LEFT)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 – AGENDA
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)

# Top accent bar
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "AGENDA", Inches(0.6), Inches(0.25), Inches(4), Inches(0.5),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "What We'll Cover Today",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

items = [
    ("01", "Company Overview",      "Who we are and what we stand for"),
    ("02", "Market Opportunity",    "The problem we solve and market size"),
    ("03", "Our Solution",          "Product features and differentiators"),
    ("04", "Traction & Metrics",    "Key performance indicators and growth"),
    ("05", "Roadmap",               "Where we're headed in 2026 and beyond"),
    ("06", "Call to Action",        "Next steps and how to get involved"),
]

cols = 2
rows = 3
card_w = Inches(5.8)
card_h = Inches(1.5)
start_x = [Inches(0.5), Inches(6.9)]
start_y = Inches(1.8)
gap_y = Inches(1.65)

for i, (num, title, desc) in enumerate(items):
    col = i % cols
    row = i // cols
    x = start_x[col]
    y = start_y + row * gap_y

    # Card background
    add_rect(slide, x, y, card_w, card_h, DARK_CARD)
    # Left accent
    add_rect(slide, x, y, Inches(0.06), card_h, ACCENT)
    # Number
    add_text_box(slide, num, x + Inches(0.15), y + Inches(0.15),
                 Inches(0.7), Inches(0.55),
                 font_size=28, bold=True, color=ACCENT)
    # Title
    add_text_box(slide, title, x + Inches(0.9), y + Inches(0.15),
                 Inches(4.7), Inches(0.5),
                 font_size=16, bold=True, color=WHITE)
    # Description
    add_text_box(slide, desc, x + Inches(0.9), y + Inches(0.7),
                 Inches(4.7), Inches(0.6),
                 font_size=12, color=LIGHT_GRAY)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 – COMPANY OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "01  /  COMPANY OVERVIEW",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "Who We Are",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

# Mission box
add_rect(slide, Inches(0.5), Inches(1.75), Inches(12.3), Inches(1.1), DARK_CARD)
add_rect(slide, Inches(0.5), Inches(1.75), Inches(0.06), Inches(1.1), HIGHLIGHT)
add_text_box(slide, "Our Mission",
             Inches(0.7), Inches(1.82), Inches(3), Inches(0.4),
             font_size=11, bold=True, color=HIGHLIGHT)
add_text_box(slide,
             "To empower organizations with AI-driven tools that accelerate decision-making, "
             "reduce operational costs, and unlock new revenue streams.",
             Inches(0.7), Inches(2.15), Inches(11.9), Inches(0.55),
             font_size=14, color=WHITE)

# Stats row
stats = [
    ("Founded", "2021"),
    ("Team Size", "120+"),
    ("Clients", "350+"),
    ("Countries", "28"),
]
stat_w = Inches(2.8)
stat_gap = Inches(0.4)
stat_y = Inches(3.1)
for i, (label, value) in enumerate(stats):
    x = Inches(0.5) + i * (stat_w + stat_gap)
    add_rect(slide, x, stat_y, stat_w, Inches(1.6), DARK_CARD)
    add_rect(slide, x, stat_y, stat_w, Inches(0.06), ACCENT)
    add_text_box(slide, value, x, stat_y + Inches(0.15),
                 stat_w, Inches(0.8),
                 font_size=40, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
    add_text_box(slide, label, x, stat_y + Inches(0.95),
                 stat_w, Inches(0.5),
                 font_size=13, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# Values
values = [
    ("🔬", "Innovation",   "We push boundaries every day."),
    ("🤝", "Partnership",  "Client success is our success."),
    ("🔒", "Trust",        "Security and transparency first."),
    ("⚡", "Speed",        "Rapid iteration, real results."),
]
val_y = Inches(5.0)
val_w = Inches(2.9)
for i, (icon, title, desc) in enumerate(values):
    x = Inches(0.5) + i * (val_w + Inches(0.45))
    add_text_box(slide, icon, x, val_y, val_w, Inches(0.55),
                 font_size=22, align=PP_ALIGN.CENTER)
    add_text_box(slide, title, x, val_y + Inches(0.5), val_w, Inches(0.4),
                 font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, desc, x, val_y + Inches(0.9), val_w, Inches(0.5),
                 font_size=11, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 – MARKET OPPORTUNITY
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "02  /  MARKET OPPORTUNITY",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "The Problem & The Prize",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

# Problem column
add_rect(slide, Inches(0.5), Inches(1.75), Inches(5.8), Inches(5.4), DARK_CARD)
add_rect(slide, Inches(0.5), Inches(1.75), Inches(0.06), Inches(5.4), RGBColor(0xFF,0x4D,0x4D))
add_text_box(slide, "THE PROBLEM",
             Inches(0.7), Inches(1.9), Inches(5.4), Inches(0.45),
             font_size=13, bold=True, color=RGBColor(0xFF,0x4D,0x4D))

problems = [
    "Enterprises waste 30% of budget on manual data processing",
    "Siloed systems prevent real-time decision-making",
    "Talent shortage in AI/ML slows digital transformation",
    "Legacy infrastructure creates security vulnerabilities",
]
for j, prob in enumerate(problems):
    add_text_box(slide, f"✗  {prob}",
                 Inches(0.75), Inches(2.5 + j * 0.9), Inches(5.3), Inches(0.75),
                 font_size=13, color=LIGHT_GRAY)

# Opportunity column
add_rect(slide, Inches(7.0), Inches(1.75), Inches(5.8), Inches(5.4), DARK_CARD)
add_rect(slide, Inches(7.0), Inches(1.75), Inches(0.06), Inches(5.4), ACCENT)
add_text_box(slide, "THE OPPORTUNITY",
             Inches(7.2), Inches(1.9), Inches(5.4), Inches(0.45),
             font_size=13, bold=True, color=ACCENT)

opps = [
    ("$847B", "Global AI market by 2030 (CAGR 37%)"),
    ("68%",   "Enterprises plan to increase AI spend in 2026"),
    ("4.2×",  "ROI delivered by AI-first companies vs peers"),
    ("2.1B",  "Knowledge workers who will use AI tools by 2027"),
]
for j, (val, desc) in enumerate(opps):
    y = Inches(2.5 + j * 1.1)
    add_text_box(slide, val,
                 Inches(7.2), y, Inches(2.0), Inches(0.6),
                 font_size=28, bold=True, color=ACCENT)
    add_text_box(slide, desc,
                 Inches(9.3), y + Inches(0.1), Inches(3.3), Inches(0.55),
                 font_size=12, color=LIGHT_GRAY)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 – OUR SOLUTION
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "03  /  OUR SOLUTION",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "What We Build",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

features = [
    ("AI Analytics Engine",
     "Real-time data ingestion and predictive modeling at enterprise scale. "
     "Processes 10M+ events/sec with sub-100ms latency.",
     ACCENT),
    ("Intelligent Automation",
     "No-code workflow builder powered by LLMs. Automate repetitive tasks "
     "and free your team for high-value work.",
     HIGHLIGHT),
    ("Unified Data Platform",
     "Connect 200+ data sources in minutes. Single source of truth with "
     "role-based access and end-to-end encryption.",
     RGBColor(0x7B,0x2F,0xFF)),
    ("Conversational BI",
     "Ask questions in plain language and get instant charts, reports, "
     "and actionable recommendations.",
     RGBColor(0x00,0xE0,0x96)),
]

feat_w = Inches(5.8)
feat_h = Inches(2.2)
positions = [
    (Inches(0.5),  Inches(1.75)),
    (Inches(7.0),  Inches(1.75)),
    (Inches(0.5),  Inches(4.1)),
    (Inches(7.0),  Inches(4.1)),
]

for (x, y), (title, desc, color) in zip(positions, features):
    add_rect(slide, x, y, feat_w, feat_h, DARK_CARD)
    add_rect(slide, x, y, feat_w, Inches(0.06), color)
    add_text_box(slide, title, x + Inches(0.2), y + Inches(0.15),
                 feat_w - Inches(0.4), Inches(0.5),
                 font_size=16, bold=True, color=WHITE)
    add_text_box(slide, desc, x + Inches(0.2), y + Inches(0.7),
                 feat_w - Inches(0.4), Inches(1.3),
                 font_size=12, color=LIGHT_GRAY)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 – TRACTION & METRICS
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "04  /  TRACTION & METRICS",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "Proof of Progress",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

# Big KPIs
kpis = [
    ("$12.4M",  "ARR",              "+187% YoY", ACCENT),
    ("350+",    "Enterprise Clients","+94% YoY",  HIGHLIGHT),
    ("99.97%",  "Uptime SLA",       "12-mo avg",  RGBColor(0x00,0xE0,0x96)),
    ("4.8/5",   "NPS Score",        "Top decile", RGBColor(0x7B,0x2F,0xFF)),
]
kpi_w = Inches(2.9)
kpi_h = Inches(2.0)
kpi_y = Inches(1.75)
for i, (val, label, sub, color) in enumerate(kpis):
    x = Inches(0.5) + i * (kpi_w + Inches(0.45))
    add_rect(slide, x, kpi_y, kpi_w, kpi_h, DARK_CARD)
    add_rect(slide, x, kpi_y, kpi_w, Inches(0.06), color)
    add_text_box(slide, val, x, kpi_y + Inches(0.15),
                 kpi_w, Inches(0.85),
                 font_size=38, bold=True, color=color, align=PP_ALIGN.CENTER)
    add_text_box(slide, label, x, kpi_y + Inches(1.0),
                 kpi_w, Inches(0.4),
                 font_size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, sub, x, kpi_y + Inches(1.4),
                 kpi_w, Inches(0.4),
                 font_size=11, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# Bar chart (visual representation)
add_text_box(slide, "ARR Growth  ($M)",
             Inches(0.5), Inches(4.0), Inches(6), Inches(0.4),
             font_size=13, bold=True, color=WHITE)

quarters = [("Q1'25","2.1"), ("Q2'25","3.8"), ("Q3'25","6.5"), ("Q4'25","9.2"), ("Q1'26","12.4")]
bar_base_y = Inches(6.8)
bar_max_h  = Inches(2.0)
bar_w      = Inches(0.7)
bar_gap    = Inches(0.55)
max_val    = 12.4
chart_x    = Inches(0.6)

for i, (q, v) in enumerate(quarters):
    val = float(v)
    bh  = bar_max_h * (val / max_val)
    x   = chart_x + i * (bar_w + bar_gap)
    y   = bar_base_y - bh
    # bar
    add_rect(slide, x, y, bar_w, bh, ACCENT)
    # value label
    add_text_box(slide, f"${v}M", x - Inches(0.1), y - Inches(0.4),
                 bar_w + Inches(0.2), Inches(0.35),
                 font_size=10, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
    # quarter label
    add_text_box(slide, q, x - Inches(0.1), bar_base_y + Inches(0.05),
                 bar_w + Inches(0.2), Inches(0.3),
                 font_size=10, color=LIGHT_GRAY, align=PP_ALIGN.CENTER)

# Testimonial
add_rect(slide, Inches(7.0), Inches(4.0), Inches(5.8), Inches(2.9), DARK_CARD)
add_rect(slide, Inches(7.0), Inches(4.0), Inches(0.06), Inches(2.9), HIGHLIGHT)
add_text_box(slide,
             '"Deploying this platform cut our reporting time by 70% and gave us '
             'insights we never had before. It\'s a game-changer."',
             Inches(7.2), Inches(4.15), Inches(5.4), Inches(1.8),
             font_size=13, italic=True, color=WHITE)
add_text_box(slide, "— Sarah Chen, CTO @ GlobalRetail Inc.",
             Inches(7.2), Inches(6.0), Inches(5.4), Inches(0.4),
             font_size=11, bold=True, color=HIGHLIGHT)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 – ROADMAP
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

add_text_box(slide, "05  /  ROADMAP",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "Where We're Headed",
             Inches(0.6), Inches(0.65), Inches(9), Inches(0.8),
             font_size=36, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(1.5), Inches(2.5))

# Timeline line
line_y = Inches(3.5)
add_rect(slide, Inches(0.8), line_y, Inches(11.7), Inches(0.05), ACCENT)

phases = [
    ("Q2 2026",  "Foundation",
     ["Multi-tenant SaaS launch", "SOC 2 Type II certification", "Partner API v2"]),
    ("Q3 2026",  "Expansion",
     ["EU data residency", "Mobile app (iOS/Android)", "Marketplace launch"]),
    ("Q4 2026",  "Scale",
     ["GPT-5 integration", "Vertical AI agents", "Series B fundraise"]),
    ("Q1 2027",  "Global",
     ["APAC expansion", "On-premise edition", "IPO readiness"]),
]

dot_xs = [Inches(1.5), Inches(4.4), Inches(7.3), Inches(10.2)]

for i, (period, phase, items) in enumerate(phases):
    x = dot_xs[i]
    # Dot on timeline
    dot = slide.shapes.add_shape(9, x - Inches(0.12), line_y - Inches(0.12),
                                  Inches(0.24), Inches(0.24))
    dot.fill.solid()
    dot.fill.fore_color.rgb = ACCENT
    dot.line.fill.background()

    # Period label
    add_text_box(slide, period, x - Inches(0.8), line_y - Inches(0.55),
                 Inches(1.6), Inches(0.35),
                 font_size=11, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)

    # Card below
    card_x = x - Inches(1.2)
    card_y = line_y + Inches(0.3)
    card_w2 = Inches(2.6)
    card_h2 = Inches(2.8)
    add_rect(slide, card_x, card_y, card_w2, card_h2, DARK_CARD)
    add_rect(slide, card_x, card_y, card_w2, Inches(0.06), ACCENT)
    add_text_box(slide, phase, card_x + Inches(0.15), card_y + Inches(0.1),
                 card_w2 - Inches(0.3), Inches(0.45),
                 font_size=15, bold=True, color=WHITE)
    for j, item in enumerate(items):
        add_text_box(slide, f"→  {item}",
                     card_x + Inches(0.15), card_y + Inches(0.65 + j * 0.65),
                     card_w2 - Inches(0.3), Inches(0.55),
                     font_size=11, color=LIGHT_GRAY)

add_footer(slide)

# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 – CALL TO ACTION / CLOSING
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(blank_layout)
slide_bg(slide)

# Full-width top accent
add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), ACCENT)

# Right panel
add_rect(slide, Inches(8.5), 0, Inches(4.83), SLIDE_H, DARK_CARD)
add_rect(slide, Inches(8.45), 0, Inches(0.08), SLIDE_H, ACCENT)

# Decorative dots
for row in range(4):
    for col in range(6):
        dot = slide.shapes.add_shape(9,
            Inches(0.4 + col * 0.35),
            Inches(5.5 + row * 0.35),
            Inches(0.08), Inches(0.08))
        dot.fill.solid()
        dot.fill.fore_color.rgb = ACCENT2
        dot.line.fill.background()

add_text_box(slide, "06  /  CALL TO ACTION",
             Inches(0.6), Inches(0.25), Inches(6), Inches(0.4),
             font_size=11, bold=True, color=ACCENT)
add_text_box(slide, "Let's Build the Future\nTogether",
             Inches(0.6), Inches(0.8), Inches(7.5), Inches(1.6),
             font_size=42, bold=True, color=WHITE)
add_accent_line(slide, Inches(0.6), Inches(2.5), Inches(3.0))

add_text_box(slide,
             "We're looking for strategic partners, enterprise clients, and investors "
             "who share our vision of an AI-powered world.",
             Inches(0.6), Inches(2.7), Inches(7.5), Inches(0.9),
             font_size=15, color=LIGHT_GRAY)

next_steps = [
    ("📅", "Schedule a Demo",    "30-min live walkthrough of the platform"),
    ("📄", "Request a Proposal", "Custom pricing and implementation plan"),
    ("🤝", "Explore Partnership","Technology, reseller, or OEM agreements"),
]
for i, (icon, title, desc) in enumerate(next_steps):
    y = Inches(3.8 + i * 1.0)
    add_rect(slide, Inches(0.6), y, Inches(7.5), Inches(0.85), DARK_CARD)
    add_rect(slide, Inches(0.6), y, Inches(0.06), Inches(0.85), ACCENT)
    add_text_box(slide, icon, Inches(0.75), y + Inches(0.1),
                 Inches(0.5), Inches(0.55), font_size=18)
    add_text_box(slide, title, Inches(1.35), y + Inches(0.05),
                 Inches(2.5), Inches(0.4),
                 font_size=14, bold=True, color=WHITE)
    add_text_box(slide, desc, Inches(1.35), y + Inches(0.45),
                 Inches(6.5), Inches(0.35),
                 font_size=11, color=LIGHT_GRAY)

# Right panel contact info
add_text_box(slide, "Get In Touch",
             Inches(8.8), Inches(1.5), Inches(4.2), Inches(0.5),
             font_size=13, bold=True, color=ACCENT)
add_accent_line(slide, Inches(8.8), Inches(2.0), Inches(2.0))

contacts = [
    ("🌐", "www.yourcompany.com"),
    ("✉️", "hello@yourcompany.com"),
    ("📞", "+1 (555) 000-0000"),
    ("📍", "San Francisco, CA  •  New York, NY"),
]
for i, (icon, info) in enumerate(contacts):
    add_text_box(slide, f"{icon}  {info}",
                 Inches(8.8), Inches(2.3 + i * 0.65), Inches(4.2), Inches(0.5),
                 font_size=13, color=LIGHT_GRAY)

add_text_box(slide, "Thank You",
             Inches(8.8), Inches(5.5), Inches(4.2), Inches(0.8),
             font_size=32, bold=True, color=WHITE)
add_text_box(slide, "Questions & Discussion",
             Inches(8.8), Inches(6.2), Inches(4.2), Inches(0.4),
             font_size=13, color=ACCENT2)

add_footer(slide)

# ── Save ───────────────────────────────────────────────────────────────────────
out = "/vercel/sandbox/presentacion_mejorada.pptx"
prs.save(out)
print(f"✅  Saved: {out}")
