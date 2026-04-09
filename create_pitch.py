from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.oxml.ns as nsmap
from lxml import etree

# Salesforce brand colors
SF_BLUE = RGBColor(0x00, 0x96, 0xD6)      # Salesforce blue
SF_DARK = RGBColor(0x03, 0x2D, 0x60)      # Dark navy
SF_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
SF_LIGHT = RGBColor(0xF3, 0xF7, 0xFB)
SF_ACCENT = RGBColor(0xFF, 0xB7, 0x5D)    # Orange accent

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, l, t, w, h, color, alpha=None):
    shape = slide.shapes.add_shape(
        pptx.enum.shapes.MSO_SHAPE_TYPE.AUTO_SHAPE if False else 1,
        Inches(l), Inches(t), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_text_box(slide, text, l, t, w, h, font_size=18, bold=False,
                 color=SF_WHITE, align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txBox

def add_bullet_box(slide, bullets, l, t, w, h, font_size=16,
                   color=SF_DARK, title=None, title_size=18):
    txBox = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    if title:
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = title
        run.font.size = Pt(title_size)
        run.font.bold = True
        run.font.color.rgb = SF_BLUE
        run.font.name = "Calibri"
        first = False
    for b in bullets:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = f"• {b}"
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txBox

# ─────────────────────────────────────────────
# SLIDE 1 — Title Slide
# ─────────────────────────────────────────────
slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # blank
set_bg(slide1, SF_DARK)

# Top accent bar
add_rect(slide1, 0, 0, 13.33, 0.12, SF_BLUE)

# Bottom bar
add_rect(slide1, 0, 7.0, 13.33, 0.5, SF_BLUE)

# Large decorative circle (background)
circ = slide1.shapes.add_shape(9, Inches(8.5), Inches(0.8), Inches(5.5), Inches(5.5))
circ.fill.solid()
circ.fill.fore_color.rgb = RGBColor(0x04, 0x45, 0x8A)
circ.line.fill.background()

# Salesforce logo text placeholder
add_text_box(slide1, "salesforce", 0.4, 0.3, 4, 0.6,
             font_size=22, bold=True, color=SF_WHITE)

# Main title
add_text_box(slide1, "Unify Your Customer Data.\nGrow Every Relationship.",
             0.4, 1.5, 7.5, 2.2, font_size=40, bold=True, color=SF_WHITE)

# Subtitle
add_text_box(slide1, "Salesforce Data Cloud for Retail",
             0.4, 3.8, 7, 0.7, font_size=26, bold=False,
             color=RGBColor(0xA8, 0xD8, 0xF0))

# Tagline
add_text_box(slide1, "Turning fragmented shopper data into real-time,\npersonalised experiences at scale.",
             0.4, 4.6, 7.5, 1.2, font_size=17, color=RGBColor(0xCC, 0xE8, 0xF5))

# Date / confidential footer
add_text_box(slide1, "April 2026  |  Confidential",
             0.4, 7.0, 5, 0.45, font_size=12,
             color=SF_WHITE, align=PP_ALIGN.LEFT)

# ─────────────────────────────────────────────
# SLIDE 2 — The Retail Challenge
# ─────────────────────────────────────────────
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide2, SF_LIGHT)

add_rect(slide2, 0, 0, 13.33, 0.1, SF_BLUE)

# Header band
add_rect(slide2, 0, 0.1, 13.33, 1.1, SF_DARK)
add_text_box(slide2, "The Retail Data Challenge",
             0.45, 0.2, 10, 0.9, font_size=30, bold=True, color=SF_WHITE)

# Pain-point cards
cards = [
    ("Siloed Data",
     ["POS, eCommerce, loyalty &\nCRM never talk to each other",
      "No single view of the shopper"]),
    ("Slow Insights",
     ["Batch analytics take days",
      "Promotions launch after\nthe moment has passed"]),
    ("Inconsistent CX",
     ["Online ≠ In-store ≠ Mobile",
      "Customers repeat themselves\non every channel"]),
    ("Wasted Spend",
     ["Broad segments → low ROAS",
      "Markdowns triggered too late\nor too early"]),
]

card_w = 2.9
card_h = 4.2
gap = 0.28
start_x = 0.45
for i, (title, bullets) in enumerate(cards):
    x = start_x + i * (card_w + gap)
    card = add_rect(slide2, x, 1.4, card_w, card_h, SF_WHITE)
    card.line.color.rgb = RGBColor(0xCC, 0xD9, 0xE8)
    card.line.width = Pt(0.75)
    add_text_box(slide2, title, x + 0.15, 1.55, card_w - 0.3, 0.55,
                 font_size=15, bold=True, color=SF_BLUE)
    add_rect(slide2, x + 0.15, 2.1, card_w - 0.3, 0.03, SF_ACCENT)
    add_bullet_box(slide2, bullets, x + 0.15, 2.2, card_w - 0.3, 3.0,
                   font_size=13, color=SF_DARK)

# Bottom stat bar
add_rect(slide2, 0, 6.85, 13.33, 0.65, SF_BLUE)
add_text_box(slide2,
             "73% of retailers cite data fragmentation as their #1 barrier to personalisation  —  Salesforce State of Retail 2025",
             0.4, 6.88, 12.5, 0.55, font_size=13, color=SF_WHITE, align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────────
# SLIDE 3 — Solution Overview
# ─────────────────────────────────────────────
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide3, SF_WHITE)

add_rect(slide3, 0, 0, 13.33, 0.1, SF_BLUE)
add_rect(slide3, 0, 0.1, 13.33, 1.1, SF_DARK)
add_text_box(slide3, "Salesforce Data Cloud — How It Works",
             0.45, 0.2, 11, 0.9, font_size=30, bold=True, color=SF_WHITE)

# Architecture flow: 4 boxes with arrows
steps = [
    ("1  Ingest", "Connect any source:\nPOS · Web · App\nCRM · ERP · CDP\n3rd-party data"),
    ("2  Unify", "AI-powered identity\nresolution creates a\nsingle, real-time\nCustomer 360 profile"),
    ("3  Segment\n& Predict", "Einstein AI builds\ndynamic audiences,\npropensity scores &\nnext-best-actions"),
    ("4  Activate", "Push insights to\nMarketing, Commerce,\nService & 3rd-party\nchannels instantly"),
]

box_w = 2.7
box_h = 4.0
gap = 0.35
sx = 0.5
for i, (title, body) in enumerate(steps):
    x = sx + i * (box_w + gap)
    bg_col = SF_BLUE if i % 2 == 0 else SF_DARK
    add_rect(slide3, x, 1.4, box_w, box_h, bg_col)
    add_text_box(slide3, title, x + 0.15, 1.55, box_w - 0.3, 0.8,
                 font_size=16, bold=True, color=SF_WHITE)
    add_text_box(slide3, body, x + 0.15, 2.4, box_w - 0.3, 2.8,
                 font_size=13, color=RGBColor(0xDD, 0xEE, 0xFF))
    # Arrow between boxes
    if i < 3:
        ax = x + box_w + 0.04
        add_text_box(slide3, "▶", ax, 3.0, 0.3, 0.5,
                     font_size=18, bold=True, color=SF_ACCENT)

# Real-time badge
add_rect(slide3, 11.3, 1.4, 1.7, 0.6, SF_ACCENT)
add_text_box(slide3, "Real-Time", 11.35, 1.43, 1.6, 0.55,
             font_size=14, bold=True, color=SF_DARK, align=PP_ALIGN.CENTER)

add_text_box(slide3, "All on Salesforce Einstein 1 Platform — no separate data warehouse required",
             0.4, 5.6, 12.5, 0.55, font_size=13, color=SF_DARK, align=PP_ALIGN.CENTER)

add_rect(slide3, 0, 7.0, 13.33, 0.5, SF_BLUE)

# ─────────────────────────────────────────────
# SLIDE 4 — Retail Use Cases & ROI
# ─────────────────────────────────────────────
slide4 = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide4, SF_LIGHT)

add_rect(slide4, 0, 0, 13.33, 0.1, SF_BLUE)
add_rect(slide4, 0, 0.1, 13.33, 1.1, SF_DARK)
add_text_box(slide4, "Retail Use Cases & Proven Impact",
             0.45, 0.2, 11, 0.9, font_size=30, bold=True, color=SF_WHITE)

use_cases = [
    ("Hyper-Personalised\nMarketing",
     ["1:1 offers based on real-time\nbrowse + purchase history",
      "Triggered abandonment flows\nin < 60 seconds",
      "↑ 35% email open rates"]),
    ("Unified In-Store &\nDigital Journeys",
     ["Associates see full customer\nhistory on any device",
      "Loyalty tiers sync instantly\nacross all touchpoints",
      "↑ 22% basket size uplift"]),
    ("Inventory &\nDemand Signals",
     ["Predict low-stock before\nit impacts the shelf",
      "Align promotions to real\ndemand curves with AI",
      "↓ 18% markdown rate"]),
    ("Customer Lifetime\nValue Growth",
     ["Identify churn risk 90 days\nbefore it happens",
      "Trigger win-back journeys\nautomatically via any channel",
      "↑ 28% repeat purchase rate"]),
]

uc_w = 2.9
uc_h = 4.5
uc_gap = 0.27
ux = 0.45
for i, (title, bullets) in enumerate(use_cases):
    x = ux + i * (uc_w + uc_gap)
    add_rect(slide4, x, 1.4, uc_w, uc_h, SF_WHITE).line.color.rgb = RGBColor(0xBB, 0xCC, 0xDD)
    add_rect(slide4, x, 1.4, uc_w, 0.55, SF_BLUE)
    add_text_box(slide4, title, x + 0.1, 1.42, uc_w - 0.2, 0.5,
                 font_size=13, bold=True, color=SF_WHITE, align=PP_ALIGN.CENTER)
    add_bullet_box(slide4, bullets, x + 0.12, 2.0, uc_w - 0.24, 3.5,
                   font_size=12, color=SF_DARK)

add_rect(slide4, 0, 6.85, 13.33, 0.65, SF_DARK)
add_text_box(slide4,
             "Source: Salesforce Customer Success Metrics — average results across retail deployments",
             0.4, 6.9, 12.5, 0.5, font_size=12,
             color=RGBColor(0xAA, 0xCC, 0xEE), align=PP_ALIGN.CENTER)

# ─────────────────────────────────────────────
# SLIDE 5 — Next Steps / Call to Action
# ─────────────────────────────────────────────
slide5 = prs.slides.add_slide(prs.slide_layouts[6])
set_bg(slide5, SF_DARK)

add_rect(slide5, 0, 0, 13.33, 0.12, SF_BLUE)

# Large accent circle
circ2 = slide5.shapes.add_shape(9, Inches(9.0), Inches(1.5), Inches(4.5), Inches(4.5))
circ2.fill.solid()
circ2.fill.fore_color.rgb = RGBColor(0x04, 0x45, 0x8A)
circ2.line.fill.background()

add_text_box(slide5, "Your Journey Starts Here",
             0.5, 0.5, 9, 1.1, font_size=36, bold=True, color=SF_WHITE)
add_text_box(slide5, "Three steps to your first live Data Cloud use case in 90 days",
             0.5, 1.6, 8.5, 0.7, font_size=18,
             color=RGBColor(0xA8, 0xD8, 0xF0))

next_steps = [
    ("Week 1–2", "Discovery Workshop",
     "Map your data landscape, define KPIs\nand prioritise 2 high-value use cases"),
    ("Week 3–6", "Proof of Value",
     "Live Data Cloud sandbox on your own data.\nSee unified profiles & segments in action"),
    ("Week 7–12", "Phased Go-Live",
     "Deploy first use case, measure results,\nexpand with a clear roadmap"),
]

sy = 2.5
for i, (timeframe, step, desc) in enumerate(next_steps):
    y = sy + i * 1.45
    add_rect(slide5, 0.5, y, 0.9, 1.1, SF_BLUE)
    add_text_box(slide5, str(i + 1), 0.5, y + 0.15, 0.9, 0.8,
                 font_size=30, bold=True, color=SF_WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide5, timeframe, 1.55, y + 0.0, 2.2, 0.45,
                 font_size=11, bold=False,
                 color=SF_ACCENT)
    add_text_box(slide5, step, 1.55, y + 0.35, 3.5, 0.45,
                 font_size=16, bold=True, color=SF_WHITE)
    add_text_box(slide5, desc, 1.55, y + 0.7, 6.5, 0.65,
                 font_size=13, color=RGBColor(0xBB, 0xDD, 0xF5))

# CTA button area
add_rect(slide5, 0.5, 7.0, 3.5, 0.4, SF_ACCENT)
add_text_box(slide5, "Book Your Workshop Today",
             0.5, 7.01, 3.5, 0.38, font_size=14, bold=True,
             color=SF_DARK, align=PP_ALIGN.CENTER)

add_text_box(slide5, "salesforce.com/retail  |  datacloud@salesforce.com",
             4.2, 7.03, 7, 0.38, font_size=12,
             color=RGBColor(0xAA, 0xCC, 0xEE))

# Save
out = "/home/user/Claude-work/Salesforce_DataCloud_Retail_Pitch.pptx"
prs.save(out)
print(f"Saved: {out}")
