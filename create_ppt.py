from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Colour palette ──────────────────────────────────────────────
NAVY   = RGBColor(0x0D, 0x1B, 0x2A)   # slide background / headers
GOLD   = RGBColor(0xF5, 0xA6, 0x23)   # accent / highlights
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT  = RGBColor(0xF0, 0xF4, 0xF8)   # light grey for table rows
MID    = RGBColor(0x5C, 0x6B, 0x7A)   # sub-text
RED    = RGBColor(0xE5, 0x3E, 0x3E)
GREEN  = RGBColor(0x27, 0xAE, 0x60)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # completely blank layout

# ════════════════════════════════════════════════════════════════
# Helpers
# ════════════════════════════════════════════════════════════════

def add_rect(slide, l, t, w, h, fill_rgb, alpha=None):
    shape = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    return shape

def add_text(slide, text, l, t, w, h, size=18, bold=False,
             color=WHITE, align=PP_ALIGN.LEFT, italic=False, wrap=True):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return tb

def bg(slide, color=NAVY):
    add_rect(slide, 0, 0, 13.33, 7.5, color)

def gold_bar(slide, y=1.05, h=0.06):
    add_rect(slide, 0.5, y, 12.33, h, GOLD)

def slide_number(slide, n, total=9):
    add_text(slide, f"{n} / {total}", 12.3, 7.1, 0.8, 0.3,
             size=9, color=MID, align=PP_ALIGN.RIGHT)

# ════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_rect(s, 0, 0, 13.33, 7.5, NAVY)
add_rect(s, 0, 5.8, 13.33, 1.7, RGBColor(0x08, 0x12, 0x1C))   # footer strip

add_text(s, "BOARD PRESENTATION", 1.5, 1.6, 10, 0.5,
         size=13, bold=False, color=GOLD, align=PP_ALIGN.CENTER)
add_text(s, "Financial Analysis", 1.5, 2.15, 10, 1.1,
         size=46, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "Executive Summary", 1.5, 3.1, 10, 0.7,
         size=28, bold=False, color=LIGHT, align=PP_ALIGN.CENTER)
gold_bar(s, y=4.1, h=0.08)
add_text(s, "Analyst: Gaba   |   Date: 08 March 2026   |   Data: 20-SKU Product Portfolio",
         1.5, 4.35, 10, 0.4, size=12, color=MID, align=PP_ALIGN.CENTER)
slide_number(s, 1)

# ════════════════════════════════════════════════════════════════
# SLIDE 2 — Situation at a Glance
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Situation at a Glance", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

kpis = [
    ("Total Revenue",    "£149,292", WHITE),
    ("Gross Profit",     "£20,592",  GOLD),
    ("Gross Margin",     "13.79%",   GOLD),
    ("Total Units Sold", "858",      WHITE),
    ("No. of SKUs",      "20",       WHITE),
]
box_w, box_h = 2.2, 1.5
start_x = 0.55
for i, (label, val, vcol) in enumerate(kpis):
    x = start_x + i * (box_w + 0.18)
    add_rect(s, x, 1.3, box_w, box_h, RGBColor(0x14, 0x28, 0x3D))
    add_rect(s, x, 1.3, box_w, 0.07, GOLD)   # top accent line
    add_text(s, val,   x+0.1, 1.45, box_w-0.2, 0.7, size=28, bold=True, color=vcol, align=PP_ALIGN.CENTER)
    add_text(s, label, x+0.1, 2.1,  box_w-0.2, 0.5, size=11, color=MID, align=PP_ALIGN.CENTER)

add_text(s, "Key Context", 0.5, 3.1, 12, 0.4, size=15, bold=True, color=GOLD)
bullets = [
    "All 20 SKUs share identical Selling Price (£174) and Unit Cost (£150) → pure volume-driven model.",
    "Gross Profit is mechanically: GP = £24 × Quantity.  No price-mix or cost-mix effects exist.",
    "Single cross-sectional snapshot — no time-series data.  Forecasts are assumption-based.",
]
for i, b in enumerate(bullets):
    add_text(s, f"▸  {b}", 0.6, 3.6 + i*0.65, 12, 0.55, size=12, color=LIGHT)
slide_number(s, 2)

# ════════════════════════════════════════════════════════════════
# SLIDE 3 — Volume Concentration
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Volume Concentration — Pareto Effect", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

add_text(s, "Top 5 SKUs generate 48% of Gross Profit.  Top 10 generate 76%.", 0.5, 1.3, 12, 0.45,
         size=14, color=GOLD, bold=True)

skus = [
    ("397_A", 100, 2400),
    ("902_A",  91, 2184),
    ("382_A",  80, 1920),
    ("639_A",  79, 1896),
    ("638_A",  62, 1488),
]
bar_max = 100
bar_scale = 8.5 / bar_max
headers = ["SKU", "Qty", "GP (£)", "Volume Bar"]
col_x   = [0.5, 2.0, 3.2, 4.3]
col_w   = [1.4, 1.1, 1.1, 8.5]

# header row
add_rect(s, 0.5, 1.95, 12.3, 0.38, RGBColor(0x1A, 0x32, 0x4E))
for h, cx in zip(headers, col_x):
    add_text(s, h, cx, 1.97, 1.8, 0.32, size=11, bold=True, color=GOLD)

for row, (sku, qty, gp) in enumerate(skus):
    y = 2.38 + row * 0.55
    row_color = RGBColor(0x12, 0x24, 0x38) if row % 2 == 0 else RGBColor(0x0E, 0x1C, 0x2E)
    add_rect(s, 0.5, y, 12.3, 0.48, row_color)
    add_text(s, sku,       col_x[0], y+0.07, 1.4, 0.35, size=12, color=WHITE)
    add_text(s, str(qty),  col_x[1], y+0.07, 1.0, 0.35, size=12, color=WHITE)
    add_text(s, f"£{gp:,}", col_x[2], y+0.07, 1.0, 0.35, size=12, color=WHITE)
    bar_w = qty * bar_scale * 0.095   # scale to inches
    add_rect(s, col_x[3], y+0.1, bar_w, 0.28, GOLD)

add_text(s, "⚠  Bottom quartile (5 SKUs) contributes only 7% of GP — rationalisation opportunity.",
         0.5, 5.2, 12.3, 0.45, size=12, color=RGBColor(0xFF,0xCC,0x00), italic=True)
add_text(s, "⚠  SKU 936_A (Qty = 1) is a statistical outlier — investigate for data error or delisting.",
         0.5, 5.75, 12.3, 0.45, size=12, color=RED, italic=True)
slide_number(s, 3)

# ════════════════════════════════════════════════════════════════
# SLIDE 4 — Performance Drivers
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "What Drives Profitability?", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

drivers = [
    ("1", "Volume (Quantity)", "GP = £24 × Qty",
     "+10% volume → +£2,059 GP", GREEN),
    ("2", "Selling Price",      "(Price − £150) × Qty",
     "Price £174→£175 (+£1) → +£858 GP  (+4.2%)", GREEN),
    ("3", "Unit Cost",          "(£174 − Cost) × Qty",
     "Cost £150→£149 (−£1) → +£858 GP  (+4.2%)", GREEN),
    ("—", "Product Mix",        "Not applicable",
     "All SKUs carry identical margin — mix shift = zero impact", MID),
]
for i, (rank, driver, formula, impact, icol) in enumerate(drivers):
    y = 1.3 + i * 1.3
    add_rect(s, 0.5, y, 0.55, 1.1, RGBColor(0x1A, 0x32, 0x4E))
    add_text(s, rank, 0.52, y+0.3, 0.5, 0.5, size=20, bold=True, color=GOLD, align=PP_ALIGN.CENTER)
    add_rect(s, 1.15, y, 11.5, 1.1, RGBColor(0x12, 0x24, 0x38) if i%2==0 else RGBColor(0x0E,0x1C,0x2E))
    add_text(s, driver,  1.3, y+0.05, 3.5, 0.4, size=14, bold=True, color=WHITE)
    add_text(s, formula, 1.3, y+0.45, 3.5, 0.4, size=11, color=MID, italic=True)
    add_text(s, f"↳  {impact}", 5.0, y+0.3, 7.4, 0.5, size=12, bold=True, color=icol)

slide_number(s, 4)

# ════════════════════════════════════════════════════════════════
# SLIDE 5 — Scenario Analysis
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Scenario Analysis", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

scenarios = [
    ("Downside  −20% vol", "686",   "£119,433", "£16,473", "13.79%", RED),
    ("Base  (Current)",    "858",   "£149,292", "£20,592", "13.79%", WHITE),
    ("Upside  +20% vol",   "1,029", "£179,150", "£24,710", "13.79%", GREEN),
    ("Stretch  +40% vol",  "1,201", "£209,008", "£28,828", "13.79%", GOLD),
]
hdrs = ["Scenario", "Units", "Revenue", "Gross Profit", "GM %"]
hx   = [0.55, 3.55, 5.25, 7.35, 10.55]
hw   = [2.8,  1.6,  2.0,  3.1,   2.0]

add_rect(s, 0.5, 1.3, 12.3, 0.42, RGBColor(0x1A, 0x32, 0x4E))
for h, hxv, hwv in zip(hdrs, hx, hw):
    add_text(s, h, hxv, 1.33, hwv, 0.35, size=11, bold=True, color=GOLD)

for r, (sc, units, rev, gp, gm, col) in enumerate(scenarios):
    y = 1.75 + r * 0.82
    rc = RGBColor(0x12, 0x24, 0x38) if r%2==0 else RGBColor(0x0E,0x1C,0x2E)
    add_rect(s, 0.5, y, 12.3, 0.72, rc)
    vals = [sc, units, rev, gp, gm]
    for v, vx, vw in zip(vals, hx, hw):
        vc = col if v != sc else WHITE
        add_text(s, v, vx, y+0.17, vw, 0.38, size=13, bold=(v==gp), color=vc)
    if sc.startswith("Base"):
        add_rect(s, 0.5, y, 0.07, 0.72, GOLD)   # left accent bar on base row

add_text(s, "Probability-weighted Expected GP (25% / 50% / 25%):  ≈ £20,592",
         0.5, 5.15, 12.3, 0.4, size=13, bold=True, color=GOLD)

swing = [
    "1.  Volume growth velocity — the single largest lever with fixed margins.",
    "2.  Retention of top SKUs (397_A, 902_A, 382_A) — loss of one erodes GP disproportionately.",
    "3.  Pricing power — price £174→£179 (+2.9%) increases GP by ~29% to £26,490.",
]
for i, sw in enumerate(swing):
    add_text(s, sw, 0.6, 5.7+i*0.5, 12, 0.42, size=11, color=LIGHT)
slide_number(s, 5)

# ════════════════════════════════════════════════════════════════
# SLIDE 6 — Forecast
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Forecast Summary", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

add_text(s, "⚠  Confidence: LOW — single cross-sectional snapshot; all growth rates are analyst assumptions.",
         0.5, 1.25, 12.3, 0.4, size=12, color=RED, bold=True)

# 3-year table
add_text(s, "3-Year GP Outlook  (Base: 15% pa volume growth)", 0.5, 1.85, 12, 0.4,
         size=14, bold=True, color=GOLD)
fy_data = [("FY 2026", "£20,592"), ("FY 2027", "£23,681"), ("FY 2028", "£27,233")]
for i, (fy, gp) in enumerate(fy_data):
    x = 0.55 + i * 3.2
    add_rect(s, x, 2.35, 2.8, 1.1, RGBColor(0x14, 0x28, 0x3D))
    add_rect(s, x, 2.35, 2.8, 0.07, GOLD)
    add_text(s, gp, x+0.1, 2.48, 2.6, 0.55, size=26, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(s, fy, x+0.1, 3.0,  2.6, 0.35, size=12, color=MID, align=PP_ALIGN.CENTER)

add_text(s, "Upside CAGR (34% pa)  →  FY2028 GP: £36,995", 0.5, 3.65, 12, 0.4,
         size=12, color=GREEN, italic=True)

add_text(s, "Primary Uncertainty Sources", 0.5, 4.2, 12, 0.4, size=14, bold=True, color=GOLD)
uncertainties = [
    "Unknown demand trajectory — growing, mature, or declining product line?",
    "Cost structure variability at scale — are costs truly fixed with higher volumes?",
    "No channel, customer, or geographic context to anchor growth assumptions.",
]
for i, u in enumerate(uncertainties):
    add_text(s, f"▸  {u}", 0.6, 4.7+i*0.55, 12, 0.45, size=12, color=LIGHT)
slide_number(s, 6)

# ════════════════════════════════════════════════════════════════
# SLIDE 7 — Business Implications
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Business Implications", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

implications = [
    (GOLD,  "Volume-Leverage Business",
     "Every decision reduces to: how do we sell more units? Marketing, distribution & availability are the strategic levers."),
    (RED,   "Bottom-Quartile Review Required",
     "5 SKUs generate only 7% of GP. Range rationalisation could concentrate resources with zero margin dilution."),
    (GREEN, "Pricing is an Untapped Lever",
     "Price £174→£180 (+3.4%) improves GM to 16.67% and adds £5,148 GP (+25%) — without selling one extra unit."),
    (RGBColor(0xFF,0xCC,0x00), "Concentration Risk is Elevated",
     "Top 5 SKUs = 48% of GP. Safety stock and demand planning must prioritise these items."),
    (MID,   "No Time-Series = Planning Liability",
     "Cannot determine growth trend or seasonality. Monthly actuals vs. plan reporting is a prerequisite for FP&A."),
]
for i, (col, title, body) in enumerate(implications):
    y = 1.3 + i * 1.12
    add_rect(s, 0.5, y, 0.12, 0.95, col)
    add_text(s, title, 0.75, y+0.02, 11.8, 0.38, size=13, bold=True, color=col)
    add_text(s, body,  0.75, y+0.42, 11.8, 0.48, size=11, color=LIGHT)
slide_number(s, 7)

# ════════════════════════════════════════════════════════════════
# SLIDE 8 — Recommended Next Steps
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_text(s, "Recommended Next Steps", 0.5, 0.25, 12, 0.65, size=26, bold=True)
gold_bar(s)

actions = [
    ("Critical", "30 days",  "Implement monthly revenue & volume tracking by SKU to build a time series.", RED),
    ("High",     "45 days",  "Pricing analysis — test price elasticity at £179 and £184.", GOLD),
    ("High",     "60 days",  "Review bottom-quartile SKUs — rationalise, re-promote, or delist.", GOLD),
    ("High",     "60 days",  "Model cost reduction: saving £2/unit adds £1,716 GP at current volumes.", GOLD),
    ("Medium",   "90 days",  "Add segment / category / channel metadata to enable richer analysis.", MID),
    ("Low",      "30 days",  "Investigate SKU 936_A (Qty = 1) — data error or de-listing candidate.", MID),
]
hx2  = [0.5,  1.75, 3.3,  4.5]
hw2  = [1.2,  1.5,  1.1, 8.6]
hdrs2 = ["Priority", "Timeline", "Owner", "Action"]
add_rect(s, 0.5, 1.28, 12.3, 0.38, RGBColor(0x1A, 0x32, 0x4E))
for h, hxv, hwv in zip(hdrs2, hx2, hw2):
    add_text(s, h, hxv+0.05, 1.31, hwv, 0.33, size=11, bold=True, color=GOLD)

owners = ["FP&A / Data", "Commercial", "Category Mgmt", "Procurement", "Data / Commercial", "Commercial"]
for r, ((pri, tl, act, col), owner) in enumerate(zip(actions, owners)):
    y = 1.7 + r * 0.77
    rc = RGBColor(0x12, 0x24, 0x38) if r%2==0 else RGBColor(0x0E,0x1C,0x2E)
    add_rect(s, 0.5, y, 12.3, 0.68, rc)
    add_text(s, pri,   hx2[0]+0.05, y+0.15, hw2[0], 0.38, size=11, bold=True, color=col)
    add_text(s, tl,    hx2[1]+0.05, y+0.15, hw2[1], 0.38, size=11, color=WHITE)
    add_text(s, owner, hx2[2]+0.05, y+0.15, hw2[2], 0.38, size=10, color=MID)
    add_text(s, act,   hx2[3]+0.05, y+0.1,  hw2[3], 0.5,  size=11, color=LIGHT)
slide_number(s, 8)

# ════════════════════════════════════════════════════════════════
# SLIDE 9 — Closing / Q&A
# ════════════════════════════════════════════════════════════════
s = prs.slides.add_slide(BLANK)
bg(s)
add_rect(s, 0, 0, 13.33, 7.5, NAVY)
add_rect(s, 0, 5.8, 13.33, 1.7, RGBColor(0x08, 0x12, 0x1C))
gold_bar(s, y=3.55, h=0.08)
add_text(s, "Thank You", 1.5, 2.1, 10, 1.0, size=52, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text(s, "Questions & Discussion", 1.5, 3.2, 10, 0.6,
         size=22, color=GOLD, align=PP_ALIGN.CENTER)
add_text(s, "Gaba   |   raghavgaba8@gmail.com   |   08 March 2026",
         1.5, 4.3, 10, 0.4, size=12, color=MID, align=PP_ALIGN.CENTER)
slide_number(s, 9)

# ════════════════════════════════════════════════════════════════
out = r"C:\Users\YOGA SLIM 7I\my-project\Board_Presentation.pptx"
prs.save(out)
print(f"Saved: {out}")
