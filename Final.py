import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import seaborn as sns

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN

# ==========================================
# THEME — Deep ocean / teal palette
# ==========================================

BG_DARK   = RGBColor(8, 20, 40)
BG_MID    = RGBColor(14, 32, 58)
BG_CARD   = RGBColor(18, 42, 72)

TEAL      = RGBColor(0, 188, 188)
MINT      = RGBColor(64, 224, 178)
GOLD      = RGBColor(255, 200, 80)
CORAL     = RGBColor(255, 110, 100)
TEXT_W    = RGBColor(240, 248, 255)
TEXT_DIM  = RGBColor(160, 200, 220)

CHART_COLORS = ["#00bcbc", "#40e0b2", "#ffc850", "#ff6e64", "#7eb8f0"]

sns.set_theme(style="dark", rc={
    "axes.facecolor": "#0e2040",
    "figure.facecolor": "#0e2040",
    "axes.edgecolor": "#1e4070",
    "grid.color": "#1e4070",
    "text.color": "#f0f8ff",
    "axes.labelcolor": "#f0f8ff",
    "xtick.color": "#a0c8dc",
    "ytick.color": "#a0c8dc",
    "axes.titlecolor": "#f0f8ff",
})

# ==========================================
# CREATE CHARTS
# ==========================================

# Charts are written next to this script, so it runs from any folder
BASE_DIR  = os.path.dirname(os.path.abspath(__file__))
CHART_DIR = os.path.join(BASE_DIR, "charts")
os.makedirs(CHART_DIR, exist_ok=True)


def chart_path(name):
    return os.path.join(CHART_DIR, name)

# --- Pie Chart ---
labels = ["Air", "Water", "Soil", "Noise", "Plastic"]
sizes  = [35, 25, 15, 10, 15]

fig, ax = plt.subplots(figsize=(6, 6), facecolor="#0e2040")
wedges, texts, autotexts = ax.pie(
    sizes, labels=labels, autopct="%1.0f%%",
    colors=CHART_COLORS,
    wedgeprops=dict(width=0.7, edgecolor="#0e2040", linewidth=2),
    textprops=dict(color="#f0f8ff", fontsize=12),
    startangle=140
)
for at in autotexts:
    at.set_fontsize(11)
    at.set_color("#0e2040")
    at.set_fontweight("bold")
ax.set_title("Types of Pollution", color="#f0f8ff", fontsize=15, fontweight="bold", pad=12)
fig.savefig(chart_path("pie.png"), bbox_inches="tight", dpi=150, facecolor="#0e2040")
plt.close()

# --- Line Chart ---
years     = np.arange(2000, 2025)
pollution = [60,62,65,66,68,69,70,72,74,75,77,78,80,82,84,85,87,88,90,92,93,94,96,97,98]

fig, ax = plt.subplots(figsize=(8, 4), facecolor="#0e2040")
ax.fill_between(years, pollution, alpha=0.25, color="#00bcbc")
ax.plot(years, pollution, linewidth=3, color="#00bcbc", marker="o", markersize=5, markerfacecolor="#40e0b2")
ax.set_title("Global Air Pollution Index (2000–2024)", color="#f0f8ff", fontsize=14, fontweight="bold")
ax.set_xlabel("Year", fontsize=11)
ax.set_ylabel("Pollution Index", fontsize=11)
ax.annotate("↑ 63% rise\nover 24 years", xy=(2023, 98), xytext=(2015, 90),
            color="#ffc850", fontsize=10, fontweight="bold",
            arrowprops=dict(arrowstyle="->", color="#ffc850"))
fig.savefig(chart_path("line.png"), bbox_inches="tight", dpi=150, facecolor="#0e2040")
plt.close()

# --- Bar Chart ---
sources = ["Transport", "Industry", "Agriculture", "Power Plants", "Waste"]
values  = [30, 25, 15, 20, 10]

fig, ax = plt.subplots(figsize=(8, 4), facecolor="#0e2040")
bars = ax.barh(sources, values, color=CHART_COLORS, height=0.55, edgecolor="#0e2040")
for bar, val in zip(bars, values):
    ax.text(val + 0.5, bar.get_y() + bar.get_height()/2,
            f"{val}%", va="center", ha="left", color="#f0f8ff", fontsize=11, fontweight="bold")
ax.set_xlim(0, 38)
ax.set_title("Major Pollution Sources (% contribution)", color="#f0f8ff", fontsize=14, fontweight="bold")
ax.set_xlabel("Contribution (%)", fontsize=11)
ax.invert_yaxis()
fig.savefig(chart_path("bar.png"), bbox_inches="tight", dpi=150, facecolor="#0e2040")
plt.close()

# --- Donut Chart ---
cats  = ["Single Use", "Packaging", "Industrial", "Other"]
dvals = [45, 30, 15, 10]

fig, ax = plt.subplots(figsize=(6, 6), facecolor="#0e2040")
wedges, texts, autotexts = ax.pie(
    dvals, labels=cats, autopct="%1.0f%%",
    colors=CHART_COLORS,
    wedgeprops=dict(width=0.55, edgecolor="#0e2040", linewidth=2),
    textprops=dict(color="#f0f8ff", fontsize=12),
    startangle=90
)
for at in autotexts:
    at.set_fontsize(11)
    at.set_color("#0e2040")
    at.set_fontweight("bold")
ax.text(0, 0, "8M\ntonnes/yr", ha="center", va="center",
        fontsize=13, fontweight="bold", color="#ffc850")
ax.set_title("Plastic Waste by Type", color="#f0f8ff", fontsize=15, fontweight="bold", pad=12)
fig.savefig(chart_path("donut.png"), bbox_inches="tight", dpi=150, facecolor="#0e2040")
plt.close()

print("Charts saved.")

# ==========================================
# PPT HELPERS
# ==========================================

prs = Presentation()
prs.slide_width  = Inches(10)
prs.slide_height = Inches(5.625)

W = prs.slide_width
H = prs.slide_height


def dark_slide():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BG_DARK

    bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0), Inches(0), W, Inches(0.08)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = TEAL
    bar.line.fill.background()

    return slide


def add_title(slide, text, color=None):
    color = color or TEXT_W
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.65))
    tf  = box.text_frame
    p   = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.LEFT
    p.font.size  = Pt(30)
    p.font.bold  = True
    p.font.color.rgb = color
    p.font.name  = "Calibri"
    return box


def add_subtitle(slide, text, x=0.5, y=0.85, w=9, h=0.4, color=None):
    color = color or TEXT_DIM
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = box.text_frame
    p   = tf.paragraphs[0]
    p.text = text
    p.font.size  = Pt(14)
    p.font.color.rgb = color
    p.font.name  = "Calibri"
    return box


def add_card(slide, x, y, w, h, title_text, body_text=None,
             bg=None, border=None, title_color=None, body_color=None):
    bg     = bg or BG_CARD
    border = border or TEAL
    title_color = title_color or MINT
    body_color  = body_color  or TEXT_W

    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg
    shape.line.color.rgb = border
    shape.line.width = Pt(1.2)
    shape.adjustments[0] = 0.04

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left   = Inches(0.15)
    tf.margin_right  = Inches(0.15)
    tf.margin_top    = Inches(0.1)
    tf.margin_bottom = Inches(0.1)

    p0 = tf.paragraphs[0]
    p0.text = title_text
    p0.font.bold  = True
    p0.font.size  = Pt(15)
    p0.font.color.rgb = title_color
    p0.font.name  = "Calibri"

    if body_text:
        p1 = tf.add_paragraph()
        p1.text = body_text
        p1.font.size  = Pt(12)
        p1.font.color.rgb = body_color
        p1.font.name  = "Calibri"
        p1.space_before = Pt(4)

    return shape


def add_stat_box(slide, x, y, w, h, stat, label, stat_color=None):
    stat_color = stat_color or GOLD
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = BG_MID
    shape.line.color.rgb = stat_color
    shape.line.width = Pt(1.5)
    shape.adjustments[0] = 0.04

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_top    = Inches(0.1)
    tf.margin_bottom = Inches(0.05)

    p0 = tf.paragraphs[0]
    p0.text = stat
    p0.alignment = PP_ALIGN.CENTER
    p0.font.bold  = True
    p0.font.size  = Pt(28)
    p0.font.color.rgb = stat_color
    p0.font.name  = "Calibri"

    p1 = tf.add_paragraph()
    p1.text = label
    p1.alignment = PP_ALIGN.CENTER
    p1.font.size  = Pt(11)
    p1.font.color.rgb = TEXT_DIM
    p1.font.name  = "Calibri"


def add_body_box(slide, x, y, w, h, text, size=13, color=None, align=PP_ALIGN.LEFT):
    color = color or TEXT_W
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.font.size  = Pt(size)
    p.font.color.rgb = color
    p.font.name  = "Calibri"
    return box


def add_bullet_card(slide, x, y, w, h, title_text, bullets):
    shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = BG_CARD
    shape.line.color.rgb = TEAL
    shape.line.width = Pt(1.2)
    shape.adjustments[0] = 0.04

    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left   = Inches(0.18)
    tf.margin_right  = Inches(0.12)
    tf.margin_top    = Inches(0.1)
    tf.margin_bottom = Inches(0.1)

    p0 = tf.paragraphs[0]
    p0.text = title_text
    p0.font.bold  = True
    p0.font.size  = Pt(14)
    p0.font.color.rgb = MINT
    p0.font.name  = "Calibri"

    for b in bullets:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size  = Pt(11)
        p.font.color.rgb = TEXT_W
        p.font.name  = "Calibri"
        p.space_before = Pt(3)


# ==========================================
# SLIDE 1 — Cover
# ==========================================
slide = dark_slide()

wm = slide.shapes.add_textbox(Inches(-0.2), Inches(0.6), Inches(10.5), Inches(4))
p  = wm.text_frame.paragraphs[0]
p.text = "POLLUTION"
p.font.size  = Pt(130)
p.font.bold  = True
p.font.color.rgb = RGBColor(0, 40, 60)
p.font.name  = "Calibri"
p.alignment  = PP_ALIGN.CENTER

strip = slide.shapes.add_shape(
    MSO_AUTO_SHAPE_TYPE.RECTANGLE,
    Inches(0), Inches(0.08), Inches(0.08), Inches(5.5)
)
strip.fill.solid()
strip.fill.fore_color.rgb = TEAL
strip.line.fill.background()

t = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(9), Inches(1.2))
tf = t.text_frame
p  = tf.paragraphs[0]
p.text = "POLLUTION"
p.font.size  = Pt(54)
p.font.bold  = True
p.font.color.rgb = TEXT_W
p.font.name  = "Calibri"

sub = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(7), Inches(0.7))
tf  = sub.text_frame
p   = tf.paragraphs[0]
p.text = "Understanding Causes, Impacts & Solutions"
p.font.size  = Pt(20)
p.font.color.rgb = TEAL
p.font.name  = "Calibri"

add_stat_box(slide, 0.5, 3.5, 2.8, 1.5, "8M+", "tonnes of plastic\nenters oceans yearly", GOLD)
add_stat_box(slide, 3.6, 3.5, 2.8, 1.5, "7M",  "deaths/yr from\nair pollution",           CORAL)
add_stat_box(slide, 6.7, 3.5, 2.8, 1.5, "91%", "of world breathes\nunsafe air",            MINT)

# ==========================================
# SLIDE 2 — What is Pollution?
# ==========================================
slide = dark_slide()
add_title(slide, "What is Pollution?")
add_subtitle(slide, "A global crisis threatening every ecosystem on Earth")

add_card(slide, 0.4, 1.1, 5.8, 1.4,
         "Definition",
         "Pollution is the introduction of harmful substances or contaminants into the natural "
         "environment, causing adverse change to ecosystems, climate and human health.")

add_card(slide, 0.4, 2.65, 5.8, 1.3,
         "Scale of the Crisis",
         "Over 9 billion tonnes of plastic have been produced since the 1950s. "
         "Air pollution alone kills more people each year than AIDS and malaria combined.")

add_card(slide, 6.4, 1.1, 3.4, 0.9, "📅 Since 1970",
         "Wildlife populations have fallen by 68%", border=GOLD, title_color=GOLD)
add_card(slide, 6.4, 2.1, 3.4, 0.9, "💧 Water",
         "2B people lack access to safe drinking water", border=CORAL, title_color=CORAL)
add_card(slide, 6.4, 3.1, 3.4, 0.9, "🌍 Soil",
         "33% of global land is moderately degraded", border=MINT, title_color=MINT)
add_card(slide, 6.4, 4.1, 3.4, 0.9, "🔊 Noise",
         "1.1B young people at risk of hearing loss", border=TEAL, title_color=TEAL)

# ==========================================
# SLIDE 3 — Types of Pollution
# ==========================================
slide = dark_slide()
add_title(slide, "Types of Pollution")
add_subtitle(slide, "Five major categories driving environmental degradation")

slide.shapes.add_picture(chart_path("pie.png"), Inches(0.3), Inches(1.05), height=Inches(4.3))

type_cards = [
    ("💨 Air",    TEAL,  "Gases & particles from vehicles,\nindustries & burning fuels"),
    ("💧 Water",  MINT,  "Chemicals, waste & plastics\ncontaminating rivers & seas"),
    ("🌱 Soil",   GOLD,  "Pesticides, heavy metals &\nindustrial discharge in land"),
    ("🔊 Noise",  CORAL, "Traffic, construction &\nindustrial noise pollution"),
    ("♻ Plastic", RGBColor(130,160,255), "Microplastics & single-use\nitems destroying ecosystems"),
]

for i, (lbl, col, desc) in enumerate(type_cards):
    y = 1.05 + i * 0.88
    add_card(slide, 5.9, y, 3.9, 0.78, lbl, desc, border=col, title_color=col)

# ==========================================
# SLIDE 4 — Global Air Pollution Trend
# ==========================================
slide = dark_slide()
add_title(slide, "Global Air Pollution Trend (2000–2024)")
add_subtitle(slide, "Air quality index has risen 63% in two decades — with no sign of slowing")

slide.shapes.add_picture(chart_path("line.png"), Inches(0.3), Inches(1.1), height=Inches(3.5))

add_stat_box(slide, 7.3, 1.1, 2.4, 1.1, "+63%", "Rise since 2000",             CORAL)
add_stat_box(slide, 7.3, 2.3, 2.4, 1.1, "4.2B", "People in high-\nrisk zones", GOLD)
add_stat_box(slide, 7.3, 3.5, 2.4, 1.1, "#1",   "Env. health\nrisk globally",  TEAL)

add_body_box(slide, 0.3, 4.7, 9.4, 0.7,
             "Key driver: Fossil fuels account for over 85% of the increase. "
             "South & East Asia saw the sharpest rises — up to 90% in some cities.",
             size=12, color=TEXT_DIM)

# ==========================================
# SLIDE 5 — Major Sources
# ==========================================
slide = dark_slide()
add_title(slide, "Major Pollution Sources")
add_subtitle(slide, "Transport and industry together account for over half of all emissions")

slide.shapes.add_picture(chart_path("bar.png"), Inches(0.3), Inches(1.1), height=Inches(3.5))

add_card(slide, 7.3, 1.1, 2.5, 1.15,
         "🚗 Transport 30%",
         "Cars, trucks & aviation are the fastest-growing pollution source.",
         border=TEAL, title_color=TEAL)
add_card(slide, 7.3, 2.35, 2.5, 1.15,
         "🏭 Industry 25%",
         "Manufacturing & mining emit toxic gases and heavy metals.",
         border=MINT, title_color=MINT)
add_card(slide, 7.3, 3.6, 2.5, 1.15,
         "⚡ Power 20%",
         "Coal power plants are among the dirtiest emitters worldwide.",
         border=GOLD, title_color=GOLD)

add_body_box(slide, 0.3, 4.7, 9.4, 0.7,
             "Agriculture (15%) releases methane & nitrous oxide — both far more potent than CO₂ as greenhouse gases.",
             size=12, color=TEXT_DIM)

# ==========================================
# SLIDE 6 — Human Health Impact
# ==========================================
slide = dark_slide()
add_title(slide, "Human Health Impact")
add_subtitle(slide, "Pollution is the world's largest environmental cause of disease and premature death")

health_data = [
    ("⚠ Respiratory\nDiseases", CORAL,
     "7M premature deaths/yr\nAsthma affects 339M people\nLung cancer risk +40% in\nhigh-pollution cities"),
    ("❤ Cardiovascular\nProblems", GOLD,
     "Pollution causes 19% of all\nheart disease deaths\nFine particles enter the\nbloodstream directly"),
    ("🧠 Neurological\nEffects", MINT,
     "Lead & mercury cause IQ\nloss in children\nLinked to dementia &\nParkinson's disease"),
    ("👶 Child Health", TEAL,
     "600M children breathe\ndangerously toxic air\nDevelopmental delays\nLinked to ADHD & autism"),
]

cols = [0.3, 2.65, 5.0, 7.35]
for (title, col, body), x in zip(health_data, cols):
    add_bullet_card(slide, x, 1.1, 2.25, 4.15, title,
                    [b for b in body.split("\n") if b])

# ==========================================
# SLIDE 7 — Environmental Impact
# ==========================================
slide = dark_slide()
add_title(slide, "Environmental Impact")
add_subtitle(slide, "Pollution disrupts every layer of the natural world")

env_data = [
    ("🌳 Deforestation", TEAL,
     ["15B trees cut down yearly", "Forest cover down 46% globally",
      "Deforestation releases stored CO₂", "Destroys habitats for 80% of species"]),
    ("🐟 Biodiversity Loss", MINT,
     ["1M+ species face extinction", "Coral reefs: 50% lost since 1950",
      "Freshwater species down 83%", "Ocean dead zones now exceed 700"]),
    ("🌎 Climate Change", GOLD,
     ["1.2°C warming already locked in", "Sea level rising 3.7mm/yr",
      "Extreme weather events up 5×", "Arctic sea ice declining 13%/decade"]),
    ("🏙 Urban Air Quality", CORAL,
     ["Only 9% of cities meet WHO limits", "Smog episodes last weeks in Asia",
      "Children 14× more vulnerable", "Economic cost: $5T/yr globally"]),
]

for i, (title, col, bullets) in enumerate(env_data):
    x = 0.3 + i * 2.38
    add_bullet_card(slide, x, 1.1, 2.28, 4.15, title, bullets)

# ==========================================
# SLIDE 8 — Plastic Pollution
# ==========================================
slide = dark_slide()
add_title(slide, "The Plastic Crisis")
add_subtitle(slide, "Only 9% of all plastic ever made has been recycled")

slide.shapes.add_picture(chart_path("donut.png"), Inches(0.3), Inches(1.05), height=Inches(4.3))

plastic_facts = [
    ("🧴 Single-Use 45%", TEAL,
     "Bags, straws, bottles discarded\nwithin minutes of use.\n1 million plastic bottles\nbought every minute globally."),
    ("📦 Packaging 30%", MINT,
     "Food & consumer goods\npackaging is the largest\nsector. Most is not\ndesigned to be recycled."),
    ("🏗 Industrial 15%", GOLD,
     "Construction, automotive &\nelectronics plastic. Often\ncontains toxic additives &\nheavy metals."),
    ("♻ Other 10%", CORAL,
     "Medical, agricultural &\nother plastic waste. Growing\nrapidly in developing\ncountries."),
]

for i, (title, col, body) in enumerate(plastic_facts):
    y = 1.05 + i * 1.13
    add_card(slide, 5.8, y, 3.9, 1.03, title, body, border=col, title_color=col)

# ==========================================
# SLIDE 9 — Solutions
# ==========================================
slide = dark_slide()
add_title(slide, "Solutions & Actions")
add_subtitle(slide, "A sustainable future is achievable — but requires action at every level")

solutions = [
    ("♻ Reduce Plastic", TEAL,
     "Ban single-use plastics, invest in\nbiodegradable alternatives, "
     "improve recycling infrastructure."),
    ("🌱 Renewable Energy", MINT,
     "Solar & wind capacity must triple by 2030.\nPhase out coal; subsidise clean energy access."),
    ("🚲 Clean Transport", GOLD,
     "Expand EV infrastructure, invest in\npublic transit and cycling networks."),
    ("🏭 Cleaner Industry", CORAL,
     "Enforce emission standards, adopt\ncircular economy models, green manufacturing."),
    ("🌊 Ocean Clean-up", TEAL,
     "Scale river interception tech;\nfund international ocean clean-up missions."),
    ("📚 Education", MINT,
     "Environmental curricula in schools;\npublic awareness campaigns globally."),
]

xs = [0.3, 3.5, 6.7]
ys = [1.1, 2.9]
for i, (title, col, body) in enumerate(solutions):
    x = xs[i % 3]
    y = ys[i // 3]
    add_card(slide, x, y, 2.95, 1.65, title, body, border=col, title_color=col)

add_body_box(slide, 0.3, 4.85, 9.4, 0.6,
             "🌍  196 countries signed the Paris Agreement — but current commitments still leave Earth on track for 2.7°C warming.",
             size=12, color=TEXT_DIM)

# ==========================================
# SLIDE 10 — Thank You
# ==========================================
slide = dark_slide()

wm = slide.shapes.add_textbox(Inches(-0.2), Inches(0.5), Inches(10.5), Inches(5))
p  = wm.text_frame.paragraphs[0]
p.text = "ACT NOW"
p.font.size  = Pt(110)
p.font.bold  = True
p.font.color.rgb = RGBColor(0, 40, 60)
p.font.name  = "Calibri"
p.alignment  = PP_ALIGN.CENTER

strip = slide.shapes.add_shape(
    MSO_AUTO_SHAPE_TYPE.RECTANGLE,
    Inches(0), Inches(0.08), Inches(0.08), Inches(5.5)
)
strip.fill.solid()
strip.fill.fore_color.rgb = MINT
strip.line.fill.background()

t = slide.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(9), Inches(1.2))
tf = t.text_frame
p  = tf.paragraphs[0]
p.text = "THANK YOU"
p.font.size  = Pt(52)
p.font.bold  = True
p.font.color.rgb = TEXT_W
p.font.name  = "Calibri"

sub = slide.shapes.add_textbox(Inches(0.5), Inches(2.3), Inches(9), Inches(0.7))
tf  = sub.text_frame
p   = tf.paragraphs[0]
p.text = "Together we can build a cleaner, healthier planet 🌍"
p.font.size  = Pt(20)
p.font.color.rgb = MINT
p.font.name  = "Calibri"

add_stat_box(slide, 0.5, 3.3, 2.8, 1.5, "Now", "The best time to act",             TEAL)
add_stat_box(slide, 3.6, 3.3, 2.8, 1.5, "You", "Every individual choice\nmatters", GOLD)
add_stat_box(slide, 6.7, 3.3, 2.8, 1.5, "All", "Collective action drives\nchange",  MINT)

# ==========================================
# SAVE
# ==========================================
# Save to the Downloads folder, creating it if needed (the script used to
# crash with FileNotFoundError on machines without one)
downloads_dir = os.path.join(os.path.expanduser("~"), "Downloads")
os.makedirs(downloads_dir, exist_ok=True)
out_path = os.path.join(downloads_dir, "Pollution_Presentation.pptx")
prs.save(out_path)
print(f"Saved {len(prs.slides)} slides to {out_path}")
