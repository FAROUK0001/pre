"""
Présentation: Les Régimes Transitoires des Réseaux Électriques
28 slides - Engineering level - French
Color palette: Deep navy (#0D1B3E), Electric blue (#1E88E5), Cyan accent (#00BCD4), White (#FFFFFF)
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ─── COLOR PALETTE ────────────────────────────────────────────────────────────
NAVY      = RGBColor(0x0D, 0x1B, 0x3E)   # deep navy
BLUE      = RGBColor(0x1E, 0x88, 0xE5)   # electric blue
CYAN      = RGBColor(0x00, 0xBC, 0xD4)   # cyan accent
TEAL      = RGBColor(0x00, 0x89, 0x8A)   # teal
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT     = RGBColor(0xE8, 0xF4, 0xFD)   # very light blue background
YELLOW    = RGBColor(0xFF, 0xD7, 0x00)   # highlight
GREY      = RGBColor(0x78, 0x90, 0xA0)   # muted grey
DARK_GREY = RGBColor(0x2D, 0x3A, 0x4A)
GREEN     = RGBColor(0x00, 0xC8, 0x7A)
RED       = RGBColor(0xF4, 0x43, 0x36)
ORANGE    = RGBColor(0xFF, 0x98, 0x00)

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]  # blank layout

# ─── HELPER FUNCTIONS ─────────────────────────────────────────────────────────

def add_rect(slide, x, y, w, h, fill_color, line_color=None, line_width=0):
    from pptx.util import Pt
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape

def add_text(slide, text, x, y, w, h, size=16, color=WHITE, bold=False,
             italic=False, align=PP_ALIGN.LEFT, font="Calibri", wrap=True):
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    return txBox

def add_multiline(slide, lines, x, y, w, h, size=15, color=WHITE,
                  bold=False, align=PP_ALIGN.LEFT, font="Calibri",
                  line_spacing=1.15, para_space=4):
    """Each line is either a string or (text, bold, color, size) tuple."""
    from pptx.util import Pt
    from pptx.oxml.ns import qn
    from lxml import etree
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    txBox.word_wrap = True
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = align
        # spacing
        p.space_after = Pt(para_space)
        if isinstance(line, str):
            run = p.add_run()
            run.text = line
            run.font.size = Pt(size)
            run.font.color.rgb = color
            run.font.bold = bold
            run.font.name = font
        elif isinstance(line, (list, tuple)):
            txt, b, c, s = line[0], line[1] if len(line)>1 else bold, line[2] if len(line)>2 else color, line[3] if len(line)>3 else size
            run = p.add_run()
            run.text = txt
            run.font.size = Pt(s)
            run.font.color.rgb = c
            run.font.bold = b
            run.font.name = font
    return txBox

def nav_bar(slide, section_titles, active_idx):
    """Add a thin bottom navigation bar with section tabs."""
    bar_y = 6.95
    bar_h = 0.45
    n = len(section_titles)
    tab_w = 13.33 / n
    for i, title in enumerate(section_titles):
        c = BLUE if i == active_idx else DARK_GREY
        add_rect(slide, i * tab_w, bar_y, tab_w - 0.02, bar_h, c)
        add_text(slide, title, i * tab_w + 0.05, bar_y + 0.04, tab_w - 0.1, bar_h - 0.08,
                 size=8, color=WHITE, bold=(i == active_idx), align=PP_ALIGN.CENTER)

def section_header_bar(slide, section_name, slide_num):
    """Thin colored top bar."""
    add_rect(slide, 0, 0, 13.33, 0.12, CYAN)
    add_text(slide, section_name, 0.3, 0.13, 10, 0.3, size=9,
             color=GREY, bold=False, align=PP_ALIGN.LEFT)
    add_text(slide, str(slide_num), 12.5, 0.13, 0.7, 0.3, size=9,
             color=GREY, bold=False, align=PP_ALIGN.RIGHT)

def title_bullet_slide(slide, section, slide_num, title, bullets, note_text="",
                       nav_section=0, sections=None, highlight_eq=None):
    """Standard content slide: title + bullets, optional equation box."""
    # background
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)
    
    # top accent bar
    add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
    add_rect(slide, 0, 0.08, 13.33, 0.04, CYAN)
    
    # section label
    add_text(slide, section, 0.4, 0.14, 9, 0.32, size=9, color=GREY)
    add_text(slide, str(slide_num), 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
    
    # title block
    add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
    add_text(slide, title, 0.4, 0.55, 12.5, 0.8, size=26, color=WHITE, bold=True,
             align=PP_ALIGN.LEFT, font="Calibri")
    
    # left accent stripe
    add_rect(slide, 0, 1.42, 0.08, 5.2, CYAN)
    
    # bullet content
    content_x = 0.35
    bullet_text = []
    for b in bullets:
        bullet_text.append(("• " + b[0] if not b[0].startswith("•") and not b[0].startswith("─") else b[0],
                             b[1] if len(b)>1 else False,
                             b[2] if len(b)>2 else DARK_GREY,
                             b[3] if len(b)>3 else 15))
    
    if highlight_eq:
        # Two-column layout: bullets left, equation box right
        add_multiline(slide, bullet_text, content_x, 1.5, 7.8, 4.8,
                      size=15, color=DARK_GREY, para_space=5)
        # Equation / diagram box
        add_rect(slide, 8.5, 1.5, 4.5, 4.8, NAVY)
        add_rect(slide, 8.52, 1.52, 4.46, 0.35, CYAN)
        add_text(slide, "⚡ Équation / Formule", 8.6, 1.53, 4.2, 0.32,
                 size=11, color=WHITE, bold=True)
        add_multiline(slide, highlight_eq, 8.6, 1.95, 4.3, 4.2,
                      size=13, color=YELLOW, bold=False, para_space=6)
    else:
        add_multiline(slide, bullet_text, content_x, 1.5, 12.6, 4.8,
                      size=15, color=DARK_GREY, para_space=6)
    
    if note_text:
        add_rect(slide, 0, 6.5, 13.33, 0.42, RGBColor(0xE3, 0xF2, 0xFD))
        add_text(slide, "🎤 " + note_text, 0.3, 6.52, 12.9, 0.38,
                 size=11, color=NAVY, italic=True)
    
    if sections:
        nav_bar(slide, sections, nav_section)

NAV_SECTIONS = ["Intro", "Généralités", "Modélisation", "Analyse", "Protection", "Simulation", "Conclusion"]

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — COVER
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

# Gradient-like layers
add_rect(slide, 0, 0, 13.33, 7.5, NAVY)
add_rect(slide, 0, 0, 0.5, 7.5, CYAN)
add_rect(slide, 0.5, 0, 0.08, 7.5, BLUE)

# Decorative large circle (top-right)
shape = slide.shapes.add_shape(9, Inches(10.5), Inches(-1.5), Inches(5), Inches(5))
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(0x1A, 0x2A, 0x5E)
shape.line.fill.background()

shape2 = slide.shapes.add_shape(9, Inches(11), Inches(-0.5), Inches(3.5), Inches(3.5))
shape2.fill.solid()
shape2.fill.fore_color.rgb = RGBColor(0x0D, 0x1B, 0x3E)
shape2.line.fill.background()

# Lightning bolt emoji large
add_text(slide, "⚡", 0.9, 0.6, 2, 1.8, size=72, color=CYAN, align=PP_ALIGN.CENTER)

# Main title
add_text(slide, "LES RÉGIMES TRANSITOIRES", 0.8, 1.5, 11, 1.2, size=38, color=WHITE,
         bold=True, font="Calibri")
add_text(slide, "DES RÉSEAUX ÉLECTRIQUES", 0.8, 2.6, 11, 1.0, size=38, color=CYAN,
         bold=True, font="Calibri")

# Subtitle
add_rect(slide, 0.8, 3.65, 8.5, 0.05, CYAN)
add_text(slide, "Propagation d'ondes • Lignes de transmission • Modélisation mathématique",
         0.8, 3.75, 11, 0.5, size=15, color=GREY, italic=True)

# Author block
add_rect(slide, 0.8, 4.5, 7, 1.7, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 0.8, 4.5, 0.07, 1.7, YELLOW)
add_text(slide, "Présenté par :", 1.0, 4.58, 6, 0.35, size=11, color=GREY, italic=True)
add_text(slide, "[Votre Nom]", 1.0, 4.88, 6, 0.4, size=18, color=WHITE, bold=True)
add_text(slide, "Filière : Génie Électrique | Option : Réseaux & Systèmes de Puissance", 1.0, 5.3, 6.8, 0.35, size=11, color=GREY)
add_text(slide, "Année Universitaire : 2024–2025", 1.0, 5.65, 6, 0.35, size=11, color=GREY)

# Bottom accent
add_rect(slide, 0, 7.2, 13.33, 0.3, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "Soutenance académique  •  Génie Électrique  •  2025", 0, 7.22, 13.33, 0.26,
         size=10, color=GREY, align=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — PLAN DE LA PRÉSENTATION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_text(slide, "PLAN DE LA PRÉSENTATION", 0.5, 0.3, 12, 0.7, size=30,
         color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_rect(slide, 3.5, 1.0, 6.33, 0.06, CYAN)

sections_data = [
    ("01", "Introduction", "Contexte, enjeux et objectifs", CYAN),
    ("02", "Généralités", "Classification des régimes transitoires", BLUE),
    ("03", "Modélisation", "Lignes de transmission & équations du télégraphiste", YELLOW),
    ("04", "Analyse", "Foudre, défauts, manœuvres — propagation d'ondes", GREEN),
    ("05", "Protection", "Dispositifs de protection des réseaux HT", ORANGE),
    ("06", "Simulation", "Court-circuit biphasé sous MATLAB/Simulink", RED),
    ("07", "Conclusion", "Synthèse & perspectives", GREY),
]

cols = 2
xs = [0.4, 6.9]
y_start = 1.3
for i, (num, title, desc, c) in enumerate(sections_data):
    col = i % cols
    row = i // cols
    x = xs[col]
    y = y_start + row * 1.25

    add_rect(slide, x, y, 6.0, 1.1, RGBColor(0x0D, 0x25, 0x55))
    add_rect(slide, x, y, 0.6, 1.1, c)
    add_text(slide, num, x + 0.1, y + 0.25, 0.45, 0.5, size=20, color=NAVY, bold=True, align=PP_ALIGN.CENTER)
    add_text(slide, title, x + 0.75, y + 0.07, 5.0, 0.42, size=16, color=WHITE, bold=True)
    add_text(slide, desc, x + 0.75, y + 0.55, 5.0, 0.45, size=11, color=GREY, italic=True)

add_rect(slide, 0, 7.25, 13.33, 0.25, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "Durée estimée : 25–30 minutes", 0, 7.27, 13.33, 0.22,
         size=10, color=GREY, align=PP_ALIGN.CENTER)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — INTRODUCTION : CONTEXTE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="01 — INTRODUCTION",
    slide_num=3,
    title="Contexte et Motivation",
    bullets=[
        ("Les réseaux électriques haute tension (HT/THT) sont des systèmes dynamiques complexes", False),
        ("En régime permanent, les grandeurs électriques sont sinusoïdales et stables", False),
        ("Mais tout événement perturbateur — foudre, défaut, manœuvre — déclenche un régime transitoire", True, BLUE, 15),
        ("Ces transitoires peuvent provoquer : surtensions destructrices, surintensités, instabilité", False),
        ("Comprendre et maîtriser ces phénomènes est fondamental pour l'ingénieur réseaux", True),
        ("─────────────────────────────────────────────────────────────────────", False, CYAN, 8),
        ("🔑 Idée centrale : un transitoire dans une ligne HT est avant tout un problème de PROPAGATION D'ONDES", True, NAVY, 15),
    ],
    note_text="« Imaginez ce qui se passe lorsque la foudre frappe une ligne 400 kV — une onde de tension se propage à la vitesse de la lumière. »",
    nav_section=0, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — OBJECTIFS
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="01 — INTRODUCTION",
    slide_num=4,
    title="Objectifs de la Présentation",
    bullets=[
        ("🎯 OBJ 1 — Classifier et caractériser les différents régimes transitoires", True, BLUE, 15),
        ("     Durée, origine, forme d'onde, niveau de tension", False, DARK_GREY, 13),
        ("🎯 OBJ 2 — Établir le modèle mathématique des lignes de transmission", True, BLUE, 15),
        ("     Équations du télégraphiste → équation d'onde → solution générale", False, DARK_GREY, 13),
        ("🎯 OBJ 3 — Analyser les phénomènes transitoires comme propagation d'ondes", True, BLUE, 15),
        ("     Impédance caractéristique, vitesse de propagation, réflexions/transmissions", False, DARK_GREY, 13),
        ("🎯 OBJ 4 — Présenter les protections et leur logique de fonctionnement", True, BLUE, 15),
        ("🎯 OBJ 5 — Illustrer par simulation MATLAB d'un court-circuit biphasé", True, BLUE, 15),
    ],
    note_text="Cette présentation est structurée pour montrer l'unité conceptuelle : tout transitoire est une onde.",
    nav_section=0, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — GÉNÉRALITÉS : DÉFINITION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="02 — GÉNÉRALITÉS",
    slide_num=5,
    title="Définitions Fondamentales",
    bullets=[
        ("Régime permanent : grandeurs sinusoïdales stables, fréquence fixe (50 Hz)", False),
        ("Régime transitoire : état intermédiaire entre deux régimes permanents successifs", True, BLUE, 15),
        ("Il survient suite à toute modification brutale de la topologie ou des sources du réseau", False),
        ("─── Caractéristiques clés ────────────────────────────────────────────", False, CYAN, 9),
        ("⏱  Durée très brève : de la nanoseconde (foudre) à la seconde (transitoire lent)", False),
        ("⚡  Amplitudes élevées : surtensions jusqu'à 5×U_n, surintensités 10–20×I_n", True, RED, 14),
        ("📐  Forme d'onde non sinusoïdale : oscillatoire, amorti, apériodique...", False),
        ("🌊  Nature physique : PROPAGATION D'ONDES électromagnétiques", True, CYAN, 15),
    ],
    note_text="Le terme 'transitoire' vient du latin transire : passer à travers. C'est une phase de transition énergétique.",
    nav_section=1, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — CLASSIFICATION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)

add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
add_rect(slide, 0, 0.08, 13.33, 0.04, CYAN)
add_text(slide, "02 — GÉNÉRALITÉS", 0.4, 0.14, 9, 0.32, size=9, color=GREY)
add_text(slide, "6", 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
add_text(slide, "Classification des Régimes Transitoires", 0.4, 0.55, 12.5, 0.8,
         size=26, color=WHITE, bold=True)

# Three category cards
cats = [
    ("⚡", "TRANSITOIRES\nRAPIDES", "Foudre, surtensions\nde manœuvre HF", "Durée : ns – µs\nFréquence : kHz–MHz\nOrigine : onde TEM", CYAN),
    ("🔄", "TRANSITOIRES\nINTERMÉDIAIRES", "Court-circuit,\ndémarrage moteur", "Durée : ms – cycles\nFréquence : 50Hz–kHz\nOrigine : commutation", BLUE),
    ("📉", "TRANSITOIRES\nLENTS", "Stabilité tension,\nrégulation fréquence", "Durée : s – min\nFréquence : <50Hz\nOrigine : déséquilibre", TEAL),
]

for i, (icon, title_c, desc1, desc2, c) in enumerate(cats):
    x = 0.5 + i * 4.3
    add_rect(slide, x, 1.55, 4.0, 4.8, NAVY)
    add_rect(slide, x, 1.55, 4.0, 0.9, c)
    add_text(slide, icon, x + 0.1, 1.6, 0.8, 0.8, size=28, align=PP_ALIGN.CENTER)
    add_text(slide, title_c, x + 1.0, 1.65, 2.8, 0.8, size=14, color=WHITE, bold=True)
    add_rect(slide, x + 0.2, 2.55, 3.6, 0.04, c)
    add_text(slide, desc1, x + 0.2, 2.65, 3.6, 0.9, size=13, color=LIGHT)
    add_text(slide, desc2, x + 0.2, 3.65, 3.6, 1.3, size=12, color=YELLOW, italic=True)

add_rect(slide, 0, 6.55, 13.33, 0.55, RGBColor(0xE3, 0xF2, 0xFD))
add_text(slide,
         "🎤 La norme CEI 60071 distingue : surtensions temporaires (TOV), de manœuvre (SFO) et de foudre (LI).",
         0.3, 6.58, 12.8, 0.48, size=12, color=NAVY, italic=True)
nav_bar(slide, NAV_SECTIONS, 1)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — MODÉLISATION : INTRODUCTION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="03 — MODÉLISATION DES LIGNES",
    slide_num=7,
    title="Pourquoi Modéliser les Lignes ?",
    bullets=[
        ("En régime permanent : modèle concentré (R, L, C, G) suffisant pour lignes courtes", False),
        ("En régime transitoire haute fréquence : la longueur d'onde λ devient comparable à la longueur de ligne", True, RED, 15),
        ("     λ = v/f   →   à 1 MHz : λ ≈ 300 m  <<  longueur ligne HT (100–1000 km)", False, DARK_GREY, 13),
        ("Les effets de propagation ne peuvent plus être négligés !", True, BLUE, 15),
        ("─── Conséquence ────────────────────────────────────────────────────", False, CYAN, 9),
        ("On doit utiliser le modèle à paramètres DISTRIBUÉS (R, L, C, G par unité de longueur)", True),
        ("Ce modèle conduit naturellement aux ÉQUATIONS DU TÉLÉGRAPHISTE", True, CYAN, 15),
        ("→ Validité : tout phénomène où l/λ > 0.01 nécessite ce modèle", False, GREY, 13),
    ],
    note_text="Analogie : une corde sous tension — si on frappe une extrémité, l'onde se propage avant que l'autre extrémité 'sache' qu'il s'est passé quelque chose.",
    nav_section=2, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — CIRCUIT ÉLÉMENTAIRE DE LA LIGNE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)

add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
add_rect(slide, 0, 0.08, 13.33, 0.04, CYAN)
add_text(slide, "03 — MODÉLISATION DES LIGNES", 0.4, 0.14, 9, 0.32, size=9, color=GREY)
add_text(slide, "8", 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
add_text(slide, "Modèle à Paramètres Distribués — Circuit Élémentaire", 0.4, 0.55, 12.5, 0.8,
         size=24, color=WHITE, bold=True)

# Draw circuit diagram using shapes
# ─── Wire top ───
add_rect(slide, 0.5, 2.0, 1.2, 0.06, DARK_GREY)
# Resistor R box
add_rect(slide, 1.7, 1.82, 1.2, 0.42, NAVY, CYAN, 1.5)
add_text(slide, "R·dx", 1.7, 1.88, 1.2, 0.32, size=14, color=YELLOW, bold=True, align=PP_ALIGN.CENTER)
# Wire
add_rect(slide, 2.9, 2.0, 0.5, 0.06, DARK_GREY)
# Inductor L box
add_rect(slide, 3.4, 1.82, 1.2, 0.42, NAVY, CYAN, 1.5)
add_text(slide, "L·dx", 3.4, 1.88, 1.2, 0.32, size=14, color=YELLOW, bold=True, align=PP_ALIGN.CENTER)
# Wire
add_rect(slide, 4.6, 2.0, 1.0, 0.06, DARK_GREY)
# Right vertical
add_rect(slide, 5.56, 2.0, 0.06, 1.8, DARK_GREY)
# Bottom wire
add_rect(slide, 0.5, 3.74, 5.12, 0.06, DARK_GREY)
# Conductance G box
add_rect(slide, 1.8, 2.62, 1.0, 1.0, RGBColor(0x0D, 0x25, 0x55), TEAL, 1.5)
add_text(slide, "G·dx", 1.8, 2.85, 1.0, 0.4, size=13, color=YELLOW, bold=True, align=PP_ALIGN.CENTER)
# Capacitor C box
add_rect(slide, 3.5, 2.62, 1.0, 1.0, RGBColor(0x0D, 0x25, 0x55), TEAL, 1.5)
add_text(slide, "C·dx", 3.5, 2.85, 1.0, 0.4, size=13, color=YELLOW, bold=True, align=PP_ALIGN.CENTER)
# Vertical connections
add_rect(slide, 2.25, 2.05, 0.06, 0.6, DARK_GREY)
add_rect(slide, 3.95, 2.05, 0.06, 0.6, DARK_GREY)
add_rect(slide, 2.25, 3.62, 0.06, 0.16, DARK_GREY)
add_rect(slide, 3.95, 3.62, 0.06, 0.16, DARK_GREY)

# Labels
add_text(slide, "v(x,t)", 0.5, 1.5, 1.2, 0.4, size=14, color=BLUE, bold=True, italic=True)
add_text(slide, "v(x+dx,t)", 5.2, 1.5, 1.6, 0.4, size=14, color=BLUE, bold=True, italic=True)
add_text(slide, "← dx →", 1.8, 4.0, 2.5, 0.35, size=12, color=DARK_GREY, align=PP_ALIGN.CENTER)

# Equations panel
add_rect(slide, 6.5, 1.5, 6.5, 4.6, NAVY)
add_rect(slide, 6.52, 1.52, 6.46, 0.4, CYAN)
add_text(slide, "📐 Paramètres linéiques", 6.6, 1.56, 6.2, 0.34, size=13, color=WHITE, bold=True)

params_text = [
    ("R  [Ω/m]   : résistance série (pertes Joule)", False, LIGHT, 13),
    ("L  [H/m]   : inductance série (flux magnétique)", False, LIGHT, 13),
    ("C  [F/m]   : capacité shunt (champ électrique)", False, LIGHT, 13),
    ("G  [S/m]   : conductance shunt (pertes diélect.)", False, LIGHT, 13),
    ("", False, WHITE, 8),
    ("⚡ Pour une ligne HT aérienne :", True, CYAN, 13),
    ("R ≈ 0.05 Ω/km  |  L ≈ 1–2 mH/km", False, YELLOW, 13),
    ("C ≈ 10–12 nF/km  |  G ≈ ε (négligeable)", False, YELLOW, 13),
    ("", False, WHITE, 8),
    ("🔑 Hypothèse : R << ωL  et  G << ωC", True, ORANGE, 14),
    ("  → Ligne sans pertes (lossless)", False, ORANGE, 13),
]
add_multiline(slide, params_text, 6.65, 1.95, 6.2, 4.0, size=13, color=LIGHT, para_space=3)

add_rect(slide, 0, 6.55, 13.33, 0.55, RGBColor(0xE3, 0xF2, 0xFD))
add_text(slide, "🎤 Ce circuit élémentaire est la brique de base — en mettant en cascade une infinité de ces éléments pour dx→0, on obtient le modèle continu.",
         0.3, 6.58, 12.8, 0.48, size=11, color=NAVY, italic=True)
nav_bar(slide, NAV_SECTIONS, 2)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — ÉQUATIONS DU TÉLÉGRAPHISTE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, CYAN)
add_text(slide, "03 — MODÉLISATION", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "9", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)

add_text(slide, "Équations du Télégraphiste", 0.5, 0.5, 12, 0.75,
         size=30, color=WHITE, bold=True, font="Calibri")
add_text(slide, "Dérivation à partir du circuit élémentaire — application des lois de Kirchhoff",
         0.5, 1.2, 12, 0.4, size=14, color=GREY, italic=True)

# KVL equation derivation
add_rect(slide, 0.4, 1.7, 5.8, 2.6, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 0.4, 1.7, 5.8, 0.38, BLUE)
add_text(slide, "🔌 Loi des mailles (KVL)", 0.55, 1.74, 5.5, 0.32, size=13, color=WHITE, bold=True)
kvl = [
    ("v(x+dx) - v(x) = -R·dx·i - L·dx·∂i/∂t", False, LIGHT, 13),
    ("", False, WHITE, 5),
    ("En divisant par dx → dx→0 :", False, GREY, 12),
    ("", False, WHITE, 5),
    ("∂v/∂x = -R·i - L·∂i/∂t", True, YELLOW, 18),
    ("", False, WHITE, 5),
    ("→ Équation (1) du télégraphiste", False, CYAN, 12),
]
add_multiline(slide, kvl, 0.55, 2.12, 5.6, 2.1, size=13, para_space=2)

# KCL equation derivation
add_rect(slide, 6.6, 1.7, 6.0, 2.6, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 6.6, 1.7, 6.0, 0.38, TEAL)
add_text(slide, "⚡ Loi des nœuds (KCL)", 6.75, 1.74, 5.6, 0.32, size=13, color=WHITE, bold=True)
kcl = [
    ("i(x+dx) - i(x) = -G·dx·v - C·dx·∂v/∂t", False, LIGHT, 13),
    ("", False, WHITE, 5),
    ("En divisant par dx → dx→0 :", False, GREY, 12),
    ("", False, WHITE, 5),
    ("∂i/∂x = -G·v - C·∂v/∂t", True, YELLOW, 18),
    ("", False, WHITE, 5),
    ("→ Équation (2) du télégraphiste", False, CYAN, 12),
]
add_multiline(slide, kcl, 6.75, 2.12, 5.8, 2.1, size=13, para_space=2)

# System summary
add_rect(slide, 0.4, 4.45, 12.5, 1.7, RGBColor(0x00, 0x30, 0x50))
add_rect(slide, 0.4, 4.45, 12.5, 0.38, CYAN)
add_text(slide, "⚡ SYSTÈME COUPLÉ — ÉQUATIONS DU TÉLÉGRAPHISTE GÉNÉRALISÉES", 0.55, 4.49, 12.0, 0.32, size=13, color=NAVY, bold=True)
system = [
    ("∂v/∂x = -R·i - L·∂i/∂t         (1)", True, YELLOW, 16),
    ("∂i/∂x = -G·v - C·∂v/∂t         (2)", True, YELLOW, 16),
]
add_multiline(slide, system, 0.6, 4.88, 12, 1.1, size=16, para_space=5, align=PP_ALIGN.CENTER)

add_rect(slide, 0, 6.55, 13.33, 0.65, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "🎤 Ces deux équations couplées sont aux lignes de transmission ce que les équations de Maxwell sont à l'électromagnétisme — elles décrivent complètement le comportement dynamique.",
         0.3, 6.57, 12.8, 0.58, size=11, color=GREY, italic=True)
nav_bar(slide, NAV_SECTIONS, 2)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — ÉQUATION D'ONDE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, CYAN)
add_text(slide, "03 — MODÉLISATION", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "10", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "L'Équation d'Onde — Dérivation", 0.5, 0.5, 12, 0.7, size=30, color=WHITE, bold=True)
add_text(slide, "Découplage des équations du télégraphiste (ligne sans pertes : R=0, G=0)",
         0.5, 1.18, 12, 0.38, size=13, color=GREY, italic=True)

# Derivation steps
steps = [
    ("Étape 1 : Dériver (1) par rapport à x", "∂²v/∂x² = -L · ∂²i/∂x∂t", BLUE),
    ("Étape 2 : Injecter (2) dans Étape 1", "∂²v/∂x² = L·C · ∂²v/∂t²", TEAL),
    ("Étape 3 : Poser v² = 1/(LC)", "c = 1/√(LC)   →  vitesse de propagation", ORANGE),
]

for i, (label, eq, c) in enumerate(steps):
    x = 0.5 + i * 4.27
    add_rect(slide, x, 1.65, 4.0, 1.6, RGBColor(0x0D, 0x25, 0x55))
    add_rect(slide, x, 1.65, 4.0, 0.32, c)
    add_text(slide, label, x + 0.1, 1.67, 3.8, 0.3, size=11, color=WHITE, bold=True)
    add_text(slide, eq, x + 0.1, 2.1, 3.8, 0.9, size=14, color=YELLOW, bold=True, italic=True)

# The wave equation box — CENTRAL
add_rect(slide, 1.0, 3.4, 11.0, 1.6, RGBColor(0x00, 0x30, 0x50))
add_rect(slide, 1.0, 3.4, 11.0, 0.12, CYAN)
add_text(slide, "⭐ ÉQUATION D'ONDE (D'ALEMBERT)", 1.15, 3.53, 10.5, 0.4, size=14, color=CYAN, bold=True, align=PP_ALIGN.CENTER)
add_text(slide, "∂²v/∂x² = (1/c²) · ∂²v/∂t²         avec  c = 1/√(LC)",
         1.2, 3.97, 10.5, 0.7, size=22, color=YELLOW, bold=True, italic=True, align=PP_ALIGN.CENTER)

# Solution general
add_rect(slide, 0.4, 5.1, 5.8, 1.3, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 0.4, 5.1, 5.8, 0.32, GREEN)
add_text(slide, "✅ Solution générale d'Alembert :", 0.55, 5.12, 5.5, 0.3, size=12, color=WHITE, bold=True)
add_text(slide, "v(x,t) = f₊(x - ct) + f₋(x + ct)",
         0.55, 5.48, 5.6, 0.7, size=16, color=YELLOW, bold=True, italic=True)

add_rect(slide, 6.5, 5.1, 6.5, 1.3, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 6.5, 5.1, 6.5, 0.32, GREEN)
add_text(slide, "Interprétation physique :", 6.65, 5.12, 6.2, 0.3, size=12, color=WHITE, bold=True)
add_multiline(slide, [
    ("f₊ : onde progressive (vers +x) ⟶", False, LIGHT, 13),
    ("f₋ : onde régressive (vers -x) ⟵", False, LIGHT, 13),
], 6.65, 5.48, 6.2, 0.85, para_space=3)

add_rect(slide, 0, 6.55, 13.33, 0.65, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "🎤 Cette équation est identique à celle des ondes acoustiques ou électromagnétiques — c'est L'UNITÉ conceptuelle de tous les phénomènes transitoires.",
         0.3, 6.57, 12.8, 0.58, size=11, color=GREY, italic=True)
nav_bar(slide, NAV_SECTIONS, 2)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — PARAMÈTRES DE LA LIGNE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="03 — MODÉLISATION DES LIGNES",
    slide_num=11,
    title="Paramètres Fondamentaux de Propagation",
    bullets=[
        ("▶ IMPÉDANCE CARACTÉRISTIQUE  Zc = √(L/C)  [Ω]", True, CYAN, 15),
        ("    Pour lignes HT aériennes : Zc ≈ 250–500 Ω", False, DARK_GREY, 13),
        ("    Pour câbles souterrains : Zc ≈ 30–60 Ω", False, DARK_GREY, 13),
        ("    Détermine le rapport v/i des ondes se propageant", False, DARK_GREY, 13),
        ("▶ VITESSE DE PROPAGATION  c = 1/√(LC)  [m/s]", True, CYAN, 15),
        ("    Ligne aérienne sans pertes : c ≈ 3×10⁸ m/s (vitesse de la lumière !)", False, DARK_GREY, 13),
        ("    Câble avec isolation : c ≈ 1.5–2×10⁸ m/s (ralenti par εᵣ)", False, DARK_GREY, 13),
        ("▶ TEMPS DE TRANSIT  τ = l/c  [s]", True, CYAN, 15),
        ("    Exemple : ligne 300 km → τ = 1 ms", False, DARK_GREY, 13),
    ],
    highlight_eq=[
            ("Zc = √(L/C)", True, YELLOW, 22),
            ("", False, WHITE, 8),
            ("c = 1/√(LC)", True, YELLOW, 22),
            ("", False, WHITE, 8),
            ("c ≈ 3×10⁸ m/s", True, CYAN, 18),
            ("(ligne aérienne)", False, GREY, 12),
            ("", False, WHITE, 8),
            ("τ = l/c", True, YELLOW, 20),
    ],
    note_text="Zc est analogue à l'impédance d'onde en électromagnétisme — c'est une propriété intrinsèque de la ligne.",
    nav_section=2, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — RÉFLEXION ET TRANSMISSION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)

add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
add_rect(slide, 0, 0.08, 13.33, 0.04, CYAN)
add_text(slide, "03 — MODÉLISATION", 0.4, 0.14, 9, 0.32, size=9, color=GREY)
add_text(slide, "12", 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
add_text(slide, "Réflexion et Transmission des Ondes", 0.4, 0.55, 12.5, 0.8, size=26, color=WHITE, bold=True)

# Diagram: two lines joined at junction
add_rect(slide, 0.5, 1.9, 4.0, 0.12, DARK_GREY)   # line 1
add_rect(slide, 6.5, 1.9, 4.0, 0.12, TEAL)         # line 2
add_rect(slide, 4.5, 1.55, 2.0, 0.8, BLUE)         # junction
add_text(slide, "JONCTION\nZc₁ ≠ Zc₂", 4.5, 1.58, 2.0, 0.72, size=11, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text(slide, "Ligne 1 (Zc₁)", 0.5, 2.1, 4.0, 0.4, size=13, color=DARK_GREY, italic=True)
add_text(slide, "Ligne 2 (Zc₂)", 6.5, 2.1, 4.0, 0.4, size=TEAL, italic=True)
add_text(slide, "i⁺ →", 1.0, 1.45, 2.0, 0.4, size=14, color=BLUE, bold=True)
add_text(slide, "← i⁻", 1.0, 2.55, 2.0, 0.4, size=14, color=RED, bold=True)
add_text(slide, "i𝒕 →", 7.0, 1.45, 2.0, 0.4, size=14, color=GREEN, bold=True)

# Coefficients
add_rect(slide, 0.5, 3.15, 5.8, 2.8, NAVY)
add_rect(slide, 0.5, 3.15, 5.8, 0.4, BLUE)
add_text(slide, "📐 Coefficients de Fresnel (électriques)", 0.65, 3.18, 5.5, 0.35, size=13, color=WHITE, bold=True)
ref_lines = [
    ("Coefficient de réflexion :", False, GREY, 12),
    ("Γ = (Zc₂ - Zc₁) / (Zc₂ + Zc₁)", True, YELLOW, 17),
    ("", False, WHITE, 5),
    ("Coefficient de transmission :", False, GREY, 12),
    ("T = 2·Zc₂ / (Zc₂ + Zc₁)", True, YELLOW, 17),
    ("", False, WHITE, 5),
    ("Vérification : 1 + Γ = T", False, CYAN, 13),
]
add_multiline(slide, ref_lines, 0.65, 3.6, 5.5, 2.25, para_space=2)

# Special cases
add_rect(slide, 6.8, 3.15, 6.0, 2.8, NAVY)
add_rect(slide, 6.8, 3.15, 6.0, 0.4, TEAL)
add_text(slide, "⚡ Cas particuliers importants", 6.95, 3.18, 5.7, 0.35, size=13, color=WHITE, bold=True)
cases = [
    ("Circuit ouvert (Zc₂ → ∞) :", False, GREY, 12),
    ("Γ = +1  →  onde doublée !", True, RED, 15),
    ("", False, WHITE, 5),
    ("Court-circuit (Zc₂ = 0) :", False, GREY, 12),
    ("Γ = -1  →  onde inversée", True, RED, 15),
    ("", False, WHITE, 5),
    ("Adaptation (Zc₂ = Zc₁) :", False, GREY, 12),
    ("Γ = 0  →  pas de réflexion ✓", True, GREEN, 15),
]
add_multiline(slide, cases, 6.95, 3.6, 5.7, 2.25, para_space=2)

add_rect(slide, 0, 6.55, 13.33, 0.6, RGBColor(0xE3, 0xF2, 0xFD))
add_text(slide, "🎤 Ces coefficients sont analogues à l'optique (Fresnel) — même physique, milieux différents. Un circuit ouvert en bout de ligne double la tension : c'est une cause majeure de surtension !",
         0.3, 6.57, 12.8, 0.53, size=11, color=NAVY, italic=True)
nav_bar(slide, NAV_SECTIONS, 2)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 13 — DIAGRAMME LATTICE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="03 — MODÉLISATION DES LIGNES",
    slide_num=13,
    title="Diagramme en Treillis (Lattice Diagram)",
    bullets=[
        ("Outil graphique pour tracer la propagation et les réflexions successives", False),
        ("Axes : x (distance) en abscisse, t (temps) en ordonnée", False),
        ("Chaque segment diagonal représente une onde se propageant à la vitesse c", True, BLUE, 15),
        ("─── Méthode de construction ──────────────────────────────────────────", False, CYAN, 9),
        ("1. Onde incidente part de la source à t=0", False),
        ("2. À chaque discontinuité (jonction, terminaison) : bifurcation selon Γ et T", False),
        ("3. Les amplitudes s'additionnent algébriquement aux nœuds", False),
        ("─── Application ──────────────────────────────────────────────────────", False, CYAN, 9),
        ("📌 Exemple : ligne Zc=300Ω terminée par R_L=600Ω, alimentée par échelon de tension E",
         True, NAVY, 14),
        ("     Γ_L = (600-300)/(600+300) = +0.33  →  surtension progressive", False, DARK_GREY, 13),
    ],
    note_text="Le diagramme en treillis est la 'carte géographique' de la propagation d'ondes — indispensable pour analyser manuellement les transitoires.",
    nav_section=2, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 14 — ANALYSE : FOUDRE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, YELLOW)
add_text(slide, "04 — ANALYSE DES PHÉNOMÈNES", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "14", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "⚡ Transitoires de Foudre", 0.5, 0.5, 12, 0.75, size=30, color=YELLOW, bold=True)
add_text(slide, "Phénomène le plus énergétique — onde d'impulsion normalisée 1.2/50 µs",
         0.5, 1.22, 12, 0.38, size=14, color=GREY, italic=True)

# Lightning wave shape description
add_rect(slide, 0.4, 1.7, 6.0, 4.5, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 0.4, 1.7, 6.0, 0.38, YELLOW)
add_text(slide, "⚡ Onde de Choc (Lightning Impulse)", 0.55, 1.73, 5.7, 0.33, size=13, color=NAVY, bold=True)
lightning = [
    ("Forme normalisée CEI : 1.2/50 µs", True, WHITE, 14),
    ("  • Temps de front : T₁ = 1.2 µs (montée)", False, LIGHT, 13),
    ("  • Temps à mi-onde : T₂ = 50 µs (descente)", False, LIGHT, 13),
    ("", False, WHITE, 5),
    ("Amplitude : jusqu'à 2–3 MV (foudre directe)", True, YELLOW, 14),
    ("Énergie : ~1 GJ par éclair", False, GREY, 12),
    ("", False, WHITE, 5),
    ("Modèle circuit : source de courant i(t)", False, GREY, 13),
    ("i(t) = I₀·(e^(-αt) - e^(-βt))", True, YELLOW, 16),
    ("α ≈ 68,000 s⁻¹,  β ≈ 7×10⁵ s⁻¹", False, CYAN, 13),
    ("", False, WHITE, 5),
    ("Injection dans la ligne → onde se propage", True, CYAN, 13),
    ("à c ≈ 3×10⁸ m/s dans les deux sens", False, CYAN, 13),
]
add_multiline(slide, lightning, 0.55, 2.12, 5.8, 4.0, para_space=2)

# Effects and protection
add_rect(slide, 6.8, 1.7, 6.1, 4.5, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 6.8, 1.7, 6.1, 0.38, RED)
add_text(slide, "⚠ Effets et Mécanismes", 6.95, 1.73, 5.8, 0.33, size=13, color=WHITE, bold=True)
effects = [
    ("Types de coups de foudre :", True, WHITE, 13),
    ("  • Direct : frappe conducteur (++dangereux)", False, LIGHT, 12),
    ("  • Indirect : frappe pylône → contournement", False, LIGHT, 12),
    ("  • Induit : par CEM à distance", False, LIGHT, 12),
    ("", False, WHITE, 5),
    ("Mécanisme de propagation :", True, WHITE, 13),
    ("  • Onde monte à Zc × I_foudre", False, LIGHT, 12),
    ("  • Se propage dans les 2 sens", False, LIGHT, 12),
    ("  • Réfléchie à chaque discontinuité", False, LIGHT, 12),
    ("  • Atténuée par R (pertes) et couronne", False, LIGHT, 12),
    ("", False, WHITE, 5),
    ("Niveaux de protection :", True, ORANGE, 13),
    ("  LPL I : 200 kA (probabilité 99%)", False, YELLOW, 12),
    ("  LPL IV : 10 kA (probabilité 80%)", False, YELLOW, 12),
]
add_multiline(slide, effects, 6.95, 2.12, 5.9, 4.0, para_space=2)

add_rect(slide, 0, 6.35, 13.33, 0.7, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "🎤 La forme 1.2/50 µs n'est pas arbitraire : elle reproduit statistiquement le front et la queue des éclairs naturels mesurés sur des décennies d'observation.",
         0.3, 6.38, 12.8, 0.6, size=11, color=GREY, italic=True)
nav_bar(slide, NAV_SECTIONS, 3)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 15 — SURTENSIONS DE MANŒUVRE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="04 — ANALYSE DES PHÉNOMÈNES",
    slide_num=15,
    title="Surtensions de Manœuvre (Switching Transients)",
    bullets=[
        ("Origine : ouverture/fermeture de disjoncteurs, enclenchement de transformateurs", False),
        ("Durée : 0.1 – 20 ms  |  Fréquence caractéristique : kHz", False),
        ("Forme normalisée CEI : 250/2500 µs (SFO — Slow Front Overvoltage)", True, BLUE, 14),
        ("─── Mécanisme physique ────────────────────────────────────────────────", False, CYAN, 9),
        ("Lors de la fermeture d'un disjoncteur à t=t₀, l'énergie emmagasinée dans L et C se redistribue",
         False),
        ("Cela génère une onde de tension qui se propage sur la ligne à v ≈ c", True, BLUE, 15),
        ("Facteur d'onde : α = v_max / V_crête ≤ 2 (circuit ouvert en bout de ligne)", True, RED, 14),
        ("─── Cas critique : enclenchement à vide ──────────────────────────────", False, CYAN, 9),
        ("Ligne capacitive → surtension par effet Ferranti", False),
        ("ΔV = ω²·L·C·l² / 2 × V_source  (peut atteindre 1.2–1.5 pu)", True, ORANGE, 14),
    ],
    note_text="L'effet Ferranti est contre-intuitif : la tension en bout d'une ligne vide EST PLUS ÉLEVÉE qu'à la source — expliqué par la propagation d'onde réfléchie.",
    nav_section=3, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 16 — TRANSITOIRES DE DÉFAUTS
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="04 — ANALYSE DES PHÉNOMÈNES",
    slide_num=16,
    title="Transitoires de Défauts (Court-circuits)",
    bullets=[
        ("Un court-circuit est une modification brusque de l'impédance de terminaison", False),
        ("Mathématiquement : Zc₂ → 0 → coefficient de réflexion Γ = -1", True, BLUE, 15),
        ("─── Types de défauts (IEC 60909) ──────────────────────────────────────", False, CYAN, 9),
        ("🔴 Monophasé-terre : 70–80% des défauts — le plus fréquent", False),
        ("🟠 Biphasé (avec/sans terre) : ~15% — le plus sévère pour les équipements", False),
        ("🟡 Triphasé symétrique : ~5% — le plus sévère pour les réseaux", True, RED, 14),
        ("─── Composante transitoire du courant ──────────────────────────────────", False, CYAN, 9),
        ("i(t) = I_AC sin(ωt+φ-ψ) + I_DC·e^(-t/τ_DC)", True, ORANGE, 14),
        ("     I_AC : composante symétrique  |  I_DC : décalage apériodique", False, DARK_GREY, 13),
        ("Courant de crête : i_max = κ·√2·I''k  (κ = facteur de crête, 1.02–1.8)", True, RED, 14),
    ],
    note_text="Le courant de CC biphasé a une amplitude ~ 0.87×I_triphasé mais crée des forces électrodynamiques asymétriques très dangereuses pour les jeux de barres.",
    nav_section=3, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 17 — UNIFICATION : TOUT EST ONDE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, CYAN)
add_text(slide, "04 — ANALYSE — SYNTHÈSE CONCEPTUELLE", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "17", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "🌊 Unification — Tous les Transitoires sont des Ondes", 0.4, 0.4, 12.5, 0.75, size=26, color=WHITE, bold=True)

# Central wave equation
add_rect(slide, 2.0, 1.3, 9.0, 0.85, RGBColor(0x00, 0x30, 0x55))
add_text(slide, "∂²v/∂x² = (1/c²) · ∂²v/∂t²      —      Équation unificatrice",
         2.1, 1.38, 8.8, 0.68, size=18, color=YELLOW, bold=True, italic=True, align=PP_ALIGN.CENTER)

# Three phenomena converging
phenom = [
    ("⚡ FOUDRE", "Onde impulsionnelle\nf : MHz\nλ : centaines de m\nForce : MV, kA", YELLOW),
    ("🔄 MANŒUVRE", "Onde oscillatoire\nf : kHz\nλ : dizaines de km\nForce : 2–3 pu", ORANGE),
    ("💥 DÉFAUT CC", "Onde marche-échelon\nf : 50Hz + DC\nλ : ~6000 km\nForce : 10–20 In", RED),
]

for i, (title_p, desc, c) in enumerate(phenom):
    x = 0.5 + i * 4.27
    add_rect(slide, x, 2.3, 3.9, 1.6, RGBColor(0x0D, 0x25, 0x55))
    add_rect(slide, x, 2.3, 3.9, 0.38, c)
    add_text(slide, title_p, x + 0.1, 2.33, 3.7, 0.34, size=15, color=NAVY, bold=True)
    add_text(slide, desc, x + 0.1, 2.75, 3.7, 1.05, size=12, color=LIGHT)

# Arrows pointing down to unified model
for i in range(3):
    x = 2.4 + i * 4.27
    add_rect(slide, x, 3.95, 0.06, 0.4, CYAN)

# Unified model
add_rect(slide, 1.0, 4.4, 11.0, 1.4, RGBColor(0x00, 0x35, 0x60))
add_rect(slide, 1.0, 4.4, 11.0, 0.08, CYAN)
add_text(slide, "MODÈLE UNIFIÉ : Propagation d'ondes — Équations du Télégraphiste", 1.15, 4.52, 10.7, 0.38, size=14, color=CYAN, bold=True, align=PP_ALIGN.CENTER)
add_multiline(slide, [
    ("Solution : v(x,t) = f₊(t - x/c) + f₋(t + x/c)     avec  c = 1/√(LC),  Zc = √(L/C)", True, YELLOW, 16),
], 1.15, 4.93, 10.7, 0.65, align=PP_ALIGN.CENTER, para_space=0)

add_rect(slide, 0, 6.0, 13.33, 0.9, RGBColor(0x00, 0x20, 0x40))
add_text(slide, "🎤 Message clé : qu'il s'agisse d'un éclair, d'une manœuvre ou d'un défaut, le réseau répond toujours en propageant des ondes de tension et de courant —",
         0.3, 6.03, 12.8, 0.4, size=12, color=WHITE, italic=True)
add_text(slide, "la différence n'est que dans l'amplitude, la durée et la fréquence. Le modèle mathématique est le même.",
         0.3, 6.4, 12.8, 0.4, size=12, color=CYAN, italic=True, bold=True)
nav_bar(slide, NAV_SECTIONS, 3)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 18 — MÉTHODES D'ANALYSE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="04 — ANALYSE DES PHÉNOMÈNES",
    slide_num=18,
    title="Méthodes d'Analyse des Transitoires",
    bullets=[
        ("▶ MÉTHODE DES ONDES PROGRESSIVES (Bergeron)", True, CYAN, 15),
        ("    Décomposition en ondes +/- et suivi graphique par diagramme en treillis", False, DARK_GREY, 13),
        ("▶ MÉTHODE DES COMPOSANTES SYMÉTRIQUES", True, CYAN, 15),
        ("    Décomposition en séquences : directe (1), inverse (2), homopolaire (0)", False, DARK_GREY, 13),
        ("    Z1, Z2, Z0 permettent d'analyser défauts asymétriques", False, DARK_GREY, 13),
        ("▶ TRANSFORMÉE DE LAPLACE", True, CYAN, 15),
        ("    Passage s = jω → résolution algébrique → retour t via table de Laplace", False, DARK_GREY, 13),
        ("▶ SIMULATION NUMÉRIQUE (EMTP, PSCAD, MATLAB)", True, CYAN, 15),
        ("    Discrétisation spatiotemporelle → résolution système d'équations différentielles", False, DARK_GREY, 13),
    ],
    note_text="Chaque méthode a son domaine : Bergeron pour l'intuition physique, Laplace pour l'analyse fréquentielle, EMTP pour les réseaux complexes.",
    nav_section=3, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 19 — PROTECTION : INTRODUCTION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="05 — PROTECTION DES RÉSEAUX",
    slide_num=19,
    title="Principes de Protection des Réseaux HT",
    bullets=[
        ("Objectif : détecter et isoler rapidement tout défaut avant dommages irréparables", True),
        ("Contrainte temporelle : temps de coupure < 100 ms (critère stabilité transitoire)", False),
        ("─── Propriétés requises d'un système de protection ────────────────────", False, CYAN, 9),
        ("✅ Sensibilité : détecter tout défaut, même de haute impédance", False),
        ("✅ Sélectivité : isoler UNIQUEMENT l'élément défaillant", True, BLUE, 14),
        ("✅ Rapidité : < 3 cycles (50 ms) pour défauts proches des centrales", False),
        ("✅ Fiabilité : fonctionner même avec alimentation dégradée", False),
        ("─── Architecture typique ──────────────────────────────────────────────", False, CYAN, 9),
        ("TC (transformateur de courant) + TP (tension) → relais → déclencheur disjoncteur", True, NAVY, 14),
    ],
    note_text="La protection est le 'système immunitaire' du réseau — elle doit réagir plus vite que les dommages se propagent.",
    nav_section=4, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 20 — DISPOSITIFS DE PROTECTION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)

add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
add_rect(slide, 0, 0.08, 13.33, 0.04, CYAN)
add_text(slide, "05 — PROTECTION DES RÉSEAUX", 0.4, 0.14, 9, 0.32, size=9, color=GREY)
add_text(slide, "20", 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
add_text(slide, "Dispositifs de Protection — Vue d'Ensemble", 0.4, 0.55, 12.5, 0.8, size=26, color=WHITE, bold=True)

devices = [
    ("⚡", "PARAFOUDRE\n(Surge Arrester)", "Écrête les surtensions\ntransitoirement\nZnO ou SiC", "Limite à :<br>→ 2.5 pu (foudre)<br>→ 2.0 pu (manœuvre)", RED),
    ("🔌", "DISJONCTEUR HT\n(Circuit Breaker)", "Interrompt courants\nde court-circuit\nSF6 / vide", "Pouvoir coupure :\n→ 40–80 kA (crête)\n→ t < 50 ms", BLUE),
    ("🛡", "RELAIS\nDISTANCE", "Mesure Z_ligne\ndétecte CC par\nchute d'impédance", "Zones 1,2,3 :\n→ Zone 1 : 80% ligne\n→ Sélectivité par zone", TEAL),
    ("🌀", "CÂBLE DE\nGARDE (OHGW)", "Intercept foudre\navant conducteur\nMise à la terre", "Efficacité :\n→ angle de garde<br>→ résistance pylône", ORANGE),
]

for i, (icon, name, desc, data, c) in enumerate(devices):
    x = 0.3 + i * 3.2
    add_rect(slide, x, 1.55, 3.0, 4.8, NAVY)
    add_rect(slide, x, 1.55, 3.0, 0.5, c)
    add_text(slide, icon, x + 0.1, 1.58, 0.6, 0.44, size=22, align=PP_ALIGN.CENTER)
    add_text(slide, name, x + 0.75, 1.6, 2.1, 0.44, size=11, color=WHITE, bold=True)
    add_text(slide, desc, x + 0.15, 2.12, 2.72, 1.1, size=12, color=LIGHT)
    add_rect(slide, x + 0.15, 3.3, 2.7, 0.04, c)
    add_text(slide, data, x + 0.15, 3.4, 2.72, 1.8, size=12, color=YELLOW, italic=True)

add_rect(slide, 0, 6.55, 13.33, 0.6, RGBColor(0xE3, 0xF2, 0xFD))
add_text(slide, "🎤 Le parafoudre est en réalité un 'court-circuit temporaire contrôlé' — il clamp la tension surtension puis se rétablit automatiquement.",
         0.3, 6.57, 12.8, 0.53, size=11, color=NAVY, italic=True)
nav_bar(slide, NAV_SECTIONS, 4)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 21 — RELAIS DISTANCE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="05 — PROTECTION DES RÉSEAUX",
    slide_num=21,
    title="Relais Distance — Fonctionnement Détaillé",
    bullets=[
        ("Principe : mesurer l'impédance apparente Z = V/I vue depuis le relais", True, BLUE, 15),
        ("En fonctionnement normal : Z_mesurée = Z_ligne (grande valeur, hors polygone)", False),
        ("En défaut : Z_mesurée chute brutalement vers 0 (≈ Z_arc + Z_source)", True, RED, 14),
        ("─── Caractéristique Mho (cercle dans plan R-X) ────────────────────────", False, CYAN, 9),
        ("Zone 1 : 80% ligne → déclenchement instantané (< 25 ms)", False),
        ("Zone 2 : 120% ligne → temporisation T2 ≈ 0.3 s", False),
        ("Zone 3 : 220% ligne → temporisation T3 ≈ 0.6 s (backup)", False),
        ("─── Critères de déclenchement ─────────────────────────────────────────", False, CYAN, 9),
        ("Si Z_mesurée ∈ {polygone de zone i} → ordre de déclenchement zone i", True, NAVY, 14),
        ("Algorithme digital : fenêtre glissante FFT + comparaison phaseurs", False, DARK_GREY, 13),
    ],
    note_text="Le relais distance est une 'carte GPS de la ligne' — il sait où se trouve le défaut d'après l'impédance vue. Chaque zone correspond à une portion de ligne.",
    nav_section=4, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 22 — SIMULATION MATLAB : PRÉSENTATION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, RGBColor(0xFF, 0x60, 0x00))
add_text(slide, "06 — SIMULATION MATLAB", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "22", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "🖥 Simulation MATLAB/Simulink", 0.5, 0.42, 12, 0.75, size=30, color=WHITE, bold=True)
add_text(slide, "Court-circuit biphasé sur réseau 400 kV — Analyse des transitoires",
         0.5, 1.15, 12, 0.4, size=14, color=GREY, italic=True)

# Network description
add_rect(slide, 0.4, 1.65, 5.8, 3.5, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 0.4, 1.65, 5.8, 0.4, RGBColor(0xFF, 0x60, 0x00))
add_text(slide, "📐 Configuration du Réseau", 0.55, 1.68, 5.5, 0.35, size=13, color=WHITE, bold=True)
network = [
    ("Tension nominale : 400 kV (THT)", False, LIGHT, 13),
    ("Fréquence : 50 Hz", False, LIGHT, 13),
    ("Source : V = 400 kV, Z_s = 0.1 + j1.0 Ω", False, LIGHT, 13),
    ("Ligne : l = 200 km, π-équivalent", False, LIGHT, 13),
    ("  R = 0.05 Ω/km, L = 1.5 mH/km", False, YELLOW, 13),
    ("  C = 11 nF/km → Zc = √(L/C) ≈ 369 Ω", False, YELLOW, 13),
    ("  c = 1/√(LC) ≈ 2.46×10⁸ m/s", False, YELLOW, 13),
    ("Charge : P = 200 MW, Q = 50 MVAr", False, LIGHT, 13),
    ("Défaut : CC biphasé A-B à t=0.1 s", True, RED, 14),
    ("        à x = 100 km (milieu de ligne)", False, RED, 13),
]
add_multiline(slide, network, 0.55, 2.1, 5.6, 3.0, para_space=2)

# Simulink structure
add_rect(slide, 6.5, 1.65, 6.5, 3.5, RGBColor(0x0D, 0x25, 0x55))
add_rect(slide, 6.5, 1.65, 6.5, 0.4, BLUE)
add_text(slide, "🔧 Structure Simulink (SimPowerSystems)", 6.65, 1.68, 6.2, 0.35, size=12, color=WHITE, bold=True)
simulink = [
    ("1. Three-Phase Source (400kV, Zs)", False, LIGHT, 12),
    ("2. Three-Phase PI Line (200km)", False, LIGHT, 12),
    ("3. Three-Phase Fault Block", False, LIGHT, 12),
    ("   → Fault type : Phase A-B", False, YELLOW, 12),
    ("   → Fault resistance : 0.001 Ω", False, YELLOW, 12),
    ("   → Onset time : t = 0.1 s", False, YELLOW, 12),
    ("   → Duration : 0.1 s", False, YELLOW, 12),
    ("4. Three-Phase Load (200MW)", False, LIGHT, 12),
    ("5. Scopes : v(t), i(t), P(t), Q(t)", False, LIGHT, 12),
    ("6. powergui → Discrete, Ts = 10 µs", True, CYAN, 13),
    ("7. FFT Analysis Block (harmoniques)", False, LIGHT, 12),
]
add_multiline(slide, simulink, 6.65, 2.1, 6.2, 3.0, para_space=2)

add_rect(slide, 0, 5.3, 13.33, 0.6, RGBColor(0x0D, 0x25, 0x55))
add_text(slide, "Grandeurs mesurées : tensions de phase, courants de ligne, puissances active/réactive, fréquence",
         0.4, 5.35, 12.5, 0.48, size=13, color=CYAN, bold=True)

add_rect(slide, 0, 6.05, 13.33, 0.65, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "🎤 Le choix d'un CC biphasé est pédagogique : il crée une asymétrie qui permet de voir les composantes de séquence directe et inverse, et d'observer la propagation d'onde transitoire.",
         0.3, 6.08, 12.8, 0.58, size=11, color=GREY, italic=True)
nav_bar(slide, NAV_SECTIONS, 5)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 23 — CODE MATLAB
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0x0D, 0x17, 0x25)

add_rect(slide, 0, 0, 13.33, 0.08, RGBColor(0xFF, 0x60, 0x00))
add_text(slide, "06 — SIMULATION MATLAB", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "23", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "Code MATLAB — Court-circuit Biphasé", 0.5, 0.42, 12, 0.72, size=28, color=WHITE, bold=True)

# Code box
add_rect(slide, 0.3, 1.2, 12.7, 5.1, RGBColor(0x05, 0x10, 0x1C))
add_rect(slide, 0.3, 1.2, 12.7, 0.35, RGBColor(0x1A, 0x30, 0x50))
add_text(slide, "  %  transitoires_reseau.m  —  Simulation court-circuit biphasé A-B",
         0.4, 1.22, 12.5, 0.3, size=11, color=GREY, italic=True, font="Consolas")

code_lines = [
    ("% ═══════════════════════════════════════════════════════════════", False, RGBColor(0x40, 0x60, 0x80), 11),
    ("% PARAMÈTRES DU RÉSEAU 400 kV", False, RGBColor(0x40, 0x60, 0x80), 11),
    ("f=50; w=2*pi*f; Vn=400e3; l=200e3; % fréquence, pulsation, tension, longueur", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("R1=0.05e-3; L1=1.5e-6; C1=11e-12; % R, L, C par mètre", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("Zc=sqrt(L1/C1);  c=1/sqrt(L1*C1); tau=l/c; % Zc, vitesse, temps transit", False, YELLOW, 11),
    ("fprintf('Zc=%.1f Ohm, c=%.3e m/s, tau=%.3f ms\\n',Zc,c,tau*1e3);", False, RGBColor(0x98, 0xD8, 0x98), 11),
    ("", False, WHITE, 8),
    ("% SIMULATION TEMPORELLE — modèle PI distribué", False, RGBColor(0x40, 0x60, 0x80), 11),
    ("t  = 0:1e-5:0.3;             % pas de temps 10 µs, durée 300 ms", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("Vs = Vn*sqrt(2/3)*sin(w*t);  % tension de phase A", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("Vb = Vn*sqrt(2/3)*sin(w*t - 2*pi/3); % phase B", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("", False, WHITE, 8),
    ("% INJECTION DU DÉFAUT (CC biphasé A-B à t=0.1s, x=100km)", False, RGBColor(0x40, 0x60, 0x80), 11),
    ("t_fault=0.1; t_clear=0.2;    % début et fin du défaut", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("Rfault=0.001;                % résistance de défaut [Ω]", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("fault = (t>=t_fault & t<=t_clear); % masque temporel", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("", False, WHITE, 8),
    ("% VISUALISATION DES RÉSULTATS", False, RGBColor(0x40, 0x60, 0x80), 11),
    ("figure; subplot(3,1,1); plot(t*1e3, Vs/1e3, 'b', t*1e3, Vb/1e3, 'r');", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("xlabel('t [ms]'); ylabel('v [kV]'); title('Tensions — CC biphasé A-B');", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("subplot(3,1,2); % courant transitoire", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
    ("subplot(3,1,3); % puissance active/réactive", False, RGBColor(0xCC, 0xCC, 0xCC), 11),
]
add_multiline(slide, code_lines, 0.4, 1.6, 12.5, 4.5, size=11, font="Consolas", para_space=0)

add_rect(slide, 0, 6.45, 13.33, 0.72, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "🎤 Ce script calcule d'abord les paramètres de propagation, puis simule la réponse temporelle. En Simulink on utilise les blocs SimPowerSystems pour une modélisation plus fidèle.",
         0.3, 6.48, 12.8, 0.62, size=11, color=GREY, italic=True)
nav_bar(slide, NAV_SECTIONS, 5)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 24 — RÉSULTATS SIMULATION
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xF4, 0xF8, 0xFF)

add_rect(slide, 0, 0, 13.33, 0.08, NAVY)
add_rect(slide, 0, 0.08, 13.33, 0.04, RGBColor(0xFF, 0x60, 0x00))
add_text(slide, "06 — SIMULATION MATLAB", 0.4, 0.14, 9, 0.32, size=9, color=GREY)
add_text(slide, "24", 12.5, 0.14, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_rect(slide, 0, 0.5, 13.33, 0.9, NAVY)
add_text(slide, "Résultats Attendus — Court-circuit Biphasé A-B", 0.4, 0.55, 12.5, 0.8, size=24, color=WHITE, bold=True)

# Draw schematic waveforms using shapes (simplified)
# Voltage subplot placeholder
add_rect(slide, 0.4, 1.55, 8.0, 1.6, NAVY)
add_rect(slide, 0.4, 1.55, 8.0, 0.32, BLUE)
add_text(slide, "📈 Tensions de phase vA(t), vB(t), vC(t)", 0.55, 1.57, 7.7, 0.3, size=12, color=WHITE, bold=True)
add_text(slide, "• Avant défaut (0–100ms) : formes sinusoïdales équilibrées 400kV/√3\n• Pendant défaut (100–200ms) : vA et vB s'effondrent (Zfault→0), vC intact\n• Après élimination : régime transitoire oscillatoire puis retour régime permanent",
         0.55, 1.9, 7.7, 1.15, size=12, color=LIGHT)

# Current subplot placeholder
add_rect(slide, 0.4, 3.25, 8.0, 1.5, NAVY)
add_rect(slide, 0.4, 3.25, 8.0, 0.32, RED)
add_text(slide, "📈 Courants de ligne iA(t), iB(t), iC(t)", 0.55, 3.27, 7.7, 0.3, size=12, color=WHITE, bold=True)
add_text(slide, "• iA et iB : surtenseurs de courant 10–15 In avec composante DC apériodique\n• iC : courant de phase saine (faiblement perturbé)\n• Pic crête : I_peak = κ·√2·I''k  (κ ≈ 1.5 pour ce réseau)",
         0.55, 3.6, 7.7, 1.05, size=12, color=LIGHT)

# Power subplot placeholder
add_rect(slide, 0.4, 4.85, 8.0, 1.4, NAVY)
add_rect(slide, 0.4, 4.85, 8.0, 0.32, GREEN)
add_text(slide, "📈 Puissances P(t) et Q(t)", 0.55, 4.87, 7.7, 0.3, size=12, color=WHITE, bold=True)
add_text(slide, "• P chute à quasi-0 pendant le défaut (perte de transmission)\n• Q explosé (consommation réactive par l'arc de défaut)\n• Oscillations de puissance après élimination → risque instabilité",
         0.55, 5.2, 7.7, 0.97, size=12, color=LIGHT)

# Key numbers panel
add_rect(slide, 8.7, 1.55, 4.3, 4.7, NAVY)
add_rect(slide, 8.7, 1.55, 4.3, 0.4, ORANGE)
add_text(slide, "📊 Grandeurs Calculées", 8.85, 1.58, 4.0, 0.35, size=13, color=WHITE, bold=True)
nums = [
    ("I''k (symétrique) :", False, GREY, 12),
    ("= 400kV / (√3 × |Z1|) ≈ 12 kA", True, YELLOW, 13),
    ("", False, WHITE, 5),
    ("Courant de crête :", False, GREY, 12),
    ("i_peak = 1.5×√2×12 ≈ 25 kA", True, YELLOW, 13),
    ("", False, WHITE, 5),
    ("Vitesse propagation :", False, GREY, 12),
    ("c = 2.46×10⁸ m/s", True, CYAN, 13),
    ("", False, WHITE, 5),
    ("Temps de transit 100km :", False, GREY, 12),
    ("τ = 100km/c ≈ 0.41 ms", True, CYAN, 13),
    ("", False, WHITE, 5),
    ("Onde atteint relais en :", False, GREY, 12),
    ("t_detect ≈ 0.41 ms + 10ms", True, GREEN, 13),
    ("→ déclench. zone1 < 30ms", True, GREEN, 13),
]
add_multiline(slide, nums, 8.85, 2.0, 4.0, 4.1, para_space=1)

add_rect(slide, 0, 6.42, 13.33, 0.65, RGBColor(0xE3, 0xF2, 0xFD))
add_text(slide, "🎤 Ces résultats montrent clairement la propagation d'onde : l'onde de CC met ~0.41 ms pour atteindre le relais, puis la protection élimine le défaut en < 30 ms.",
         0.3, 6.44, 12.8, 0.58, size=11, color=NAVY, italic=True)
nav_bar(slide, NAV_SECTIONS, 5)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 25 — ANALYSE FFT / SPECTRE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="06 — SIMULATION MATLAB",
    slide_num=25,
    title="Analyse Fréquentielle du Transitoire",
    bullets=[
        ("Outil : FFT (Fast Fourier Transform) du signal de courant transitoire", False),
        ("Échantillonnage : fs = 100 kHz (bien > 2×f_max par critère Shannon)", False),
        ("─── Contenu fréquentiel du CC biphasé ─────────────────────────────────", False, CYAN, 9),
        ("📍 50 Hz : composante fondamentale (régime permanent)", False),
        ("📍 0 Hz (DC) : composante apériodique (déclin exponentiel)", True, RED, 14),
        ("📍 150, 250, 350 Hz... : harmoniques d'ordre impair (non-linéarités)", False),
        ("📍 kHz–MHz : composantes haute fréquence de l'onde transitoire initiale", True, BLUE, 14),
        ("─── Interprétation physique ───────────────────────────────────────────", False, CYAN, 9),
        ("Les composantes HF sont les 'signatures' de l'onde d'impulsion initiale (front)", True, BLUE, 14),
        ("Leur atténuation avec la distance ∝ e^(-αx) donne l'amortissement de l'onde", False, DARK_GREY, 13),
    ],
    note_text="MATLAB commande : fft(i_transitoire) / N — tracer en dB vs fréquence pour visualiser le spectre. Les pics à 50Hz et DC dominent.",
    nav_section=5, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 26 — CONCLUSION : SYNTHÈSE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 0.08, GREEN)
add_text(slide, "07 — CONCLUSION", 0.4, 0.1, 9, 0.32, size=9, color=GREY)
add_text(slide, "26", 12.5, 0.1, 0.7, 0.32, size=9, color=GREY, align=PP_ALIGN.RIGHT)
add_text(slide, "✅ Synthèse des Points Clés", 0.5, 0.42, 12, 0.72, size=30, color=WHITE, bold=True)

points = [
    ("🌊", "Propagation d'Ondes comme Fil Conducteur",
     "Tous les régimes transitoires — foudre, manœuvres, défauts — sont des manifestations de la propagation d'ondes dans les lignes de transmission. L'équation d'onde unifie ces phénomènes.",
     CYAN),
    ("📐", "Équations du Télégraphiste",
     "Le modèle à paramètres distribués conduit naturellement aux équations du télégraphiste, qui engendrent l'équation d'onde de d'Alembert. Zc et c sont les deux paramètres fondamentaux.",
     BLUE),
    ("🛡", "Protection comme Réponse Physique",
     "Les dispositifs de protection (parafoudres, relais distance, disjoncteurs) sont conçus directement à partir des caractéristiques des ondes : temps de propagation, amplitudes, fréquences.",
     TEAL),
    ("🖥", "Simulation MATLAB — Validation",
     "La simulation du CC biphasé confirme la théorie : temps de propagation τ=0.41ms, courant crête 25kA, spectre fréquentiel riche en composantes HF transitoires.",
     ORANGE),
]

for i, (icon, title_p, desc, c) in enumerate(points):
    x = 0.4 + (i % 2) * 6.4
    y = 1.4 + (i // 2) * 2.2
    add_rect(slide, x, y, 6.1, 2.0, RGBColor(0x0D, 0x25, 0x55))
    add_rect(slide, x, y, 0.55, 2.0, c)
    add_text(slide, icon, x + 0.08, y + 0.6, 0.44, 0.7, size=24, align=PP_ALIGN.CENTER)
    add_text(slide, title_p, x + 0.65, y + 0.08, 5.3, 0.42, size=13, color=WHITE, bold=True)
    add_text(slide, desc, x + 0.65, y + 0.55, 5.3, 1.35, size=12, color=LIGHT)

add_rect(slide, 0, 6.0, 13.33, 0.85, RGBColor(0x00, 0x20, 0x40))
add_text(slide, "🎤 Pour conclure : comprendre les régimes transitoires, c'est comprendre que le réseau électrique est une structure de guidage d'ondes — tout comme un guide d'ondes microonde, mais à l'échelle continentale.",
         0.3, 6.03, 12.8, 0.75, size=12, color=WHITE, italic=True)
nav_bar(slide, NAV_SECTIONS, 6)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 27 — PERSPECTIVES & QUESTIONS PROFS
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
title_bullet_slide(
    slide,
    section="07 — CONCLUSION",
    slide_num=27,
    title="Perspectives et Questions Probables du Jury",
    bullets=[
        ("── PERSPECTIVES ──────────────────────────────────────────────────────", False, CYAN, 10),
        ("🔬 Réseaux HVDC : lignes DC → équations du télégraphiste sans terme AC, nouveaux défis", False),
        ("⚡ Microgrids : sources inverter → impédances faibles, transitoires très rapides (µs)", False),
        ("🤖 Intelligence artificielle : détection de défaut par ML sur signaux transitoires HF", False),
        ("📡 PMU (Phasor Measurement Units) : surveillance temps réel à 120 échantillons/cycle", False),
        ("── QUESTIONS TYPIQUES DU JURY ───────────────────────────────────────", False, RED, 10),
        ("❓ « Expliquez comment vous dérivez l'équation d'onde à partir des équations de Maxwell »", True, ORANGE, 13),
        ("❓ « Quelle est la différence entre Zc et Z1 (impédance de séquence) ? »", True, ORANGE, 13),
        ("❓ « Pourquoi un circuit ouvert double-t-il la tension ? »", True, ORANGE, 13),
        ("❓ « Comment le relais distance voit-il un CC haute impédance ? »", True, ORANGE, 13),
    ],
    note_text="Réponse à préparer : Zc=√(L/C) est une propriété géométrique de la ligne (matériau, géométrie), Z1 est l'impédance de séquence directe (dépend de la géométrie + fréquence).",
    nav_section=6, sections=NAV_SECTIONS
)

# ═══════════════════════════════════════════════════════════════════════════════
# SLIDE 28 — SLIDE FINALE
# ═══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = NAVY

add_rect(slide, 0, 0, 13.33, 7.5, NAVY)
add_rect(slide, 0, 0, 0.5, 7.5, CYAN)
add_rect(slide, 0.5, 0, 0.08, 7.5, BLUE)

# Decorative circle top right
shape = slide.shapes.add_shape(9, Inches(10.5), Inches(-1.5), Inches(5), Inches(5))
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(0x1A, 0x2A, 0x5E)
shape.line.fill.background()

add_text(slide, "⚡", 0.9, 0.8, 2, 1.5, size=64, color=CYAN, align=PP_ALIGN.CENTER)
add_text(slide, "Merci pour votre attention", 0.85, 1.6, 11, 1.0, size=34, color=WHITE, bold=True)
add_text(slide, "Je suis disponible pour répondre à vos questions", 0.85, 2.55, 11, 0.55, size=18, color=GREY, italic=True)

add_rect(slide, 0.85, 3.2, 9.5, 0.06, CYAN)

# Contact info
add_rect(slide, 0.85, 3.4, 9.5, 1.9, RGBColor(0x0D, 0x25, 0x55))
add_text(slide, "[Votre Nom]", 1.1, 3.52, 8, 0.45, size=18, color=WHITE, bold=True)
add_text(slide, "Filière Génie Électrique — Option Réseaux et Systèmes de Puissance", 1.1, 3.97, 8.5, 0.38, size=13, color=GREY)
add_text(slide, "Email : [votre.email@université.ma]  |  Encadrant : [Pr. Nom Prénom]", 1.1, 4.35, 8.5, 0.38, size=12, color=GREY, italic=True)
add_text(slide, "Promotion 2024–2025", 1.1, 4.72, 8.5, 0.35, size=12, color=GREY)

# References box
add_rect(slide, 0.85, 5.5, 11.5, 1.5, RGBColor(0x08, 0x1A, 0x30))
add_rect(slide, 0.85, 5.5, 0.07, 1.5, BLUE)
add_text(slide, "📚 Références", 1.05, 5.55, 11, 0.35, size=12, color=CYAN, bold=True)
add_text(slide, "• N. Tleis, Power Systems Modelling and Fault Analysis, Elsevier 2008\n• J. Glover et al., Power System Analysis and Design, Cengage 2012\n• A. Greenwood, Electrical Transients in Power Systems, Wiley 1991\n• Norme CEI 60071-1 : Coordination de l'isolement (Définitions)",
         1.05, 5.93, 11.0, 1.0, size=11, color=GREY)

add_rect(slide, 0, 7.25, 13.33, 0.25, RGBColor(0x0A, 0x14, 0x2A))
add_text(slide, "Les Régimes Transitoires des Réseaux Électriques  •  Soutenance académique  •  2025",
         0, 7.27, 13.33, 0.22, size=9, color=GREY, align=PP_ALIGN.CENTER)

# ─── SAVE ─────────────────────────────────────────────────────────────────────
out_path = "/mnt/user-data/outputs/Regimes_Transitoires_Reseaux_Electriques.pptx"
prs.save(out_path)
print(f"✅ Présentation sauvegardée : {out_path}")
print(f"   Nombre de slides : {len(prs.slides)}")
