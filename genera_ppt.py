"""
Genera la presentazione di Educazione Civica per la maturità.
Tema unificante: la cittadinanza dell'oggi e del domani come dialogo
fra Costituzione, mondo digitale e sviluppo sostenibile.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR


# ---------- Palette (ispirata al mockup fornito) ----------
BG          = RGBColor(0x0B, 0x12, 0x1F)   # blu notte
PANEL       = RGBColor(0x12, 0x1B, 0x2D)   # pannello scuro
PANEL_2     = RGBColor(0x18, 0x24, 0x3A)
WHITE       = RGBColor(0xF4, 0xF6, 0xFB)
MUTED       = RGBColor(0xA9, 0xB4, 0xC7)
BLUE        = RGBColor(0x4F, 0x8BFF & 0xFF, 0xFF)  # placeholder, sovrascritto sotto
BLUE        = RGBColor(0x4F, 0x8B, 0xFF)
GREEN       = RGBColor(0x2E, 0xD9, 0x8F)
ORANGE      = RGBColor(0xFF, 0x9F, 0x43)
PURPLE      = RGBColor(0xB8, 0x8B, 0xFF)
RED         = RGBColor(0xFF, 0x6B, 0x6B)


# ---------- Setup presentazione 16:9 ----------
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


# ---------- Helpers ----------
def add_bg(slide, color=BG):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    bg.line.fill.background()
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.shadow.inherit = False
    return bg


def add_text(slide, x, y, w, h, text, *, size=18, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font="Calibri"):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(0)
    tf.margin_top = tf.margin_bottom = Emu(0)
    tf.vertical_anchor = anchor
    lines = text.split("\n") if isinstance(text, str) else text
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.name = font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def add_card(slide, x, y, w, h, fill=PANEL, border=None, border_w=1.0):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    card.adjustments[0] = 0.06
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    if border is None:
        card.line.fill.background()
    else:
        card.line.color.rgb = border
        card.line.width = Pt(border_w)
    card.shadow.inherit = False
    return card


def add_accent_bar(slide, x, y, h, color, w=Emu(45000)):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    bar.shadow.inherit = False
    return bar


def title_with_underline(slide, text, color_under=GREEN, x=Inches(0.7), y=Inches(0.4)):
    add_text(slide, x, y, Inches(12), Inches(0.9), text,
             size=40, bold=True, color=WHITE)
    underline = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, x, y + Inches(0.95), Inches(1.6), Emu(50000)
    )
    underline.fill.solid()
    underline.fill.fore_color.rgb = color_under
    underline.line.fill.background()
    underline.shadow.inherit = False


def small_label(slide, x, y, text, color):
    add_text(slide, x, y, Inches(4), Inches(0.3), text,
             size=11, bold=True, color=color)


# ---------- SLIDE 1 — Copertina ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)

add_text(s, Inches(0.8), Inches(0.6), Inches(6), Inches(0.4),
         "ESAME DI STATO  ·  EDUCAZIONE CIVICA", size=12, bold=True, color=GREEN)

add_text(s, Inches(0.8), Inches(2.0), Inches(11.7), Inches(1.6),
         "Cittadini di oggi\ne di domani", size=60, bold=True, color=WHITE)

# Linea decorativa
line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                          Inches(0.8), Inches(4.4), Inches(2.2), Emu(60000))
line.fill.solid(); line.fill.fore_color.rgb = GREEN; line.line.fill.background()
line.shadow.inherit = False

add_text(s, Inches(0.8), Inches(4.6), Inches(11.7), Inches(0.6),
         "Costituzione, mondo digitale e sviluppo sostenibile",
         size=22, color=MUTED)

add_text(s, Inches(0.8), Inches(6.6), Inches(11.7), Inches(0.4),
         "Percorso pluridisciplinare  ·  A.S. 2025/2026",
         size=12, color=MUTED)


# ---------- SLIDE 2 — Le tre macro aree ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Le Tre Macro Aree", color_under=GREEN)

card_y = Inches(1.8)
card_h = Inches(5.1)
card_w = Inches(3.95)
gap    = Inches(0.25)
left0  = Inches(0.7)

aree = [
    ("Macro Area 1", "Costituzione",        BLUE,
     [("Scienze",  "Bioetica e la Costituzione"),
      ("Storia",   "La Costituzione")]),
    ("Macro Area 2", "Competenze\nDigitali", GREEN,
     [("Latino",   "Dall'Agorà all'Algoritmo"),
      ("Italiano", "Digitale è Reale"),
      ("Inglese",  "Il Vaticano e l'AI")]),
    ("Macro Area 3", "Sviluppo\nSostenibile", ORANGE,
     [("Fisica",            "Le Biotecnologie (Fulmini)"),
      ("Educazione Fisica", "Lo Sport ti Sblocca")]),
]

for i, (etich, titolo, col, items) in enumerate(aree):
    x = left0 + i * (card_w + gap)
    add_card(s, x, card_y, card_w, card_h, fill=PANEL, border=col, border_w=1.25)

    add_text(s, x + Inches(0.35), card_y + Inches(0.35), card_w - Inches(0.7),
             Inches(0.35), etich, size=11, bold=True, color=col)

    add_text(s, x + Inches(0.35), card_y + Inches(0.65), card_w - Inches(0.7),
             Inches(1.2), titolo, size=28, bold=True, color=WHITE)

    # Sottocard materie
    sub_y = card_y + Inches(2.1)
    for j, (mat, sotto) in enumerate(items):
        sx = x + Inches(0.35)
        sw = card_w - Inches(0.7)
        sh = Inches(0.78)
        sy = sub_y + j * (sh + Inches(0.12))
        add_card(s, sx, sy, sw, sh, fill=PANEL_2)
        add_accent_bar(s, sx, sy + Inches(0.1), Inches(0.58), col)
        add_text(s, sx + Inches(0.25), sy + Inches(0.08), sw - Inches(0.3),
                 Inches(0.32), mat, size=14, bold=True, color=col)
        add_text(s, sx + Inches(0.25), sy + Inches(0.4), sw - Inches(0.3),
                 Inches(0.32), sotto, size=11, color=MUTED)


# ---------- SLIDE 3 — Apertura: la Costituzione ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Il punto di partenza: la Costituzione", color_under=BLUE)

add_text(s, Inches(0.7), Inches(1.9), Inches(7.2), Inches(0.6),
         "«La sovranità appartiene al popolo»", size=22, bold=True, color=WHITE)
add_text(s, Inches(0.7), Inches(2.5), Inches(7.2), Inches(0.5),
         "Art. 1 — Costituzione della Repubblica Italiana",
         size=12, color=MUTED)

add_text(s, Inches(0.7), Inches(3.4), Inches(7.2), Inches(3.5),
         "Nata dalla Resistenza, scritta nel 1948, la Costituzione\n"
         "è il patto che tiene insieme una comunità.\n\n"
         "I suoi principi — dignità, uguaglianza, libertà,\n"
         "responsabilità — non sono cornice del passato:\n"
         "sono la bussola con cui leggere il presente.",
         size=18, color=WHITE)

# Card laterale con i principi fondamentali
cx, cy, cw, ch = Inches(8.4), Inches(1.9), Inches(4.2), Inches(5.0)
add_card(s, cx, cy, cw, ch, fill=PANEL, border=BLUE, border_w=1.25)
add_text(s, cx + Inches(0.4), cy + Inches(0.35), cw - Inches(0.8), Inches(0.4),
         "I PRINCIPI FONDAMENTALI", size=11, bold=True, color=BLUE)

principi = [
    ("Art. 2",  "Diritti inviolabili"),
    ("Art. 3",  "Pari dignità sociale"),
    ("Art. 9",  "Cultura, ricerca, ambiente"),
    ("Art. 21", "Libertà di pensiero"),
    ("Art. 32", "Diritto alla salute"),
]
for i, (a, t) in enumerate(principi):
    yy = cy + Inches(0.95) + i * Inches(0.78)
    add_text(s, cx + Inches(0.4), yy, Inches(1.0), Inches(0.4),
             a, size=15, bold=True, color=BLUE)
    add_text(s, cx + Inches(1.4), yy, cw - Inches(1.8), Inches(0.4),
             t, size=14, color=WHITE)


# ---------- SLIDE 4 — Storia + Scienze: Costituzione e bioetica ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Quando la Costituzione tocca la vita", color_under=BLUE)

# Sottotitolo discorsivo
add_text(s, Inches(0.7), Inches(1.55), Inches(12), Inches(0.5),
         "Dalla nascita della Repubblica alle frontiere della bioetica",
         size=16, color=MUTED)

# Due colonne: Storia / Scienze
col_w = Inches(5.95)
col_h = Inches(4.7)
col_y = Inches(2.3)

# Colonna sinistra — Storia
x1 = Inches(0.7)
add_card(s, x1, col_y, col_w, col_h, fill=PANEL, border=BLUE, border_w=1.25)
small_label(s, x1 + Inches(0.4), col_y + Inches(0.35), "STORIA", BLUE)
add_text(s, x1 + Inches(0.4), col_y + Inches(0.7), col_w - Inches(0.8),
         Inches(0.6), "La Costituzione", size=24, bold=True, color=WHITE)
add_text(s, x1 + Inches(0.4), col_y + Inches(1.5), col_w - Inches(0.8),
         Inches(3.0),
         "·  Frutto della Resistenza e dell'Assemblea\n"
         "    Costituente (1946–1948).\n\n"
         "·  Sintesi tra le tre grandi culture politiche:\n"
         "    cattolica, socialista, liberale.\n\n"
         "·  Una Carta «rigida», che protegge i diritti\n"
         "    dalla volontà delle maggioranze.",
         size=14, color=WHITE)

# Colonna destra — Scienze
x2 = x1 + col_w + Inches(0.25)
add_card(s, x2, col_y, col_w, col_h, fill=PANEL, border=PURPLE, border_w=1.25)
small_label(s, x2 + Inches(0.4), col_y + Inches(0.35), "SCIENZE", PURPLE)
add_text(s, x2 + Inches(0.4), col_y + Inches(0.7), col_w - Inches(0.8),
         Inches(0.6), "Bioetica e Costituzione", size=24, bold=True, color=WHITE)
add_text(s, x2 + Inches(0.4), col_y + Inches(1.5), col_w - Inches(0.8),
         Inches(3.0),
         "·  Art. 32: la salute come diritto e come bene\n"
         "    della collettività.\n\n"
         "·  Le biotecnologie (CRISPR, cellule staminali)\n"
         "    pongono domande nuove: fino a dove può\n"
         "    spingersi la scienza?\n\n"
         "·  La Costituzione fissa il limite: la dignità\n"
         "    della persona non è mai negoziabile.",
         size=14, color=WHITE)


# ---------- SLIDE 5 — Ponte: dall'agorà all'algoritmo ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Dall'Agorà all'Algoritmo", color_under=GREEN)

add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.6),
         "LATINO  ·  Le radici classiche della cittadinanza digitale",
         size=12, bold=True, color=GREEN)

# Due cerchi/box concettuali
box_y = Inches(2.6)
box_h = Inches(3.6)
box_w = Inches(5.95)

# Agorà
xa = Inches(0.7)
add_card(s, xa, box_y, box_w, box_h, fill=PANEL_2, border=GREEN, border_w=1.0)
add_text(s, xa + Inches(0.4), box_y + Inches(0.35), box_w - Inches(0.8),
         Inches(0.6), "AGORÀ / FORUM", size=18, bold=True, color=GREEN)
add_text(s, xa + Inches(0.4), box_y + Inches(1.1), box_w - Inches(0.8),
         Inches(2.4),
         "Lo spazio pubblico della parola.\n\n"
         "Cicerone, le Catilinarie: l'eloquenza come\n"
         "strumento della res publica. La libertà\n"
         "consiste nel poter parlare e nel rispondere\n"
         "delle proprie parole davanti a tutti.",
         size=13, color=WHITE)

# Algoritmo
xb = xa + box_w + Inches(0.25)
add_card(s, xb, box_y, box_w, box_h, fill=PANEL_2, border=GREEN, border_w=1.0)
add_text(s, xb + Inches(0.4), box_y + Inches(0.35), box_w - Inches(0.8),
         Inches(0.6), "ALGORITMO / SOCIAL", size=18, bold=True, color=GREEN)
add_text(s, xb + Inches(0.4), box_y + Inches(1.1), box_w - Inches(0.8),
         Inches(2.4),
         "Lo spazio pubblico è oggi una piazza digitale.\n\n"
         "Cambia il mezzo, non la sostanza: anche\n"
         "qui servono retorica, argomenti, ascolto.\n"
         "La differenza? L'algoritmo seleziona\n"
         "per noi cosa vediamo e cosa pensiamo.",
         size=13, color=WHITE)

# Freccia centrale
arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
    Inches(6.4), Inches(4.1), Inches(0.5), Inches(0.45))
arrow.fill.solid(); arrow.fill.fore_color.rgb = GREEN
arrow.line.fill.background(); arrow.shadow.inherit = False

add_text(s, Inches(0.7), Inches(6.5), Inches(12), Inches(0.5),
         "Stessa domanda di duemila anni fa: chi è cittadino è chi prende la parola con responsabilità.",
         size=13, color=MUTED, align=PP_ALIGN.CENTER)


# ---------- SLIDE 6 — Italiano: digitale è reale ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Digitale è Reale", color_under=GREEN)

add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.4),
         "ITALIANO  ·  Le parole online lasciano segni nel mondo",
         size=12, bold=True, color=GREEN)

add_text(s, Inches(0.7), Inches(2.4), Inches(7.5), Inches(0.6),
         "Pirandello e le maschere 2.0", size=22, bold=True, color=WHITE)

add_text(s, Inches(0.7), Inches(3.2), Inches(7.5), Inches(3.8),
         "L'identità online è una delle «centomila» maschere\n"
         "di cui parlava Pirandello: ci mostriamo come\n"
         "vogliamo essere visti, non come siamo.\n\n"
         "Ma il profilo non è meno reale della persona:\n"
         "un commento, un post, un'immagine producono\n"
         "effetti veri — sulla reputazione, sulle relazioni,\n"
         "sulla salute mentale di chi li riceve.\n\n"
         "Il cyberbullismo è la prova che le parole digitali\n"
         "feriscono come le parole dette in faccia.",
         size=15, color=WHITE)

# Card a destra
cx, cy, cw, ch = Inches(8.7), Inches(2.4), Inches(3.95), Inches(4.7)
add_card(s, cx, cy, cw, ch, fill=PANEL, border=GREEN, border_w=1.25)
add_text(s, cx + Inches(0.35), cy + Inches(0.35), cw - Inches(0.7), Inches(0.4),
         "PAROLE CHIAVE", size=11, bold=True, color=GREEN)
parole = [
    ("Identità",      "Maschera e volto"),
    ("Responsabilità", "Pensare prima di postare"),
    ("Hate speech",   "L'odio come violenza"),
    ("Netiquette",    "Educazione anche online"),
]
for i, (k, v) in enumerate(parole):
    yy = cy + Inches(1.0) + i * Inches(0.85)
    add_text(s, cx + Inches(0.35), yy, cw - Inches(0.7), Inches(0.35),
             k, size=15, bold=True, color=WHITE)
    add_text(s, cx + Inches(0.35), yy + Inches(0.35), cw - Inches(0.7), Inches(0.35),
             v, size=11, color=MUTED)


# ---------- SLIDE 7 — Inglese: il Vaticano e l'AI ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "The Vatican and AI", color_under=GREEN)

add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.4),
         "INGLESE  ·  Quando l'etica entra nel codice",
         size=12, bold=True, color=GREEN)

add_text(s, Inches(0.7), Inches(2.4), Inches(12), Inches(0.6),
         "The Rome Call for AI Ethics (2020)", size=22, bold=True, color=WHITE)

# Tre pillar
pillar_y = Inches(3.4)
pillar_h = Inches(3.4)
pillar_w = Inches(3.95)
pillars = [
    ("Ethics",        "L'AI deve servire la persona,\nnon sostituirla.",                 GREEN),
    ("Education",     "Formare cittadini critici,\ncapaci di leggere le macchine.",      BLUE),
    ("Rights",        "Trasparenza, inclusione,\nresponsabilità: i nuovi diritti.",       ORANGE),
]
for i, (h, t, c) in enumerate(pillars):
    px = Inches(0.7) + i * (pillar_w + Inches(0.25))
    add_card(s, px, pillar_y, pillar_w, pillar_h, fill=PANEL, border=c, border_w=1.25)
    add_text(s, px + Inches(0.35), pillar_y + Inches(0.4), pillar_w - Inches(0.7),
             Inches(0.6), h, size=22, bold=True, color=c)
    add_text(s, px + Inches(0.35), pillar_y + Inches(1.3), pillar_w - Inches(0.7),
             Inches(2.0), t, size=14, color=WHITE)

add_text(s, Inches(0.7), Inches(7.0), Inches(12), Inches(0.4),
         "«Algor-ethics»: gli algoritmi non sono neutri, e nemmeno innocenti.",
         size=12, color=MUTED, align=PP_ALIGN.CENTER)


# ---------- SLIDE 8 — Fisica: biotecnologie e fulmini ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Dai fulmini alle biotecnologie", color_under=ORANGE)

add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.4),
         "FISICA  ·  La scienza che cura ha bisogno di una coscienza",
         size=12, bold=True, color=ORANGE)

add_text(s, Inches(0.7), Inches(2.4), Inches(7.5), Inches(0.6),
         "Galvani, l'elettricità e la vita", size=22, bold=True, color=WHITE)

add_text(s, Inches(0.7), Inches(3.2), Inches(7.5), Inches(3.8),
         "Quando Galvani osservò la rana contrarsi sotto\n"
         "il fulmine, capì che l'elettricità non è solo\n"
         "fisica: è la lingua segreta del corpo.\n\n"
         "Da quella scintilla nascono pacemaker, defibrillatori,\n"
         "stimolatori cerebrali, neuroprotesi: la tecnologia\n"
         "che entra dentro l'uomo per restituirgli vita.\n\n"
         "Ma più la scienza diventa potente, più cresce\n"
         "la domanda etica: chi decide il limite?",
         size=15, color=WHITE)

# Card a destra
cx, cy, cw, ch = Inches(8.7), Inches(2.4), Inches(3.95), Inches(4.7)
add_card(s, cx, cy, cw, ch, fill=PANEL, border=ORANGE, border_w=1.25)
add_text(s, cx + Inches(0.35), cy + Inches(0.35), cw - Inches(0.7), Inches(0.4),
         "DAL LABORATORIO ALLA VITA", size=11, bold=True, color=ORANGE)
items = [
    ("1780",  "Galvani — bioelettricità"),
    ("1958",  "Primo pacemaker impiantato"),
    ("Oggi",  "CRISPR, BCI, organi artificiali"),
    ("Domani","Quale uomo vogliamo essere?"),
]
for i, (k, v) in enumerate(items):
    yy = cy + Inches(1.0) + i * Inches(0.85)
    add_text(s, cx + Inches(0.35), yy, cw - Inches(0.7), Inches(0.35),
             k, size=16, bold=True, color=ORANGE)
    add_text(s, cx + Inches(0.35), yy + Inches(0.38), cw - Inches(0.7), Inches(0.35),
             v, size=12, color=WHITE)


# ---------- SLIDE 9 — Educazione fisica: lo sport ti sblocca ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Lo Sport ti Sblocca", color_under=ORANGE)

add_text(s, Inches(0.7), Inches(1.7), Inches(12), Inches(0.4),
         "EDUCAZIONE FISICA  ·  La cittadinanza si gioca anche con il corpo",
         size=12, bold=True, color=ORANGE)

add_text(s, Inches(0.7), Inches(2.4), Inches(12), Inches(0.6),
         "Tre regole valide dentro e fuori dal campo",
         size=22, bold=True, color=WHITE)

valori_y = Inches(3.4)
valori_h = Inches(3.4)
valori_w = Inches(3.95)
valori = [
    ("Inclusione",
     "Lo sport non chiede da dove vieni, chiede\nse sei disposto a giocare con gli altri.", BLUE),
    ("Fair play",
     "Le regole non sono un limite alla libertà:\nsono ciò che la rende possibile.",         GREEN),
    ("Salute",
     "Art. 32: aver cura del proprio corpo\nè un dovere civico, non solo personale.",       ORANGE),
]
for i, (h, t, c) in enumerate(valori):
    px = Inches(0.7) + i * (valori_w + Inches(0.25))
    add_card(s, px, valori_y, valori_w, valori_h, fill=PANEL, border=c, border_w=1.25)
    add_text(s, px + Inches(0.35), valori_y + Inches(0.4), valori_w - Inches(0.7),
             Inches(0.6), h, size=22, bold=True, color=c)
    add_text(s, px + Inches(0.35), valori_y + Inches(1.3), valori_w - Inches(0.7),
             Inches(2.0), t, size=14, color=WHITE)

add_text(s, Inches(0.7), Inches(7.0), Inches(12), Inches(0.4),
         "Lo sport è palestra di democrazia: lì impariamo a perdere, a rispettare, a riprovare.",
         size=12, color=MUTED, align=PP_ALIGN.CENTER)


# ---------- SLIDE 10 — Conclusione ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)
title_with_underline(s, "Il filo che tiene tutto insieme", color_under=GREEN)

add_text(s, Inches(0.7), Inches(1.9), Inches(12), Inches(0.7),
         "«È compito della Repubblica rimuovere gli ostacoli...»",
         size=22, bold=True, color=WHITE)
add_text(s, Inches(0.7), Inches(2.7), Inches(12), Inches(0.5),
         "Art. 3, comma 2 — Costituzione della Repubblica Italiana",
         size=12, color=MUTED)

# Tre piccole card riassuntive
card_y = Inches(3.6)
card_h = Inches(2.6)
card_w = Inches(3.95)
finali = [
    ("Costituzione",         "Il fondamento etico:\nla persona prima di tutto.",          BLUE),
    ("Competenze digitali",  "La nuova agorà chiede\nresponsabilità, non solo accesso.",   GREEN),
    ("Sviluppo sostenibile", "Scienza e corpo: cura\ndi sé, degli altri, del pianeta.",    ORANGE),
]
for i, (h, t, c) in enumerate(finali):
    px = Inches(0.7) + i * (card_w + Inches(0.25))
    add_card(s, px, card_y, card_w, card_h, fill=PANEL, border=c, border_w=1.25)
    add_text(s, px + Inches(0.35), card_y + Inches(0.35), card_w - Inches(0.7),
             Inches(0.5), h, size=18, bold=True, color=c)
    add_text(s, px + Inches(0.35), card_y + Inches(1.05), card_w - Inches(0.7),
             Inches(1.5), t, size=13, color=WHITE)

add_text(s, Inches(0.7), Inches(6.7), Inches(12), Inches(0.5),
         "Essere cittadini, oggi, è saper tenere insieme questi tre fili.",
         size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER)


# ---------- SLIDE 11 — Chiusura ----------
s = prs.slides.add_slide(BLANK)
add_bg(s)

add_text(s, Inches(0.8), Inches(2.6), Inches(11.7), Inches(1.4),
         "Grazie per l'attenzione.", size=54, bold=True, color=WHITE)

line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                          Inches(0.8), Inches(4.0), Inches(2.2), Emu(60000))
line.fill.solid(); line.fill.fore_color.rgb = GREEN; line.line.fill.background()
line.shadow.inherit = False

add_text(s, Inches(0.8), Inches(4.2), Inches(11.7), Inches(0.6),
         "«La libertà è partecipazione.» — Giorgio Gaber",
         size=20, color=MUTED)


# ---------- Salvataggio ----------
out = "/home/user/Prova/Educazione_Civica_Maturita.pptx"
prs.save(out)
print(f"Creato: {out}")
