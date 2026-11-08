# -*- coding: utf-8 -*-
"""
Crea template_esempio.pptx (nella root del repo): il report completo con i
SEGNAPOSTO {{...}} che l'app Streamlit compila, impaginato come il PDF
"Report in grafica" di Galactica (font Raleway, stessi colori, i marcatori
di grafici e tabelle gia' alla posizione e alla misura previste).

Serve per testare subito l'app e come riferimento per il template grafico
vero: basta usare gli stessi segnaposto. I grafici e le tabelle generati
vengono inseriti con l'angolo in alto a sinistra sul riquadro del
segnaposto, alla misura della grafica (vedi README).
"""
import json
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Emu, Pt

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
fw = json.loads((BASE / "deia_framework.json").read_text(encoding="utf-8"))

FONT = "Raleway"
DARK = RGBColor(0x2B, 0x2B, 0x2B)
GREY = RGBColor(0x55, 0x55, 0x55)
LINE = RGBColor(0xBB, 0xBB, 0xBB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
VIOLA = RGBColor(0x7D, 0x41, 0x99)
ROSA = RGBColor(0xE7, 0x3E, 0x97)
ARANCIO = RGBColor(0xF7, 0x8F, 0x1E)
LILLA = (RGBColor(0xF0, 0xE8, 0xEE), RGBColor(0xDF, 0xCD, 0xDC))

prs = Presentation()
prs.slide_width = Cm(33.867)
prs.slide_height = Cm(19.05)
blank = prs.slide_layouts[6]


def add_text(slide, l, t, w, h, runs, size, bold=False, color=DARK,
             align=PP_ALIGN.LEFT, wrap=True, anchor=MSO_ANCHOR.TOP):
    """Riquadro di testo (misure in cm). runs: stringa oppure lista di
    (testo, bold, color, size)."""
    box = slide.shapes.add_textbox(Cm(l), Cm(t), Cm(w), Cm(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    if isinstance(runs, str):
        runs = [(runs, bold, color, size)]
    for txt, b, c, s in runs:
        r = p.add_run()
        r.text = txt
        r.font.size = Pt(s)
        r.font.bold = b
        r.font.color.rgb = c
        r.font.name = FONT
    return box


def add_rect(slide, l, t, w, h, color):
    rect = slide.shapes.add_shape(1, Cm(l), Cm(t), Cm(w), Cm(h))
    rect.fill.solid()
    rect.fill.fore_color.rgb = color
    rect.line.fill.background()
    return rect


def marker(slide, l, t, w, h, chiave):
    """Segnaposto di un grafico/tabella generato: il riquadro ha gia' la
    misura che avra' l'elemento in slide."""
    box = add_text(slide, l, t, w, h, "{{%s}}" % chiave, 11, color=LINE)
    box.line.color.rgb = LINE
    box.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return box


def titolo(slide, testo, sotto=None):
    add_text(slide, 1.9, 1.2, 28.0, 1.6, testo, 36, bold=True)
    if sotto:
        add_text(slide, 1.9, 2.75, 28.0, 0.9, sotto, 20, bold=True)


def footer(slide, colore, sezione, parte):
    add_rect(slide, 0, 16.5, 33.867, 2.55, colore)
    add_text(slide, 1.9, 17.35, 25.0, 0.8,
             [(sezione + " ", False, WHITE, 14), ("– " + parte, True, WHITE, 14)], 14)


# ----------------------------------------------------------------- cover
COVER = BASE / "cover.jpg"
if COVER.exists():
    cover = prs.slides.add_slide(blank)
    cover.shapes.add_picture(str(COVER), Cm(9.2), Cm(0.84), Cm(13.8), Cm(17.4))


# ------------------------------------------- "Livello generale di maturità"
def add_overview_slide():
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Livello generale di maturità")

    add_text(slide, 2.0, 4.4, 6.0, 0.8, "AREA", 20, bold=True)
    add_text(slide, 8.5, 4.4, 8.0, 0.8, "RISULTATO", 20, bold=True)
    gt = slide.shapes.add_table(4, 2, Cm(1.8), Cm(5.5), Cm(15.8), Cm(6.3)).table
    gt.first_row = False
    gt.horz_banding = False
    gt.columns[0].width = Cm(6.4)
    gt.columns[1].width = Cm(9.4)
    for i, area in enumerate(fw["aree"]):
        for j, testo in enumerate((area["nome"], "{{%s.risultato}}" % area["id"])):
            cell = gt.cell(i, j)
            cell.text = testo
            cell.fill.solid()
            cell.fill.fore_color.rgb = LILLA[i % 2]
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Cm(1.2) if j == 0 else Cm(1.4)
            for r in cell.text_frame.paragraphs[0].runs:
                r.font.name, r.font.size, r.font.bold = FONT, Pt(18), True
                r.font.color.rgb = DARK

    add_text(slide, 2.0, 12.6, 7.0, 0.9, "LIVELLO MACRO", 20, bold=True)
    add_text(slide, 8.5, 12.6, 8.0, 0.9, "{{panoramica.risultato}}", 20, bold=True)
    add_text(slide, 2.0, 13.7, 15.5, 2.4, "{{panoramica.descrizione}}", 14, color=GREY)

    # radar delle 4 aree: 14,15 x 12,55 cm
    marker(slide, 19.2, 3.2, 14.15, 12.55, "radar.aree")
    footer(slide, VIOLA, "ANALISI DI MATURITÀ DEIA", "RISULTATI")


add_overview_slide()


# ------------------------------------------------ una slide per area
for area in fw["aree"]:
    aid = area["id"]
    slide = prs.slides.add_slide(blank)
    titolo(slide, area["nome"])

    add_text(slide, 1.9, 4.2, 5.8, 0.9, "RISULTATO", 16, bold=True)
    add_text(slide, 1.9, 5.1, 5.8, 1.0, "{{%s.risultato}}" % aid, 18, bold=True, color=VIOLA)
    add_text(slide, 8.4, 4.2, 23.6, 0.9, "COMMENTO", 16, bold=True)
    add_text(slide, 8.4, 5.1, 23.6, 3.6, "{{%s.commento}}" % aid, 12, color=GREY)

    y0 = 9.0
    add_text(slide, 1.9, y0, 8.6, 0.9, "SOTTOGRUPPO", 14, bold=True)
    add_text(slide, 10.8, y0, 5.2, 0.9, "RISULTATO", 14, bold=True)
    add_text(slide, 16.4, y0, 15.6, 0.9, "ATTIVITÀ SUGGERITE", 14, bold=True)
    row_h, y = 2.15, y0 + 1.0
    for sg in area["sottogruppi"]:
        sid = sg["id"]
        add_text(slide, 1.9, y, 8.6, row_h, sg["nome"], 13, bold=True)
        add_text(slide, 10.8, y, 5.2, row_h, "{{%s.risultato}}" % sid, 13, color=VIOLA, bold=True)
        add_text(slide, 16.4, y, 15.6, row_h, "{{%s.attivita}}" % sid, 10.5, color=GREY)
        add_rect(slide, 1.9, y + row_h - 0.12, 30.1, 0.03, LINE)
        y += row_h + 0.05
    footer(slide, VIOLA, "ANALISI DI MATURITÀ DEIA", "RISULTATI")


# -------------------------------------------------- "Sintesi" (sunburst)
def add_sunburst_slide():
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Sintesi")
    add_text(slide, 1.9, 4.5, 12.5, 4.6,
             "Il grafico si legge dal centro verso l’esterno: l’anello interno "
             "mostra il punteggio medio delle quattro aree, quello esterno il "
             "dettaglio dei rispettivi sottogruppi. L’ampiezza delle fette è "
             "proporzionale al punteggio: più ampia è la fetta, maggiore è la "
             "maturità rilevata.", 14, color=GREY)
    add_rect(slide, 1.9, 10.2, 8.5, 0.03, LINE)
    add_text(slide, 1.9, 10.8, 8.5, 0.8, "LIVELLO MACRO", 18, bold=True)
    add_text(slide, 1.9, 11.8, 8.5, 1.0, "{{panoramica.risultato}}", 22, bold=True, color=VIOLA)
    add_text(slide, 1.9, 13.2, 12.0, 0.8,
             [("PUNTEGGIO MEDIO  ", True, DARK, 12),
              ("{{panoramica.livello_medio}}", False, GREY, 12)], 12)
    # sunburst aree/sottogruppi: 15,55 x 15,55 cm
    marker(slide, 15.0, 0.6, 15.55, 15.55, "sunburst.aree")
    footer(slide, VIOLA, "ANALISI DI MATURITÀ DEIA", "RISULTATI")


add_sunburst_slide()


# ------------------------------------- "Sintesi" (punti di forza / da rafforzare)
def add_sintesi_slide():
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Sintesi")
    # tabelle generate: 13,49 x 7,11 cm (in alternativa ai segnaposto testuali
    # {{sintesi.forza1.nome}}, {{sintesi.forza1.punteggio}}, ...)
    marker(slide, 1.78, 6.53, 13.49, 7.11, "sintesi.tabella_forza")
    marker(slide, 18.6, 6.53, 13.49, 7.11, "sintesi.tabella_rafforzare")
    footer(slide, VIOLA, "ANALISI DI MATURITÀ DEIA", "RISULTATI")


add_sintesi_slide()


# ------------------------------------------- reportistica esterna: benchmark
def add_benchmark_slide(sotto, chiavi):
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Analisi della reportistica esterna", sotto)
    # radar: 16,7 x 10,5 cm, azienda a sinistra e media di settore a destra
    marker(slide, 0.2, 4.6, 16.7, 10.5, chiavi[0])
    marker(slide, 16.95, 4.6, 16.7, 10.5, chiavi[1])
    footer(slide, ROSA, "ANALISI DELLA RIPORTISTICA ESTERNA", "INTRODUZIONE E RISULTATI")


add_benchmark_slide("Benchmark reporting",
                    ("radar_reporting.azienda", "radar_reporting.settore"))
add_benchmark_slide("Benchmark dimensioni DEIA",
                    ("radar_diversita.azienda", "radar_diversita.settore"))


# ------------------------------------ reportistica esterna: risultati (1/2, 2/2)
def add_descrizioni_slide(indice):
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Analisi della reportistica esterna", "Risultati")
    # tabella generata: 31,09 x 13,79 cm
    marker(slide, 1.69, 4.0, 31.09, 13.79, "descrizioni.tabella%d" % indice)


add_descrizioni_slide(1)
add_descrizioni_slide(2)


# ------------------------------------------------------ matrice di trasparenza
def add_matrice_tabella_slide():
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Matrice di trasparenza", "POSIZIONAMENTO")
    # tabella generata: 29,85 x 11,18 cm
    marker(slide, 1.96, 4.78, 29.85, 11.18, "matrice.tabella")
    footer(slide, ARANCIO, "ANALISI DI TRASPARENZA", "RISULTATI")


def add_matrice_grafico_slide():
    slide = prs.slides.add_slide(blank)
    titolo(slide, "Matrice di trasparenza", "POSIZIONAMENTO")
    # grafico a quadranti 10,5 x 10,5 cm + legenda codici 9,22 x 9,42 cm
    marker(slide, 1.73, 4.6, 10.5, 10.5, "matrice.grafico")
    marker(slide, 22.55, 5.5, 9.22, 9.42, "matrice.legenda")
    footer(slide, ARANCIO, "ANALISI DI TRASPARENZA", "RISULTATI")


add_matrice_tabella_slide()
add_matrice_grafico_slide()


out = ROOT / "template_esempio.pptx"
prs.save(out)
print(f"Slide: {len(prs.slides._sldIdLst)} | Scritto: {out}")
