# -*- coding: utf-8 -*-
"""
Contenuti di mod2 per il Report completo PowerPoint, con la grafica Galactica
(PDF "Report in grafica"): le immagini e le tabelle native da passare a
mod1.pptx_filler.fill_pptx come 'immagini_extra' / 'tabelle_extra'.

Le tabelle sono descritte come dizionari (vedi _swap_shape_with_table in
mod1/pptx_filler.py): mod2 non importa mod1, il contratto e' solo il formato.

Marcatori serviti:
  {{radar_reporting.azienda}} {{radar_reporting.settore}}   radar temi di reporting
  {{radar_diversita.azienda}} {{radar_diversita.settore}}   radar dimensioni DEIA
  {{matrice.grafico}}                                       grafico a quadranti
  {{matrice.tabella}}                                       tabella posizionamento
  {{matrice.legenda}}                                       legenda codici temi
  {{descrizioni.tabella1}} {{descrizioni.tabella2}}         descrizioni per score (5+5 temi)
"""
import io

from mod2 import deia_core as core
from mod2.grafico import (BORDO_MATRICE, COLORI_QUADRANTE, FONT, RADAR_COLORI,
                          matrice_png, radar_png)

VIOLA = "7D4199"
ARANCIO = "F78F1E"
BIANCO = "FFFFFF"
NERO = "000000"
LILLA = ("F0E8EE", "DFCDDC")                # righe alternate lilla 1 / lilla 2

TITOLI_TABELLA = {"size": 18, "bold": True, "color": BIANCO}   # Raleway grassetto bianco 18
TESTO_TABELLA = {"size": 16, "color": NERO}                    # Raleway 16


def it(v, dec=2):
    """Numero in formato italiano (virgola decimale)."""
    if v is None:
        return "n.d."
    return f"{v:.{dec}f}".replace(".", ",")


def livello_y(y):
    """Livello 1-4 del punteggio comunicato (per scegliere la descrizione)."""
    if y is None:
        return None
    return max(1, min(4, int(round(y))))


def tabella_matrice(righe):
    """Slide "Matrice di trasparenza - Posizionamento": 29,85 x 11,18 cm,
    intestazione arancio, righe colorate per quadrante, bordi #2b2b2b."""
    return {
        "headers": ["Tema", "Maturità DEIA", "Qualità reportistica", "Quadrante"],
        "rows": [[r["Codice"], it(r["X praticata"]), it(r["Y comunicata"]), r["Quadrante"]]
                 for r in righe],
        "row_colors": [COLORI_QUADRANTE.get(r["Quadrante"], "#" + BIANCO) for r in righe],
        "size_cm": (29.85, 11.18),
        "font": FONT,
        "header_fill": ARANCIO,
        "header_font": TITOLI_TABELLA,
        "body_font": TESTO_TABELLA,
        "body_anchor": "middle",
        "border": BORDO_MATRICE,
    }


def tabella_legenda():
    """Legenda codice -> tema accanto al grafico: 9,22 x 10,2 cm, intestazione
    SIGLE / AREE DI ANALISI in grassetto con una linea nera sotto, sigle in
    grassetto, temi Raleway 14, solo linee orizzontali grigio chiaro."""
    return {
        "headers": ["SIGLE", "AREE DI ANALISI"],
        "rows": [[cod, tema] for cod, tema in core.CODICI.items()],
        "row_colors": [BIANCO] * len(core.CODICI),
        "size_cm": (9.22, 10.2),
        "col_widths_cm": [2.05, 7.17],
        "header_height_cm": 1.0,
        "font": FONT,
        "header_fill": BIANCO,
        "header_font": {"size": 11, "bold": True, "color": NERO},
        "body_font": {"size": 14, "color": NERO},
        "col_font": {0: {"bold": True}},
        "body_anchor": "middle",
        "row_lines": ("E3E3E3", 0.75),
        "header_line": ("2B2B2B", 1.25),
    }


def tabelle_descrizioni(righe, commenti):
    """Slide "Analisi della reportistica esterna - Risultati" (5 temi per
    slide): 31,09 x 13,79 cm, intestazione viola, righe alternate lilla
    (l'alternanza prosegue dalla prima alla seconda tabella)."""
    tabelle = {}
    for indice, (inizio, gruppo) in enumerate(((0, righe[:5]), (5, righe[5:])), 1):
        if not gruppo:
            continue
        tabelle[f"descrizioni.tabella{indice}"] = {
            "headers": ["Tema", "Score", "Descrizione"],
            "rows": [[r["Tema"], it(r["Y comunicata"]),
                      commenti.get((r["Tema"], livello_y(r["Y comunicata"])), "")]
                     for r in gruppo],
            "row_colors": [LILLA[(inizio + i) % 2] for i in range(len(gruppo))],
            "size_cm": (31.09, 13.79),
            "col_widths_cm": [4.3, 3.6, 23.19],
            "header_height_cm": 1.0,
            "font": FONT,
            "header_fill": VIOLA,
            "header_font": TITOLI_TABELLA,
            "body_font": TESTO_TABELLA,
            "body_anchor": "top",
            "border": BIANCO,
        }
    return tabelle


def radar_benchmark(xlsx_bytes, azienda_y):
    """I 4 radar di benchmark: azienda (foglio Grafici_1) e media di settore
    (riga 'Media settore' del foglio Grafici_2), per temi di reporting e per
    dimensioni DEIA. Mancano quelli senza dati."""
    immagini = {}
    per_azienda, temi, dimensioni = core.leggi_valori_grafici(io.BytesIO(xlsx_bytes))
    valori = per_azienda.get(azienda_y, {})
    if valori and temi and dimensioni:
        immagini["radar_reporting.azienda"] = radar_png(
            temi, valori, f"{azienda_y.upper()}_REPORTING",
            *RADAR_COLORI["reporting.azienda"])
        immagini["radar_diversita.azienda"] = radar_png(
            dimensioni, valori, f"{azienda_y.upper()}_DIVERSITA'",
            *RADAR_COLORI["diversita.azienda"])

    per_settore, temi_s, dim_s = core.leggi_valori_grafici(
        io.BytesIO(xlsx_bytes), nomi_foglio=("Grafici_2",))
    nome_media = next(
        (a for a in per_settore if core.norm(a) == core.norm("Media settore")), None)
    valori_s = per_settore.get(nome_media, {}) if nome_media else {}
    if valori_s and temi_s and dim_s:
        immagini["radar_reporting.settore"] = radar_png(
            temi_s, valori_s, "MEDIA SETTORE_REPORTING",
            *RADAR_COLORI["reporting.settore"])
        immagini["radar_diversita.settore"] = radar_png(
            dim_s, valori_s, "MEDIA SETTORE_DIVERSITA'",
            *RADAR_COLORI["diversita.settore"])
    return immagini


def elementi_pptx(righe, xlsx_bytes, azienda_y, commenti=None):
    """(immagini_extra, tabelle_extra) per fill_pptx.

    righe: output di core.costruisci_matrice; xlsx_bytes: il file export
    (fogli Grafici_1/Grafici_2); commenti: {(tema, livello): testo} da
    core.leggi_commenti (senza, niente tabelle descrizioni)."""
    immagini = radar_benchmark(xlsx_bytes, azienda_y)
    grafico = matrice_png(righe, core.SOGLIA)
    if grafico is not None:
        immagini["matrice.grafico"] = grafico

    tabelle = {"matrice.tabella": tabella_matrice(righe),
               "matrice.legenda": tabella_legenda()}
    if commenti:
        tabelle.update(tabelle_descrizioni(righe, commenti))
    return immagini, tabelle
