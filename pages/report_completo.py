# -*- coding: utf-8 -*-
"""
Pagina — Report completo DEIA (mod1 + mod2 in un unico PPTX).

Orchestratore: chiama mod1 (mapping aree/sottogruppi, radar 4 aree,
sunburst, tabelle Sintesi) e mod2 (mod2/report_pptx.py: matrice di
trasparenza, 4 radar di benchmark, legenda, descrizioni per punteggio) e
passa i contenuti di mod2 a fill_pptx (mod1/pptx_filler.py) tramite i
parametri generici 'immagini_extra'/'tabelle_extra'. mod1 e mod2 restano
indipendenti: non si importano a vicenda, questa pagina è l'unico punto che
li unisce. Grafici e tabelle seguono la grafica Galactica (Raleway, colori e
misure del PDF "Report in grafica").

Input: un template PPTX con segnaposto {{...}} (vedi template_esempio.pptx e
il README per l'elenco) + un solo file export (01qualtrix_output_finale.xlsx:
fogli Qualtrix_output/Grafici_1/Grafici_2).
"""
import io
from pathlib import Path

import streamlit as st

from mod1.pptx_filler import (
    mapping_from_survey,
    extract_placeholders,
    fill_pptx,
    build_calc_workbook,
)
from mod2 import deia_core as core
from mod2.report_pptx import elementi_pptx

MAPPING_PATH = Path(__file__).resolve().parents[1] / "mod1" / "deia_mapping_GM.xlsx"
COMMENTI_PATH = Path(__file__).resolve().parents[1] / "mod2" / "Y_commenti_dinamici.xlsx"


st.title("🧩 Report completo DEIA")
st.caption(
    "Un solo PPTX con tutto: aree/sottogruppi, radar e sunburst di maturità "
    "(mod1) più matrice di trasparenza, 4 radar reporting/diversità e "
    "descrizioni per punteggio (mod2)."
)

if not MAPPING_PATH.exists():
    st.error(f"File libreria DEIA non trovato sul server: {MAPPING_PATH.name}")
    st.stop()

col1, col2 = st.columns(2)
with col1:
    pptx_file = st.file_uploader(
        "1 · PowerPoint template (.pptx)", type=["pptx"],
        help="Segnaposto {{...}} nello stile di mod1/template_esempio.pptx, "
             "comprese le slide dei radar esterni, della matrice e delle "
             "descrizioni per punteggio.",
    )
with col2:
    input_file = st.file_uploader(
        "2 · File export (.xlsx)", type=["xlsx"],
        help="01qualtrix_output_finale.xlsx: fogli Qualtrix_output (survey), "
             "Grafici_1 (azienda) e Grafici_2 (concorrenti + Media settore).",
    )

if not (pptx_file and input_file):
    st.info("Carica il template e il file export per procedere.")
    st.stop()

pptx_bytes = pptx_file.getvalue()
xlsx_bytes = input_file.getvalue()

# --- mod1: mapping aree/sottogruppi -----------------------------------------
try:
    mapping, details = mapping_from_survey(
        io.BytesIO(xlsx_bytes), MAPPING_PATH, with_details=True,
    )
except Exception as e:
    st.error(f"Errore nella generazione del mapping (mod1): {e}")
    st.stop()

# --- mod2: matrice, radar, descrizioni --------------------------------------
try:
    rispondenti = core.elenca_rispondenti(io.BytesIO(xlsx_bytes))
    reporting = core.leggi_reporting(io.BytesIO(xlsx_bytes))
except core.ErroreInput as exc:
    st.error(f"Errore nella lettura dei dati di reporting (mod2): {exc}")
    st.stop()

aziende_y = core.aziende_reporting(reporting) or core.aziende_reporting(reporting, False)

sel_x, sel_y = st.columns(2)
with sel_x:
    riga = (rispondenti[0][0] if len(rispondenti) == 1 else
            st.selectbox("Rispondente survey (X)", [r[0] for r in rispondenti],
                         format_func=lambda n: dict(rispondenti)[n]))
with sel_y:
    azienda_y = (aziende_y[0] if len(aziende_y) == 1 else
                 st.selectbox("Azienda reporting (Y)", aziende_y))

try:
    survey = core.leggi_survey(io.BytesIO(xlsx_bytes), riga=riga)
    righe, dettaglio, azienda_y = core.costruisci_matrice(survey, reporting, azienda_y)
except core.ErroreInput as exc:
    st.error(f"Errore nel calcolo della matrice (mod2): {exc}")
    st.stop()

st.divider()
m1, m2, m3 = st.columns(3)
m1.metric("Caso survey (X)", survey["azienda"], delta_color="off")
m2.metric("Caso reporting (Y)", azienda_y)
n_escluse = len([d for d in dettaglio if d["inclusa"] != core.SI])
m3.metric("Domande incluse nel calcolo", f"{len(dettaglio) - n_escluse}/{len(dettaglio)}")

# --- contenuti mod2: 4 radar, grafico/tabella/legenda matrice, descrizioni ---
commenti = {}
if COMMENTI_PATH.exists():
    try:
        commenti = core.leggi_commenti(COMMENTI_PATH)
    except core.ErroreInput:
        commenti = {}

immagini_extra, tabelle_extra = elementi_pptx(righe, xlsx_bytes, azienda_y, commenti)

# --- diagnostica segnaposto --------------------------------------------------
try:
    nel_template = extract_placeholders(io.BytesIO(pptx_bytes))
except Exception as e:
    st.error(f"Errore nel leggere il PowerPoint: {e}")
    st.stop()

mancanti = sorted(nel_template - set(mapping))
with st.expander(f"🔎 Mapping generato ({len(mapping)} voci) e diagnostica", expanded=False):
    st.write(f"Segnaposto testuali trovati nel template: **{len(nel_template)}**")
    if mancanti:
        st.warning(
            "Segnaposto nel template senza testo nel mapping: "
            + ", ".join(f"`{{{{{k}}}}}`" for k in mancanti)
        )
    else:
        st.success("Tutti i segnaposto testuali del template hanno un testo nel mapping. ✅")
    st.write(
        f"Marcatori mod2 disponibili: immagini {', '.join(sorted(immagini_extra)) or '—'}; "
        f"tabelle {', '.join(sorted(tabelle_extra)) or '—'}."
    )

# --- compila ------------------------------------------------------------------
buf, stats = fill_pptx(
    io.BytesIO(pptx_bytes), mapping, details=details,
    immagini_extra=immagini_extra, tabelle_extra=tabelle_extra,
)

c1, c2, c3 = st.columns(3)
c1.metric("Segnaposto compilati", stats["n_sostituiti"])
c2.metric("Non risolti", stats["n_non_risolti"])
c3.metric("Voci mapping inutilizzate", len(stats["inutilizzati"]))

if stats["non_risolti"]:
    st.warning(
        "Segnaposto rimasti nel file (nessun testo nel mapping): "
        + ", ".join(f"`{{{{{k}}}}}`" for k in stats["non_risolti"])
    )
else:
    st.success("Nessun segnaposto rimasto: il PowerPoint è completamente compilato. ✅")

out_name = pptx_file.name.rsplit(".", 1)[0] + "_report_completo.pptx"
st.download_button(
    "⬇️ Scarica il Report completo (.pptx)",
    data=buf, file_name=out_name,
    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    type="primary",
)

calc_buf = build_calc_workbook(details)
st.download_button(
    "⬇️ Scarica i calcoli delle medie mod1 (.xlsx)",
    data=calc_buf, file_name=pptx_file.name.rsplit(".", 1)[0] + "_calcoli.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
