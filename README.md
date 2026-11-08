# Compilatore PowerPoint DEIA — app Streamlit

https://osservatoriogalactica.streamlit.app/


App in cui carichi un **PowerPoint** (template con segnaposto) e i **risultati
della survey** (Excel export Qualtrics); l'app sostituisce i segnaposto e ti fa
scaricare il PowerPoint compilato. La libreria DEIA (`deia_mapping_GM.xlsx`)
non si carica più da frontend: è letta da un file fisso sul server.

## Avvio

```bash
pip install -r requirements.txt
streamlit run app.py
```

Si apre nel browser. Carica i due file e premi **Scarica il PowerPoint compilato**.

## Come scrivere i segnaposto nel PowerPoint

Nel testo delle slide (anche dentro le tabelle) usa le doppie graffe:

| Segnaposto | Diventa |
|---|---|
| `{{strategia.risultato}}` | `2 - ROTTA` |
| `{{strategia.commento}}` | commento dell'area al livello scelto |
| `{{strategia_pianificazione.attivita}}` | attività del sottogruppo al livello scelto |

Convenzione: `{{<id>.risultato}}`, `{{<id>.commento}}` (aree), `{{<id>.attivita}}` (sottogruppi).
Gli `id` sono nel foglio **Libreria** dell'Excel.

### Slide "Sintesi" (punti di forza / aree da rafforzare)

I 3 sottogruppi col punteggio più alto e i 3 col più basso, in due modi:

- **tabelle già impaginate**: `{{sintesi.tabella_forza}}` e `{{sintesi.tabella_rafforzare}}`
- **testi singoli** (per una tabella disegnata nel template):
  `{{sintesi.forza1.nome}}` `{{sintesi.forza1.punteggio}}` … `{{sintesi.forza3.punteggio}}`,
  `{{sintesi.rafforzare1.nome}}` `{{sintesi.rafforzare1.punteggio}}` … (1 = il più basso)

### Grafici e tabelle generati (grafica Galactica)

Si scrive il marcatore in una casella di testo: alla compilazione la casella
viene sostituita dal grafico/tabella **alla misura della grafica**, con
l'angolo in alto a sinistra dove sta la casella (la misura della casella non
conta). Font Raleway ovunque: per i grafici è incluso in `assets/fonts`
(licenza OFL), le tabelle native lo prendono dal PC che apre il file.

| Marcatore | Cosa diventa | Misura (L × A) |
|---|---|---|
| `{{radar.aree}}` | radar delle 4 aree (cornice #7d4199, interno #93358f, 12 pt) | 14,15 × 12,55 cm |
| `{{sunburst.aree}}` | sunburst aree/sottogruppi (centro 13 pt bianco, spicchi 7 pt) | 15,55 × 15,55 cm |
| `{{sintesi.tabella_forza}}` / `{{sintesi.tabella_rafforzare}}` | tabelle Sintesi (titolo viola / rosa) | 13,49 × 7,11 cm |
| `{{radar_reporting.azienda}}` / `.settore` | radar temi di reporting (rosa / blu) | 16,7 × 10,5 cm |
| `{{radar_diversita.azienda}}` / `.settore` | radar dimensioni DEIA (viola / arancio) | 16,7 × 10,5 cm |
| `{{descrizioni.tabella1}}` / `2` | descrizioni per score, 5 temi per slide | 31,09 × 13,79 cm |
| `{{matrice.tabella}}` | posizionamento, righe colorate per quadrante | 29,85 × 11,18 cm |
| `{{matrice.grafico}}` | grafico a quadranti con i codici dei temi | 10,5 × 10,5 cm |
| `{{matrice.legenda}}` | legenda codice → tema | 9,22 × 9,42 cm |

Colori e misure stanno nelle costanti in testa alle funzioni
(`RADAR_AREE`, `SUNBURST`, `SINTESI_TABELLE` in `mod1/pptx_filler.py`;
`RADAR_COLORI`, `COLORI_QUADRANTE`, `MATRICE_PPTX` in `mod2/grafico.py`;
le tabelle mod2 in `mod2/report_pptx.py`). `template_esempio.pptx` ha già
tutti i marcatori alla posizione giusta: si rigenera con
`python mod1/build_template_pptx.py`, e `python mod1/verify.py` verifica tutto
(e scrive `template_esempio_compilato.pptx`).

## L'Excel di mapping (`deia_mapping.xlsx`)

- **Mapping** — `segnaposto | testo`: è ciò che l'app usa di default.
- **Assessment** — `id | tipo | nome | livello`: cambia il numero di livello (1-4).
- **Libreria** — tutti e 4 i livelli per ogni area/sottogruppo (riferimento).
- **Scala** — i nomi dei 4 livelli (modificabili).

Due modi per cambiare i contenuti:
1. **Veloce** — modifica la colonna `testo` nel foglio *Mapping*.
2. **Dinamico** — cambia il `livello` nel foglio *Assessment* e nell'app spunta
   *"Rigenera il mapping dai livelli"*: l'app ricalcola i testi da *Assessment* + *Libreria*.

## File inclusi

| File | Cosa è |
|---|---|
| `app.py` | l'app Streamlit |
| `pptx_filler.py` | logica di compilazione (riusabile e testabile) |
| `requirements.txt` | dipendenze |
| `template_esempio.pptx` | PowerPoint di prova con i segnaposto (una slide per area) |
| `deia_mapping.xlsx` | Excel di mapping già pronto |
| `deia_framework.json` | libreria completa dei contenuti (fonte dati) |
| `build_*.py` | script con cui sono stati generati json / excel / template |

## Note

- La scala usa una metafora nautica: **1 Deriva · 2 Rotta · 3 Navigazione · 4 Approdo**.
  I nomi dei livelli 3 e 4 sono un'ipotesi: cambiali nel foglio *Scala* (o in
  `deia_framework.json` → `meta.scala`) e si aggiornano ovunque.
- I testi dei livelli non presenti nel documento originale sono generati nello
  stesso stile, con progressione di maturità coerente. Vanno riletti/adattati.
- La sostituzione gestisce segnaposto spezzati su più *run*, tabelle e forme
  raggruppate. Se un segnaposto resta nel file, l'app lo segnala.
