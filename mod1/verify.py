# -*- coding: utf-8 -*-
"""Verifica end-to-end della pipeline app (senza Streamlit).

Dalla root del repo:  python mod1/verify.py
"""
import io
import json
import sys
from pathlib import Path

# console Windows (cp1252): forza UTF-8 per stampare emoji/accenti
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent          # mod1/
ROOT = BASE.parent                              # root del repo (template, export)
sys.path.insert(0, str(ROOT))                   # import mod1/mod2 anche da 'python mod1/verify.py'

from pptx import Presentation
from pptx.util import Cm, Inches, Pt
from mod1.pptx_filler import load_mapping, extract_placeholders, fill_pptx

TEMPLATE = ROOT / "template_esempio.pptx"
ok = True


def check(cond, msg):
    global ok
    print(("  OK  " if cond else " FAIL ") + msg)
    if not cond:
        ok = False


def _save(prs):
    b = io.BytesIO()
    prs.save(b)
    b.seek(0)
    return b


def all_text(prs):
    out = []
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                out.append(sh.text_frame.text)
            if sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells:
                        out.append(c.text)
    return "\n".join(out)


print("== 1. Mapping da Excel (default) ==")
mapping = load_mapping(BASE / "deia_mapping_GM.xlsx")
check(len(mapping) == 35, f"35 voci di mapping (trovate {len(mapping)})")
check(mapping.get("strategia.risultato") == "2 - ROTTA",
      "strategia.risultato == '2 - ROTTA'")
check(mapping.get("cultura.risultato") == "1 - DERIVA",
      "cultura.risultato == '1 - DERIVA'")
check("inizia a definire" in mapping.get("strategia.commento", ""),
      "strategia.commento = testo livello 2 (dal documento)")
check(mapping.get("panoramica.risultato") == "1 - DERIVA",
      "panoramica.risultato == '1 - DERIVA' (livello macro)")
check(mapping.get("panoramica.livello_medio") == "1,25 / 4",
      "panoramica.livello_medio == '1,25 / 4'")

print("== 2. Mapping rigenerato dai livelli (Assessment+Libreria) ==")
mapping2 = load_mapping(BASE / "deia_mapping_GM.xlsx", regenerate=True)
check(mapping2 == mapping, "mapping rigenerato identico a quello pronto")

print("== 3. Segnaposto nel template ==")
ph = extract_placeholders(TEMPLATE)
check(len(ph) == 35, f"35 segnaposto nel template (trovati {len(ph)})")
check(ph == set(mapping), "i segnaposto del template coincidono col mapping")

print("== 4. Compilazione del template ==")
buf, stats = fill_pptx(TEMPLATE, mapping)
check(stats["n_non_risolti"] == 0, f"0 segnaposto non risolti (={stats['n_non_risolti']})")
check(stats["n_sostituiti"] == 35, f"35 segnaposto sostituiti (={stats['n_sostituiti']})")
check(len(stats["inutilizzati"]) == 0, "0 voci di mapping inutilizzate")
filled = Presentation(buf)
txt = all_text(filled)
check("{{" not in txt and "}}" not in txt, "nessuna graffa residua nel file compilato")
check("2 - ROTTA" in txt and "1 - DERIVA" in txt, "risultati presenti nel testo")
check("inizia a definire" in txt, "commento strategia presente")
check("Integrare gli obiettivi DEIA" in txt, "attività sottogruppo presente")
# salva una copia compilata di esempio
buf.seek(0)
(BASE / "assessment_demo_compilato.pptx").write_bytes(buf.getvalue())

print("== 5. Robustezza: segnaposto spezzato su più run ==")
prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
tb = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
p = tb.text_frame.paragraphs[0]
for frag in ["{{strat", "egia.ris", "ultato}}"]:   # spezzato in 3 run
    r = p.add_run(); r.text = frag; r.font.size = Pt(18)
b2, s2 = fill_pptx(_save(prs), mapping)
t2 = all_text(Presentation(b2))
check(t2.strip() == "2 - ROTTA", f"run spezzati ricomposti -> '2 - ROTTA' (got '{t2.strip()}')")

print("== 6. Robustezza: segnaposto dentro una tabella ==")
prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
gt = sl.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(6), Inches(1)).table
gt.cell(0, 0).text = "{{cultura.commento}}"
b3, s3 = fill_pptx(_save(prs), mapping)
t3 = all_text(Presentation(b3))
check("Valori, comportamenti" in t3 and "{{" not in t3, "segnaposto in tabella sostituito")

print("== 7. Radar dinamico sul template compilato ==")
from pptx.enum.shapes import MSO_SHAPE_TYPE
buf.seek(0)
last = Presentation(buf)                       # template compilato al punto 4
pics = [sh for s in last.slides for sh in s.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
check(len(pics) == 1, f"1 immagine radar nel file compilato (trovate {len(pics)})")
radar_txt = all_text(last)
check("{{radar" not in radar_txt, "nessun marcatore radar residuo nel file compilato")
check("{{sunburst" not in radar_txt,
      "senza 'details' il marcatore sunburst è rimosso senza lasciare graffe")
check("{{matrice" not in radar_txt and "{{descrizioni" not in radar_txt,
      "senza 'immagini_extra'/'tabelle_extra' i marcatori mod2 sono rimossi senza lasciare graffe")

print("== 8. Sunburst macro/micro sulla slide finale ==")
from mod1.pptx_filler import _sunburst_image, _sigla, AREA_ORDER

check(_sigla("Benessere e Sicurezza Psicologica") == "BSP", "sigla sottogruppo 'BSP'")
check(_sigla("Strategia e Pianificazione") == "SP", "sigla sottogruppo 'SP'")

fake_details = {
    "aree": [
        {"id": aid, "nome": aid.upper(), "score": 2.5, "livello": 2, "nome_livello": "ROTTA"}
        for aid in AREA_ORDER
    ],
    "sottogruppi": [
        {"id": f"{aid}_sub{i}", "nome": f"Sottogruppo {i}", "area": aid.upper(),
         "score": 1.5 + i, "livello": 2, "nome_livello": "ROTTA"}
        for aid in AREA_ORDER for i in range(1, 4)
    ],
}
check(_sunburst_image(fake_details) is not None, "_sunburst_image genera un'immagine con dati validi")
check(_sunburst_image({"aree": [], "sottogruppi": []}) is None, "_sunburst_image torna None senza aree")

prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
tb = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(4))
tb.text_frame.text = "{{sunburst.aree}}"
b4, s4 = fill_pptx(_save(prs), {}, details=fake_details)
pics4 = [sh for sh in Presentation(b4).slides[0].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
check(len(pics4) == 1, "{{sunburst.aree}} sostituito con un'immagine quando 'details' è presente")

print("== 9. Marcatori generici immagine/tabella (immagini_extra/tabelle_extra) ==")
from pptx.dml.color import RGBColor

prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
img_box = sl.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(2))
img_box.text_frame.text = "{{matrice.grafico}}"
tab_box = sl.shapes.add_textbox(Inches(1), Inches(4), Inches(6), Inches(2))
tab_box.text_frame.text = "{{matrice.tabella}}"

fake_png = _sunburst_image(fake_details)          # un PNG qualsiasi, basta come contenuto
immagini_extra = {"matrice.grafico": fake_png}
tabelle_extra = {"matrice.tabella": {
    "headers": ["Tema", "X", "Y"],
    "rows": [["Foundation", "1,86", "4,00"], ["HR", "2,56", "3,00"]],
    "row_colors": [RGBColor(0xFC, 0xE7, 0xDC), None],
}}
b5, s5 = fill_pptx(_save(prs), {}, immagini_extra=immagini_extra, tabelle_extra=tabelle_extra)
p5 = Presentation(b5)
pics5 = [sh for s in p5.slides for sh in s.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
check(len(pics5) == 1, "{{matrice.grafico}} sostituito con un'immagine quando 'immagini_extra' è presente")
tabelle5 = [sh.table for s in p5.slides for sh in s.shapes if sh.has_table]
check(len(tabelle5) == 1, "{{matrice.tabella}} sostituito con una tabella quando 'tabelle_extra' è presente")
if tabelle5:
    t = tabelle5[0]
    check((len(t.rows), len(t.columns)) == (3, 3), "tabella con intestazione + 2 righe dati, 3 colonne")
    check(t.cell(0, 0).text == "Tema" and t.cell(1, 0).text == "Foundation" and t.cell(2, 1).text == "2,56",
          "contenuto delle celle della tabella corretto")
txt5 = all_text(p5)
check("{{" not in txt5, "nessuna graffa residua con marcatori generici popolati")

# senza immagini_extra/tabelle_extra, gli stessi marcatori vengono svuotati
prs2 = Presentation()
sl2 = prs2.slides.add_slide(prs2.slide_layouts[6])
sl2.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(2)).text_frame.text = "{{matrice.grafico}}"
sl2.shapes.add_textbox(Inches(1), Inches(4), Inches(6), Inches(2)).text_frame.text = "{{descrizioni.tabella1}}"
b6, s6 = fill_pptx(_save(prs2), {})
txt6 = all_text(Presentation(b6))
check("{{" not in txt6,
      "senza 'immagini_extra'/'tabelle_extra' i marcatori generici sono rimossi senza lasciare graffe")

print("== 10. Sintesi: punti di forza / aree da rafforzare ==")
from mod1.pptx_filler import _sintesi_mapping, _rgb

det_s = {"aree": fake_details["aree"], "sottogruppi": [
    {"id": f"s{i}", "nome": nome, "area": "STRATEGIA", "score": sc}
    for i, (nome, sc) in enumerate([
        ("Brand, Comunicazione e Rappresentazione", 3.23), ("Governance e Leadership", 3.03),
        ("Cultura e Comportamenti", 2.96), ("Innovazione, Ricerca e Sviluppo", 1.99),
        ("Impatto Sociale e Posizionamento", 2.11), ("Misurazione e Impatto", 2.25),
        ("Persone e Processi", 2.5)])]}
ms = _sintesi_mapping(det_s)
check(ms.get("sintesi.forza1.nome") == "Brand, comunicazione e rappresentazione"
      and ms.get("sintesi.forza1.punteggio") == "3,23",
      "sintesi.forza1 = 'Brand, comunicazione e rappresentazione' 3,23")
check(ms.get("sintesi.forza3.nome") == "Cultura e comportamenti",
      "sintesi.forza3 = 'Cultura e comportamenti'")
check(ms.get("sintesi.rafforzare1.nome") == "Innovazione, ricerca e sviluppo"
      and ms.get("sintesi.rafforzare1.punteggio") == "1,99",
      "sintesi.rafforzare1 = 'Innovazione, ricerca e sviluppo' 1,99 (il più basso)")
check(ms.get("sintesi.rafforzare3.punteggio") == "2,25", "sintesi.rafforzare3 = 2,25")

prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
sl.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "{{sintesi.tabella_forza}}"
sl.shapes.add_textbox(Inches(6), Inches(1), Inches(3), Inches(1)).text_frame.text = "{{sintesi.forza2.nome}}"
b7, s7 = fill_pptx(_save(prs), ms, details=det_s)
p7 = Presentation(b7)
t7 = [sh for sh in p7.slides[0].shapes if sh.has_table]
check(len(t7) == 1, "{{sintesi.tabella_forza}} sostituito con una tabella")
if t7:
    gf = t7[0]
    t = gf.table
    check(t.cell(0, 0).text == "PUNTI DI FORZA" and t.cell(0, 0).is_merge_origin,
          "intestazione 'PUNTI DI FORZA' unita su tutta la tabella")
    check(abs(gf.width - Cm(13.49)) < Cm(0.02) and abs(gf.height - Cm(7.11)) < Cm(0.02),
          "tabella 13,49 x 7,11 cm")
    check(t.cell(0, 0).fill.fore_color.rgb == _rgb("7D4199"), "titolo viola #7d4199")
    check(t.cell(1, 0).fill.fore_color.rgb == _rgb("F0E8EE")
          and t.cell(2, 0).fill.fore_color.rgb == _rgb("DFCDDC"), "righe alternate lilla 1 / lilla 2")
    r0 = t.cell(1, 0).text_frame.paragraphs[0].runs[0].font
    check(r0.name == "Raleway" and r0.size == Pt(16), "testo Raleway 16")
    r1 = t.cell(1, 1).text_frame.paragraphs[0].runs[0].font
    check(r1.bold and r1.color.rgb == _rgb("FFFFFF") and t.cell(1, 1).text == "3,23",
          "punteggio in grassetto bianco: '3,23'")
txt7 = all_text(p7)
check("Governance e leadership" in txt7 and "{{" not in txt7, "segnaposto testuale sintesi sostituito")

print("== 11. Grafici alla misura della grafica ==")
prs = Presentation()
sl = prs.slides.add_slide(prs.slide_layouts[6])
sl.shapes.add_textbox(Cm(19.2), Cm(3.2), Cm(2), Cm(1)).text_frame.text = "{{radar.aree}}"
b8, _ = fill_pptx(_save(prs), {"strategia.risultato": "3 - ORBITA", "cultura.risultato": "2 - ROTTA",
                                "processi.risultato": "3 - ORBITA", "mercato.risultato": "2 - ROTTA"})
pic = [sh for sh in Presentation(b8).slides[0].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
check(len(pic) == 1 and abs(pic[0].width - Cm(14.15)) < Cm(0.02)
      and abs(pic[0].height - Cm(12.55)) < Cm(0.02),
      "radar aree 14,15 x 12,55 cm anche con un segnaposto più piccolo")
check(bool(pic) and pic[0].left == Cm(19.2) and pic[0].top == Cm(3.2),
      "radar con l'angolo in alto a sinistra sul segnaposto")

print("== 12. Contenuti mod2 (matrice, radar, descrizioni) ==")
from mod2 import deia_core as core
from mod2.report_pptx import elementi_pptx
from PIL import Image

EXPORT = ROOT / "01qualtrix_output_finale.xlsx"
check(core.CODICI.get("RR") == "Recruiting & Retention" and "HR" not in core.CODICI,
      "tema HR rinominato RR 'Recruiting & Retention'")
_, temi_g, _ = core.leggi_valori_grafici(EXPORT)
check("Recruiting & Retention" in temi_g and "Onboarding & Retention" not in temi_g,
      "radar: 'Onboarding & Retention' mostrato come 'Recruiting & Retention'")
xlsx = EXPORT.read_bytes()
survey = core.leggi_survey(io.BytesIO(xlsx), riga=core.elenca_rispondenti(io.BytesIO(xlsx))[0][0])
righe, _, azienda_y = core.costruisci_matrice(survey, core.leggi_reporting(io.BytesIO(xlsx)))
commenti = core.leggi_commenti(ROOT / "mod2" / "Y_commenti_dinamici.xlsx")
check(commenti.get(("Recruiting & Retention", 3), "") != "",
      "descrizioni: 'Retention & Onboarding' della libreria agganciato a Recruiting & Retention")
imm, tab = elementi_pptx(righe, xlsx, azienda_y, commenti)
check(set(imm) == {"radar_reporting.azienda", "radar_reporting.settore", "radar_diversita.azienda",
                   "radar_diversita.settore", "matrice.grafico"}, "4 radar + grafico matrice generati")
check(set(tab) == {"matrice.tabella", "matrice.legenda", "descrizioni.tabella1",
                   "descrizioni.tabella2"}, "tabelle matrice, legenda, descrizioni 1/2 generate")


def _cm(png):
    im = Image.open(png)
    png.seek(0)
    return tuple(round(v / im.info["dpi"][0] * 2.54, 1) for v in im.size)


check(_cm(imm["radar_reporting.azienda"]) == (16.7, 10.5), "radar benchmark 16,7 x 10,5 cm")
check(_cm(imm["matrice.grafico"]) == (12.2, 11.8), "grafico matrice 12,2 x 11,8 cm")
check([r[0] for r in tab["matrice.tabella"]["rows"]][:2] == ["F", "RR"],
      "tabella matrice con i codici dei temi (F, RR, ...)")
from mod2.report_pptx import tabella_matrice

quattro = [{"Codice": c, "X praticata": x, "Y comunicata": y, "Quadrante": core.quadrante(x, y)}
           for c, x, y in (("F", 1.86, 4.0), ("RR", 2.56, 3.0), ("E", 2.05, 2.0), ("ND", 3.1, 2.0))]
check(tabella_matrice(quattro)["row_colors"] == ["#DCEAF7", "#FAE4F7", "#CAC0DC", "#D9F2D0"],
      "colori quadranti: Sovraesposizione celeste, Allineamento rosa, Area fragile viola, "
      "Potenziale nascosto verde")

print("== 13. Report completo sul template di esempio ==")
from mod1.pptx_filler import mapping_from_survey
from pptx.oxml.ns import qn

mapping_r, details_r = mapping_from_survey(EXPORT, BASE / "deia_mapping_GM.xlsx", with_details=True)
b9, s9 = fill_pptx(TEMPLATE, mapping_r, details=details_r, immagini_extra=imm, tabelle_extra=tab)
p9 = Presentation(b9)
txt9 = all_text(p9)
check(s9["n_non_risolti"] == 0 and "{{" not in txt9, "report completo: nessun segnaposto rimasto")
pics9 = [sh for s in p9.slides for sh in s.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
check(len(pics9) == 7, f"7 grafici (radar, sunburst, 4 benchmark, matrice): trovati {len(pics9)}")
tabs9 = {sh.table.cell(0, 0).text for s in p9.slides for sh in s.shapes if sh.has_table}
check({"PUNTI DI FORZA", "AREE DA RAFFORZARE", "Tema", "SIGLE"} <= tabs9,
      "tabelle Sintesi, descrizioni/matrice e legenda presenti")
leg = next(sh.table for s in p9.slides for sh in s.shapes
           if sh.has_table and sh.table.cell(0, 0).text == "SIGLE")
leg_tc = leg.cell(2, 1)._tc.tcPr
check(leg_tc.find(qn("a:lnL")).find(qn("a:noFill")) is not None
      and leg_tc.find(qn("a:lnB")).find(qn("a:solidFill"))[0].get("val") == "E3E3E3"
      and leg.cell(0, 1)._tc.tcPr.find(qn("a:lnB")).find(qn("a:solidFill"))[0].get("val")
      == "2B2B2B", "legenda: solo righe orizzontali, linea scura sotto l'intestazione")
mat = next(sh.table for s in p9.slides for sh in s.shapes
           if sh.has_table and sh.table.cell(0, 1).text == "Maturità DEIA")
ln = mat.cell(1, 1)._tc.tcPr.find(qn("a:lnL"))
check(ln is not None and ln.find(qn("a:solidFill"))[0].get("val") == "2B2B2B",
      "tabella matrice: contorno celle #2b2b2b")
check(mat.cell(0, 0).fill.fore_color.rgb == _rgb("F78F1E"), "tabella matrice: titoli arancio #f78f1e")
b9.seek(0)
(ROOT / "template_esempio_compilato.pptx").write_bytes(b9.getvalue())

print("\nJSON valido:", end=" ")
json.loads((BASE / "deia_framework.json").read_text(encoding="utf-8"))
print("sì")

print("\nRISULTATO:", "TUTTO OK ✅" if ok else "CI SONO FALLIMENTI ❌")
raise SystemExit(0 if ok else 1)
