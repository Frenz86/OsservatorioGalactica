# -*- coding: utf-8 -*-
"""
Logica di compilazione del PowerPoint (indipendente da Streamlit, così è
testabile da sola).

Funzioni principali:
  - load_mapping(xlsx, regenerate=False) -> dict {segnaposto: testo}
  - extract_placeholders(pptx)           -> set di segnaposto presenti nel file
  - fill_pptx(pptx, mapping)             -> (BytesIO compilato, stats)

Gestisce in modo robusto:
  - segnaposto {{chiave}} spezzati su più "run" dentro lo stesso paragrafo
  - testo dentro tabelle
  - forme raggruppate (group shapes), in modo ricorsivo
"""
import io
import math
import re
import unicodedata
from pathlib import Path

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Emu, Pt

# backend headless: radar e sunburst sono disegnati con matplotlib
try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as _plt
    from matplotlib import font_manager as _fm
    from matplotlib.patches import Wedge as _Wedge
    _HAS_MPL = True
except Exception:                       # matplotlib assente -> grafici saltati
    _HAS_MPL = False

# --- font della grafica Galactica -----------------------------------------
# Raleway (licenza OFL) e' incluso nel repo e registrato in matplotlib: cosi'
# i grafici escono in Raleway su qualsiasi server, anche senza il font
# installato nel sistema. Le tabelle native PowerPoint usano lo stesso nome
# font e lo prendono dal PC di chi apre il file.
FONT = "Raleway"
_FONT_DIR = Path(__file__).resolve().parents[1] / "assets" / "fonts"


def _registra_font():
    """Registra i TTF di assets/fonts in matplotlib. Ritorna la lista di
    famiglie da usare (Raleway se presente, poi il fallback di matplotlib)."""
    if not _HAS_MPL:
        return []
    trovato = False
    for ttf in sorted(_FONT_DIR.glob("*.ttf")):
        try:
            _fm.fontManager.addfont(str(ttf))
            trovato = True
        except Exception:
            pass
    return [FONT, "DejaVu Sans"] if trovato else ["DejaVu Sans"]


_FONT_FAMILY = _registra_font()

# i PNG dei grafici portano la propria risoluzione: in slide vengono inseriti
# alla dimensione fisica prevista dalla grafica (vedi _swap_shape_with_image)
_DPI = 300
_CM = 1 / 2.54                          # pollici per centimetro

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")

# le 4 aree dell'assessment, nell'ordine usato dal radar
AREA_ORDER = ("strategia", "cultura", "processi", "mercato")

# codici domanda esclusi dal calcolo degli score (peso nullo nella mappatura
# originale). Dal foglio "Metodologia calcolo": "PQ19 è presente nella survey
# e nella mappatura ma non ha peso PMI/GRANDI" -> va esclusa.
_PESO_ZERO_COD = {"PQ19"}


# ----------------------------------------------------------------- Excel -> mapping
def _records(ws):
    """Legge un foglio come lista di dict, header in prima riga (lower/strip)."""
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [(str(h).strip().lower() if h is not None else "") for h in rows[0]]
    out = []
    for row in rows[1:]:
        if all(c is None or str(c).strip() == "" for c in row):
            continue
        out.append({h: row[i] for i, h in enumerate(headers) if h})
    return out


def _read_scala(wb):
    """{livello: (nome, descrizione)} dal foglio 'Scala', se presente."""
    scala = {}
    if "Scala" in wb.sheetnames:
        for rec in _records(wb["Scala"]):
            lv = rec.get("livello")
            if lv is None:
                continue
            nome = str(rec.get("nome", "")).strip()
            desc = "" if rec.get("descrizione") is None else str(rec["descrizione"]).strip()
            scala[int(lv)] = (nome, desc)
    return scala


def _derive_panoramica(mapping, scala):
    """Inietta i segnaposto panoramica.* : il livello macro aggregato
    (media dei livelli delle 4 aree). scala: {livello: (nome, descrizione)}.

    Le aree si riconoscono perché l'id NON contiene '_' (i sottogruppi sì),
    quindi la funzione è indipendente dalla fonte del mapping.
    """
    livelli = []
    for key, val in mapping.items():
        if not key.endswith(".risultato"):
            continue
        aid = key[: -len(".risultato")]
        if "_" in aid:                       # salta i sottogruppi
            continue
        m = re.match(r"\s*(\d+)", str(val))
        if m:
            livelli.append(int(m.group(1)))
    if not livelli or not scala:
        return
    avg = sum(livelli) / len(livelli)
    macro = max(1, min(4, int(avg + 0.5)))   # arrotondamento half-up, clamp 1..4
    nome = scala.get(macro, ("", ""))[0] or str(macro)
    desc = scala.get(macro, ("", ""))[1] or ""
    mapping["panoramica.risultato"] = f"{macro} - {nome}"
    mapping["panoramica.livello_medio"] = f"{avg:.2f}".replace(".", ",") + " / 4"
    mapping["panoramica.descrizione"] = desc


def _area_scores(mapping):
    """[(nome, livello)] delle 4 aree, ricavati dai <area>.risultato nel mapping."""
    scores = []
    for aid in AREA_ORDER:
        m = re.match(r"\s*(\d+)", str(mapping.get(f"{aid}.risultato", "")))
        scores.append((aid.upper(), int(m.group(1)) if m else 0))
    return scores


# ----------------------------------------------------- survey Qualtrics (reale)
# Soglie ufficiali score -> livello (dal foglio "Metodologia calcolo"):
#   1 (Deriva)   1,00-1,50
#   2 (Rotta)    1,51-2,50
#   3 (Orbita)   2,51-3,50
#   4 (Gravità)  > 3,50
def _score_to_level(score):
    if score <= 1.50:
        return 1
    if score <= 2.50:
        return 2
    if score <= 3.50:
        return 3
    return 4


def _build_details(n_resp, area_scores, sub_scores, scala,
                   nome_by_id, sub_area_nome, per_rispondente):
    """Assembla il riepilogo numerico dei calcoli (per l'export Excel).

    area_scores/sub_scores: {id: score medio}; per_rispondente: lista di
    {id_area: score} (uno per rispondente, solo aree)."""
    def _lv_nome(lv):
        return scala.get(lv, (str(lv), ""))[0]

    aree = []
    for aid in AREA_ORDER:
        if aid in area_scores:
            sc = area_scores[aid]
            lv = _score_to_level(sc)
            aree.append({"id": aid, "nome": nome_by_id.get(aid, aid.upper()),
                         "score": round(sc, 4), "livello": lv,
                         "nome_livello": _lv_nome(lv)})
    sottogruppi = []
    for sid in sorted(sub_scores, key=lambda s: nome_by_id.get(s, s)):
        sc = sub_scores[sid]
        lv = _score_to_level(sc)
        sottogruppi.append({"id": sid, "nome": nome_by_id.get(sid, sid),
                            "area": sub_area_nome.get(sid, ""),
                            "score": round(sc, 4), "livello": lv,
                            "nome_livello": _lv_nome(lv)})
    panoramica = {}
    if area_scores:
        overall = sum(area_scores.values()) / len(area_scores)
        macro = _score_to_level(overall)
        panoramica = {"score": round(overall, 4), "livello": macro,
                      "nome_livello": _lv_nome(macro)}
    return {"n_rispondenti": n_resp, "aree": aree, "sottogruppi": sottogruppi,
            "panoramica": panoramica, "per_rispondente": per_rispondente or []}


# ------------------------------------------------- slide "Sintesi" (forza/deboli)
SINTESI_N = 3                           # sottogruppi per tabella

# grafica Galactica (PDF "Report in grafica"): titolo viola / rosa, righe
# alternate lilla 1 / lilla 2, numeri in grassetto bianco su fondo del titolo
SINTESI_TABELLE = {
    "forza": ("PUNTI DI FORZA", "7D4199"),
    "rafforzare": ("AREE DA RAFFORZARE", "E73E97"),
}
LILLA = ("F0E8EE", "DFCDDC")            # righe alternate delle tabelle


def _it(v, dec=2):
    """Numero in formato italiano (virgola decimale)."""
    return f"{v:.{dec}f}".replace(".", ",")


def _frase(nome):
    """'Brand, Comunicazione e Rappresentazione' -> 'Brand, comunicazione e rappresentazione'."""
    nome = str(nome).strip()
    return nome[:1].upper() + nome[1:].lower()


def _sintesi(details):
    """{'forza': [sottogruppi col punteggio piu' alto], 'rafforzare': [piu'
    basso]}: SINTESI_N per lista, a parita' di punteggio in ordine di nome."""
    subs = [s for s in (details or {}).get("sottogruppi", []) if s.get("score") is not None]
    forza = sorted(subs, key=lambda s: (-s["score"], s["nome"]))[:SINTESI_N]
    rafforzare = sorted(subs, key=lambda s: (s["score"], s["nome"]))[:SINTESI_N]
    return {"forza": forza, "rafforzare": rafforzare}


def _sintesi_mapping(details):
    """Segnaposto testuali della slide Sintesi:
    {{sintesi.forza1.nome}} / {{sintesi.forza1.punteggio}} ... e
    {{sintesi.rafforzare1.nome}} / {{sintesi.rafforzare1.punteggio}} ..."""
    out = {}
    for tipo, subs in _sintesi(details).items():
        for i, s in enumerate(subs, 1):
            out[f"sintesi.{tipo}{i}.nome"] = _frase(s["nome"])
            out[f"sintesi.{tipo}{i}.punteggio"] = _it(s["score"])
    return out


def _tabelle_sintesi(details):
    """Tabelle native della slide Sintesi, per i marcatori
    {{sintesi.tabella_forza}} e {{sintesi.tabella_rafforzare}}."""
    tabelle = {}
    for tipo, subs in _sintesi(details).items():
        if not subs:
            continue
        titolo, colore = SINTESI_TABELLE[tipo]
        tabelle[f"sintesi.tabella_{tipo}"] = {
            "headers": [titolo, ""],
            "merge_header": True,
            "rows": [[_frase(s["nome"]), _it(s["score"])] for s in subs],
            "size_cm": (13.49, 7.11),
            "col_widths_cm": [11.0, 2.49],
            "font": FONT,
            "header_fill": colore,
            "header_font": {"size": 18, "bold": True, "color": "FFFFFF", "caps": True},
            "body_font": {"size": 16, "color": "000000"},
            "row_colors": [LILLA[i % 2] for i in range(len(subs))],
            # "Font numeri: raleway grassetto bianco 16": il bianco e' leggibile
            # solo su fondo scuro, quindi la colonna punteggio prende il colore
            # del titolo
            "col_fill": {1: colore},
            "col_font": {1: {"size": 16, "bold": True, "color": "FFFFFF"}},
            "col_align": {1: "center"},
            "border": "FFFFFF",
            "body_anchor": "middle",
        }
    return tabelle


def build_calc_workbook(details):
    """Crea un Excel leggibile con le medie (aree, sottogruppi, panoramica e
    dettaglio per rispondente) che alimentano il PowerPoint."""
    wb = Workbook()

    def style_header(ws, row, values):
        for c, v in enumerate(values, 1):
            cell = ws.cell(row=row, column=c, value=v)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="F2F2F2")

    # --- Panoramica ---
    ws = wb.active
    ws.title = "Panoramica"
    pan = details.get("panoramica", {})
    ws["A1"] = "Numero rispondenti"
    ws["B1"] = details.get("n_rispondenti")
    ws["A2"] = "Livello macro"
    ws["B2"] = f"{pan.get('livello', '')} - {pan.get('nome_livello', '')}".strip(" -")
    ws["C2"] = pan.get("score")
    ws["C2"].number_format = "0.00"
    ws["C1"] = "Score medio"
    style_header(ws, 4, ["Area", "Score medio", "Livello", "Nome livello"])
    r = 5
    for a in details.get("aree", []):
        ws.cell(r, 1, a["nome"])
        ws.cell(r, 2, a["score"]).number_format = "0.00"
        ws.cell(r, 3, a["livello"])
        ws.cell(r, 4, a["nome_livello"])
        r += 1
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 14
    ws.freeze_panes = "A5"

    # --- Sottogruppi ---
    ws2 = wb.create_sheet("Sottogruppi")
    style_header(ws2, 1, ["Area", "Sottogruppo", "Score medio", "Livello", "Nome livello"])
    r = 2
    for s in details.get("sottogruppi", []):
        ws2.cell(r, 1, s["area"])
        ws2.cell(r, 2, s["nome"])
        ws2.cell(r, 3, s["score"]).number_format = "0.00"
        ws2.cell(r, 4, s["livello"])
        ws2.cell(r, 5, s["nome_livello"])
        r += 1
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 42
    ws2.freeze_panes = "A2"

    # --- Per rispondente (score delle 4 aree) ---
    pr = details.get("per_rispondente", [])
    aree = details.get("aree", [])
    if pr and aree:
        ws3 = wb.create_sheet("Per rispondente")
        style_header(ws3, 1, ["Rispondente"] + [a["nome"] for a in aree])
        for j, resp in enumerate(pr, 1):
            ws3.cell(j + 1, 1, j)
            for k, a in enumerate(aree, 2):
                v = resp.get(a["id"])
                if v is not None:
                    ws3.cell(j + 1, k, round(v, 4)).number_format = "0.00"
        ws3.column_dimensions["A"].width = 12
        ws3.freeze_panes = "B2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _norm_label(s):
    """Normalizza per match case/accenti/punteggiatura insensibile."""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = s.lower()
    return re.sub(r"[^a-z0-9]", "", s)


def _libreria_lookup(wb_map):
    """{norm(nome): (id, tipo)} dalla Libreria, per ricondurre le colonne
    'Score ...' della survey agli id usati dai segnaposto."""
    out = {}
    if "Libreria" not in wb_map.sheetnames:
        return out
    for rec in _records(wb_map["Libreria"]):
        _id = str(rec.get("id", "")).strip()
        nome = str(rec.get("nome", "")).strip()
        tipo = str(rec.get("tipo", "")).strip().lower()
        if nome and _id:
            out[_norm_label(nome)] = (_id, tipo)
    return out


def _has_score_columns(wb):
    """True se un foglio ha colonne che iniziano con 'Score ' (formato Qualtrics)."""
    for name in wb.sheetnames:
        hdr = next(wb[name].iter_rows(values_only=True), None)
        if hdr and any(str(c).strip().lower().startswith("score ") for c in hdr if c):
            return True
    return False


def mapping_from_qualtrics(input_wb, mapping_xlsx):
    """Mapping dalla survey Qualtrics reale.

    Colonne attese: 'Score <area>' e 'Score <area> - <sottogruppo>'.
    Aggrega per MEDIA degli score su tutti i rispondenti, deriva il livello
    con le soglie ufficiali (_score_to_level), poi costruisce i segnaposto
    <id>.risultato (+ .commento per le aree / .attivita per i sottogruppi) e
    la panoramica aggregata sulla media degli score delle 4 aree.
    """
    wb_map = load_workbook(mapping_xlsx, data_only=True)
    scala = _read_scala(wb_map)                       # {liv: (nome, desc)}

    testo_by_id_lv = {}                               # (id, liv) -> testo
    nome_by_id = {}                                   # id -> nome (umano)
    if "Libreria" in wb_map.sheetnames:
        for rec in _records(wb_map["Libreria"]):
            _id = str(rec.get("id", "")).strip()
            lv = rec.get("livello")
            nm = str(rec.get("nome", "")).strip()
            if _id and nm:
                nome_by_id.setdefault(_id, nm)
            if not _id or lv is None:
                continue
            testo_by_id_lv[(_id, int(lv))] = (
                "" if rec.get("testo") is None else str(rec["testo"])
            )
    lookup = _libreria_lookup(wb_map)                 # norm(nome) -> (id, tipo)

    # --- trova il foglio con le colonne 'Score ...' ---
    ws = None
    for name in input_wb.sheetnames:
        cand = input_wb[name]
        hdr = next(cand.iter_rows(values_only=True), ())
        hdr = [str(c).strip() if c is not None else "" for c in hdr]
        if any(h.lower().startswith("score ") for h in hdr):
            ws = cand
            break
    if ws is None:
        raise ValueError("Nessun foglio con colonne 'Score ...' nella survey.")

    rows = list(ws.iter_rows(values_only=True))
    headers = [str(c).strip() if c is not None else "" for c in rows[0]]

    # --- mappa ogni colonna Score -> (id, tipo) tramite il nome su Libreria ---
    score_cols = {}                                   # col_idx -> (id, tipo)
    sub_area_nome = {}                                # id sottogruppo -> nome area
    for ci, h in enumerate(headers):
        if not h.lower().startswith("score "):
            continue
        label = h[len("score "):].strip()
        if " - " in label:
            area_part, sub = label.split(" - ", 1)
            area_part, sub = area_part.strip(), sub.strip()
        else:
            area_part = sub = label
        hit = lookup.get(_norm_label(sub))
        if hit:
            sid, tipo = hit
            score_cols[ci] = hit
            if tipo != "area":
                sub_area_nome[sid] = area_part
    tipo_by_sid = {sid: tipo for sid, tipo in score_cols.values()}

    # --- media degli score per id su tutti i rispondenti (skip righe metadati) ---
    sums = {}                                         # id -> [score...]
    for row in rows[1:]:
        for ci, (sid, _tipo) in score_cols.items():
            v = row[ci] if ci < len(row) else None
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                sums.setdefault(sid, []).append(float(v))

    mapping = {}
    area_scores, sub_scores = {}, {}                  # id -> score medio
    for sid, vals in sums.items():
        mean = sum(vals) / len(vals)
        lv = _score_to_level(mean)
        nome_liv = scala.get(lv, (str(lv), ""))[0]
        mapping[f"{sid}.risultato"] = f"{lv} - {nome_liv}"
        if tipo_by_sid.get(sid) == "area":
            area_scores[sid] = mean
            mapping[f"{sid}.commento"] = testo_by_id_lv.get((sid, lv), "")
        else:
            sub_scores[sid] = mean
            mapping[f"{sid}.attivita"] = testo_by_id_lv.get((sid, lv), "")

    # --- panoramica aggregata: media degli score delle 4 aree -> livello macro ---
    if area_scores and scala:
        overall = sum(area_scores.values()) / len(area_scores)
        macro = _score_to_level(overall)
        nome = scala.get(macro, ("", ""))[0] or str(macro)
        desc = scala.get(macro, ("", ""))[1] or ""
        mapping["panoramica.risultato"] = f"{macro} - {nome}"
        mapping["panoramica.livello_medio"] = (
            f"{overall:.2f}".replace(".", ",") + " / 4"
        )
        mapping["panoramica.descrizione"] = desc

    # --- dettaglio numerico (per export) ---
    area_ids = [a for a in AREA_ORDER if a in sums]
    n_resp = max((len(sums[a]) for a in area_ids), default=0)
    per_rispondente = [
        {a: sums[a][j] for a in area_ids if j < len(sums[a])}
        for j in range(n_resp)
    ]
    details = _build_details(n_resp, area_scores, sub_scores, scala,
                             nome_by_id, sub_area_nome, per_rispondente)
    mapping.update(_sintesi_mapping(details))
    return mapping, details


# ----------------------------------------------------- survey Qualtrics RAW
def _read_mappatura(wb_map):
    """{cod: (categoria, sottogruppo, peso_pmi, peso_grandi)} dal foglio dei
    pesi ('Mappatura' oppure 'Mappatura utilizzata'). Vuoto se assente."""
    name = None
    for cand in ("Mappatura", "Mappatura utilizzata"):
        if cand in wb_map.sheetnames:
            name = cand
            break
    if name is None:
        return {}
    out = {}

    def _num(rec, key):
        v = rec.get(key)
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    for rec in _records(wb_map[name]):
        cod = str(rec.get("cod.", "") or rec.get("cod", "")).strip()
        if not cod:
            continue
        out[cod] = (
            str(rec.get("categoria", "")).strip(),
            str(rec.get("sottogruppo", "")).strip(),
            _num(rec, "peso pmi"),
            _num(rec, "peso grandi"),
        )
    return out


def _a3_to_tipo(a3):
    """PMI / GRANDI dalla fascia di dipendenti (colonna A3).
    Metodologia: PMI se classe sotto i 250 dipendenti, GRANDI altrimenti."""
    s = str(a3).lower() if a3 is not None else ""
    if any(k in s for k in ("250", "500", "1000", "più", "oltre")):
        return "GRANDI"
    return "PMI"


def _has_raw_questions(wb):
    """True se la survey ha colonne domanda CQ/PQ/SQ/MQ e NESSUNA colonna
    'Score ' precalcolata (formato raw da ricalcolare)."""
    if _has_score_columns(wb):
        return False
    for name in wb.sheetnames:
        hdr = next(wb[name].iter_rows(values_only=True), None)
        if hdr and any(re.match(r"^(CQ|PQ|SQ|MQ)\d", str(c).strip())
                       for c in hdr if c):
            return True
    return False


def mapping_from_raw(raw_wb, mapping_xlsx):
    """Mapping dalla survey Qualtrics RAW (solo risposte alle domande, senza
    colonne Score/Livello già calcolate).

    Ricalcola gli score pesati (score = Σ risposta×peso / Σ peso) usando la
    mappatura domanda->area/sottogruppo + Peso PMI/GRANDI; il Tipo impresa
    (PMI/GRANDI) è derivato dalla fascia di dipendenti (A3). PQ19 esclusa
    (vedi _PESO_ZERO_COD). Più rispondenti aggregati per media.
    """
    wb_map = load_workbook(mapping_xlsx, data_only=True)
    scala = _read_scala(wb_map)

    testo_by_id_lv = {}                               # (id, liv) -> testo
    nome_by_id = {}                                   # id -> nome (umano)
    if "Libreria" in wb_map.sheetnames:
        for rec in _records(wb_map["Libreria"]):
            _id = str(rec.get("id", "")).strip()
            lv = rec.get("livello")
            nm = str(rec.get("nome", "")).strip()
            if _id and nm:
                nome_by_id.setdefault(_id, nm)
            if not _id or lv is None:
                continue
            testo_by_id_lv[(_id, int(lv))] = (
                "" if rec.get("testo") is None else str(rec["testo"])
            )
    lookup = _libreria_lookup(wb_map)                 # norm(nome) -> (id, tipo)
    mapp = _read_mappatura(wb_map)                    # cod -> (cat, sub, pmi, grand)
    if not mapp:
        raise ValueError(
            "Mappatura pesi mancante: nel file DEIA serve un foglio 'Mappatura' "
            "(Cod.|Categoria|Sottogruppo|Peso PMI|Peso GRANDI) per ricalcolare "
            "la survey raw."
        )

    # --- trova il foglio con le colonne domanda ---
    ws = None
    for name in raw_wb.sheetnames:
        hdr = next(raw_wb[name].iter_rows(values_only=True), ())
        hdr_s = [str(c).strip() if c is not None else "" for c in hdr]
        if any(re.match(r"^(CQ|PQ|SQ|MQ)\d", h) for h in hdr_s):
            ws = raw_wb[name]
            break
    if ws is None:
        raise ValueError("Nessun foglio con domande CQ/PQ/SQ/MQ nella survey raw.")
    rows = list(ws.iter_rows(values_only=True))
    headers = [str(c).strip() if c is not None else "" for c in rows[0]]
    idx = {}
    for i, h in enumerate(headers):
        idx.setdefault(h, i)
    a3i = idx.get("A3")

    # cod domanda -> indice colonna
    qcol = {}
    for cod in mapp:
        ci = idx.get(cod)
        if ci is None:                                # match tollerante sugli spazi
            for h, i in idx.items():
                if h.replace(" ", "") == cod.replace(" ", ""):
                    ci = i
                    break
        if ci is not None:
            qcol[cod] = ci

    def _num(v):
        if isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            return float(v)
        try:
            return float(str(v).strip())
        except (ValueError, TypeError):
            return None

    # rispondenti = righe con almeno una risposta numerica (salta header/testo)
    resp_rows = []
    for r in rows[1:]:
        if any(_num(r[ci]) is not None for ci in qcol.values() if ci < len(r)):
            resp_rows.append(r)

    area_acc, sub_acc = {}, {}                        # id -> [score per rispondente]
    sub_area_nome = {}                                # id sottogruppo -> nome area
    per_rispondente = []                              # [{id_area: score}] per rispondente
    for r in resp_rows:
        tipo = _a3_to_tipo(r[a3i]) if a3i is not None and a3i < len(r) else "PMI"
        by_cat, by_sub = {}, {}
        for cod, ci in qcol.items():
            if cod in _PESO_ZERO_COD:
                continue
            cat, sub, pmi, grand = mapp[cod]
            peso = pmi if tipo == "PMI" else grand
            if peso is None:
                continue
            a = _num(r[ci]) if ci < len(r) else None
            if a is None:
                continue
            nc, dc = by_cat.get(cat, (0.0, 0.0))
            by_cat[cat] = (nc + a * peso, dc + peso)
            key = (cat, sub)
            ns, ds = by_sub.get(key, (0.0, 0.0))
            by_sub[key] = (ns + a * peso, ds + peso)
        resp_areas = {}
        for cat, (n_, d_) in by_cat.items():
            aid = lookup.get(_norm_label(cat), (None, None))[0]
            if aid and d_:
                area_acc.setdefault(aid, []).append(n_ / d_)
                resp_areas[aid] = n_ / d_
        for (cat, sub), (n_, d_) in by_sub.items():
            sid = lookup.get(_norm_label(sub), (None, None))[0]
            if sid and d_:
                sub_acc.setdefault(sid, []).append(n_ / d_)
                sub_area_nome[sid] = cat
        per_rispondente.append(resp_areas)

    mapping = {}
    area_scores, sub_scores = {}, {}
    for aid, vals in area_acc.items():
        mean = sum(vals) / len(vals)
        area_scores[aid] = mean
        lv = _score_to_level(mean)
        nome_liv = scala.get(lv, (str(lv), ""))[0]
        mapping[f"{aid}.risultato"] = f"{lv} - {nome_liv}"
        mapping[f"{aid}.commento"] = testo_by_id_lv.get((aid, lv), "")
    for sid, vals in sub_acc.items():
        mean = sum(vals) / len(vals)
        sub_scores[sid] = mean
        lv = _score_to_level(mean)
        nome_liv = scala.get(lv, (str(lv), ""))[0]
        mapping[f"{sid}.risultato"] = f"{lv} - {nome_liv}"
        mapping[f"{sid}.attivita"] = testo_by_id_lv.get((sid, lv), "")

    if area_scores and scala:
        overall = sum(area_scores.values()) / len(area_scores)
        macro = _score_to_level(overall)
        nome = scala.get(macro, ("", ""))[0] or str(macro)
        desc = scala.get(macro, ("", ""))[1] or ""
        mapping["panoramica.risultato"] = f"{macro} - {nome}"
        mapping["panoramica.livello_medio"] = f"{overall:.2f}".replace(".", ",") + " / 4"
        mapping["panoramica.descrizione"] = desc

    details = _build_details(len(resp_rows), area_scores, sub_scores, scala,
                             nome_by_id, sub_area_nome, per_rispondente)
    mapping.update(_sintesi_mapping(details))
    return mapping, details


def _mapping_from_sheet(ws):
    mapping = {}
    for rec in _records(ws):
        key = rec.get("segnaposto")
        if key is None:
            continue
        key = str(key).strip()
        if key:
            mapping[key] = "" if rec.get("testo") is None else str(rec["testo"])
    return mapping


def _mapping_from_levels(wb):
    """Ricostruisce il mapping da Assessment + Libreria + Scala (dinamico)."""
    scala = _read_scala(wb)  # {livello: (nome, descrizione)}

    libreria = {}  # (id, livello) -> testo ; e tipo per id
    tipo_by_id = {}
    for rec in _records(wb["Libreria"]):
        _id = str(rec.get("id", "")).strip()
        lv = rec.get("livello")
        if not _id or lv is None:
            continue
        libreria[(_id, int(lv))] = "" if rec.get("testo") is None else str(rec["testo"])
        tipo_by_id[_id] = str(rec.get("tipo", "")).strip().lower()

    mapping = {}
    for rec in _records(wb["Assessment"]):
        _id = str(rec.get("id", "")).strip()
        lv = rec.get("livello")
        if not _id or lv is None:
            continue
        lv = int(lv)
        nome_liv = scala.get(lv, (str(lv), ""))[0]
        mapping[f"{_id}.risultato"] = f"{lv} - {nome_liv}"
        tipo = tipo_by_id.get(_id, "")
        campo = "commento" if tipo == "area" else "attivita"
        mapping[f"{_id}.{campo}"] = libreria.get((_id, lv), "")
    _derive_panoramica(mapping, scala)
    return mapping


def load_mapping(xlsx, regenerate=False):
    """xlsx: path o file-like. regenerate=True ricostruisce da Assessment+Libreria."""
    wb = load_workbook(xlsx, data_only=True)
    if not regenerate and "Mapping" in wb.sheetnames:
        m = _mapping_from_sheet(wb["Mapping"])
        if m:
            _derive_panoramica(m, _read_scala(wb))
            return m
    if "Assessment" in wb.sheetnames and "Libreria" in wb.sheetnames:
        return _mapping_from_levels(wb)            # panoramica già inclusa
    if "Mapping" in wb.sheetnames:
        m = _mapping_from_sheet(wb["Mapping"])
        _derive_panoramica(m, _read_scala(wb))
        return m
    raise ValueError(
        "Excel non valido: serve un foglio 'Mapping' (segnaposto|testo) "
        "oppure i fogli 'Assessment' + 'Libreria'."
    )


def mapping_from_survey(input_xlsx, mapping_xlsx, with_details=False):
    """
    Costruisce il mapping dai risultati della survey.

    Riconosce automaticamente due formati di input:
      - Qualtrics RAW: solo risposte alle domande CQ/PQ/SQ/MQ (nessuno Score
        precalcolato). Score ricalcolati con pesi PMI/GRANDI (vedi
        mapping_from_raw). Esempio: 'Galactica Prova_...xlsx'.
      - Qualtrics con Score: colonne 'Score <area>' / 'Score <area> - <sottogruppo>'
        con più rispondenti, aggregati per media (vedi mapping_from_qualtrics).
        Esempio: 'Galactica_Prova_calcolo score.xlsx'.

    mapping_xlsx: deia_mapping_GM.xlsx con i fogli Libreria, Scala e (per la
    survey raw) Mappatura.

    Se with_details=True ritorna (mapping, details) dove details è il riepilogo
    numerico delle medie (per l'export Excel).
    """
    wb_in = load_workbook(input_xlsx, data_only=True)

    # --- formato Qualtrics RAW (solo risposte, score da ricalcolare) ---------
    if _has_raw_questions(wb_in):
        mapping, details = mapping_from_raw(wb_in, mapping_xlsx)
    # --- formato Qualtrics con Score già calcolati ---------------------------
    elif _has_score_columns(wb_in):
        mapping, details = mapping_from_qualtrics(wb_in, mapping_xlsx)
    else:
        raise ValueError(
            "Formato survey non riconosciuto. Serve la survey Qualtrics raw "
            "(colonne CQ/PQ/SQ/MQ) oppure con Score gia' calcolati "
            "(colonne 'Score <area>')."
        )
    return (mapping, details) if with_details else mapping


# ----------------------------------------------------------------- PPTX traversal
def _iter_shapes(shapes):
    """Itera ricorsivamente tutte le forme, entrando nei gruppi."""
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(shape.shapes)
        else:
            yield shape


def _iter_text_frames(prs):
    for slide in prs.slides:
        for shape in _iter_shapes(slide.shapes):
            if shape.has_text_frame:
                yield shape.text_frame
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        yield cell.text_frame


def _apply_to_text(text, mapping, used, unresolved):
    def repl(m):
        key = m.group(1).strip()
        if key in mapping:
            used.add(key)
            return str(mapping[key])
        unresolved.add(key)
        return m.group(0)
    return PLACEHOLDER_RE.sub(repl, text)


def _replace_in_text_frame(tf, mapping, used, unresolved):
    for para in tf.paragraphs:
        runs = para.runs
        full = "".join(r.text for r in runs)
        if "{{" not in full:
            continue
        new = _apply_to_text(full, mapping, used, unresolved)
        if new == full:
            continue
        if runs:
            runs[0].text = new          # tutto il testo nel primo run
            for r in runs[1:]:
                r.text = ""             # svuota i run successivi
        else:
            para.text = new


# --------------------------------------------------------- radar dinamico
DARK_HEX = "#1A1A1A"
GRID_HEX = "#D9D9D9"
RADAR_RE = re.compile(r"\{\{\s*radar\.aree\s*\}\}")

# slide "Livello generale di maturità" (PDF "Report in grafica", pag. 1)
RADAR_AREE = {
    "size_cm": (14.15, 12.55),          # larghezza x altezza in slide
    "cornice": "#7D4199",
    "interno": "#93358F",
    "font_pt": 12,
}


def _png(fig):
    """PNG alla dimensione esatta della figura (niente bbox 'tight': i cm
    sono quelli della grafica), con la risoluzione scritta nei metadati."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=_DPI, transparent=True)
    _plt.close(fig)
    buf.seek(0)
    return buf


def _scosta(ax, dx_pt, dy_pt):
    """Trasformazione dati + scostamento in punti (etichette staccate dal punto)."""
    from matplotlib.transforms import offset_copy
    return offset_copy(ax.transData, fig=ax.figure, x=dx_pt, y=dy_pt, units="points")


def _allinea(dx, dy, soglia=0.2):
    """ha/va di un'etichetta posta nella direzione (dx, dy) rispetto al punto."""
    ha = "left" if dx > soglia else "right" if dx < -soglia else "center"
    va = "bottom" if dy > soglia else "top" if dy < -soglia else "center"
    return ha, va


def _radar_image(scores):
    """scores: [(label, valore 0..4), ...]. PNG del radar delle 4 aree nei
    colori e alle misure della slide 'Livello generale di maturità'."""
    st = RADAR_AREE
    w_cm, h_cm = st["size_cm"]
    fs = st["font_pt"]
    labels = [s[0] for s in scores]
    vals = [min(s[1], 4) for s in scores]
    n = len(labels)
    angles = [i / n * 2 * math.pi for i in range(n)]
    angles_c = angles + angles[:1]
    values_c = vals + vals[:1]

    # raggio massimo che lascia spazio alle etichette delle aree (misurate)
    stacco_pt = 22                                  # etichetta staccata dal cerchio
    oltre_x = oltre_y = 0.0                         # pt oltre il raggio
    for ang, lab in zip(angles, labels):
        dx, dy = math.sin(ang), math.cos(ang)
        larg, alt = _larghezza_pt(lab, fs, bold=True), fs * 1.3
        oltre_x = max(oltre_x, stacco_pt + larg if abs(dx) > 0.2 else larg / 2)
        oltre_y = max(oltre_y, stacco_pt + alt if abs(dy) > 0.2 else alt / 2)
    pt_cm = 2.54 / 72
    r_cm = min(w_cm / 2 - oltre_x * pt_cm, h_cm / 2 - oltre_y * pt_cm) - 0.15

    with _plt.rc_context({"font.family": _FONT_FAMILY}):
        fig = _plt.figure(figsize=(w_cm * _CM, h_cm * _CM))
        ax = fig.add_axes([(w_cm / 2 - r_cm) / w_cm, (h_cm / 2 - r_cm) / h_cm,
                           2 * r_cm / w_cm, 2 * r_cm / h_cm], polar=True)
        ax.set_theta_offset(math.pi / 2)            # prima area in alto
        ax.set_theta_direction(-1)                  # poi in senso orario
        ax.set_ylim(0, 4)
        ax.set_xticks(angles)
        ax.set_xticklabels([])
        ax.set_yticks([1, 2, 3, 4])
        ax.set_yticklabels([])                      # niente numeri sugli anelli
        ax.spines["polar"].set_color("#CCCCCC")
        ax.grid(color=GRID_HEX, linewidth=0.8)
        ax.set_axisbelow("line")                    # griglia sopra il riempimento

        ax.fill(angles_c, values_c, color=st["interno"], zorder=1)
        ax.plot(angles_c, values_c, color=st["cornice"], linewidth=2.2, zorder=3,
                clip_on=False)
        ax.scatter(angles, vals, color=st["cornice"], s=30, zorder=4, clip_on=False)

        for ang, val, lab in zip(angles, vals, labels):
            # direzione a schermo dell'asse (0 = alto, senso orario)
            dx, dy = math.sin(ang), math.cos(ang)
            ha, va = _allinea(dx, dy)
            ax.text(ang, val, str(val), color=st["cornice"], fontsize=fs,
                    fontweight="bold", ha=ha, va=va, zorder=5,
                    transform=_scosta(ax, 7 * dx, 7 * dy))
            ax.text(ang, 4, lab, color=DARK_HEX, fontsize=fs, fontweight="bold",
                    ha=ha, va=va, clip_on=False,
                    transform=_scosta(ax, stacco_pt * dx, stacco_pt * dy))
        return _png(fig)


SUNBURST_RE = re.compile(r"\{\{\s*sunburst\.aree\s*\}\}")

# prefissi di segnaposto "non testuali": marcatori immagine/tabella dinamici
# (radar/sunburst/sintesi gestiti qui; matrice/descrizioni sono i marcatori
# generici popolati da 'immagini_extra'/'tabelle_extra' in fill_pptx). Usati
# per escluderli dal conteggio segnaposto testuali di extract_placeholders e
# per svuotarli senza lasciare graffe quando la chiamata non fornisce dati.
# Attenzione: "sintesi.tabella" e non "sintesi", perche' {{sintesi.forza1.nome}}
# & co. sono segnaposto testuali normali.
_SPECIAL_PREFIXES = ("radar", "sunburst", "matrice", "descrizioni", "sintesi.tabella")

# slide "Sintesi" col sunburst (PDF "Report in grafica", pag. 2): per ogni area
# (colore pieno anello interno, colore chiaro anello esterno)
SUNBURST = {
    "size_cm": 15.55,                   # quadrato
    "colori": {
        "strategia": ("#F78F1E", "#F7CAAD"),     # arancio / arancio chiaro
        "cultura": ("#2E86AB", "#B5D3E1"),       # blu scuro / blu chiaro
        "processi": ("#7D4199", "#CAC0DC"),      # viola / viola chiaro
        "mercato": ("#E73E97", "#FFE3F8"),       # rosa / rosa chiaro
    },
    "font_centro_pt": 13,               # Raleway grassetto bianco maiuscolo
    "font_esterno_pt": 7,               # Raleway maiuscolo nero
}

# parole da ignorare nella sigla dei sottogruppi (es. "Strategia e Pianificazione" -> "SP")
_SIGLA_STOPWORDS = {"e", "di", "d", "del", "della", "dei", "delle", "il", "lo",
                    "la", "i", "gli", "le", "a", "al", "con", "per"}


def _sigla(nome):
    """Sigla di un sottogruppo dalle iniziali delle parole significative
    (es. 'Benessere e Sicurezza Psicologica' -> 'BSP')."""
    parole = re.split(r"[\s,]+", str(nome).strip())
    lettere = [p[0].upper() for p in parole if p and p.lower() not in _SIGLA_STOPWORDS]
    return "".join(lettere) or str(nome)[:2].upper()


def _larghezza_pt(testo, size, bold=False):
    """Larghezza (pt) di una riga di testo nel font dei grafici."""
    from matplotlib.font_manager import FontProperties
    from matplotlib.textpath import TextPath
    prop = FontProperties(family=_FONT_FAMILY, weight="bold" if bold else "normal")
    return TextPath((0, 0), testo, size=size, prop=prop).get_extents().width


def _a_capo(testo, max_pt, size, bold=False):
    """Va a capo fra le parole perche' nessuna riga superi max_pt."""
    righe = []
    for parola in str(testo).split():
        if righe and _larghezza_pt(righe[-1] + " " + parola, size, bold) <= max_pt:
            righe[-1] += " " + parola
        else:
            righe.append(parola)
    return "\n".join(righe)


def _sunburst_image(details):
    """Sunburst a due anelli dai dati di 'details' (vedi _build_details):
    interno = le 4 macro-aree, esterno = i loro sottogruppi. L'ampiezza di
    ogni spicchio e' proporzionale al punteggio (l'area vale la somma dei
    suoi sottogruppi). Parte dalle ore 3 in senso antiorario, nell'ordine di
    AREA_ORDER. Ritorna BytesIO PNG, None se mancano i dati."""
    if not _HAS_MPL:
        return None
    aree = [a for aid in AREA_ORDER for a in details.get("aree", []) if a["id"] == aid]
    if not aree:
        return None
    sub_by_area = {a["nome"]: [] for a in aree}
    for s in details.get("sottogruppi", []):
        sub_by_area.setdefault(s["area"], []).append(s)

    st = SUNBURST
    lato = st["size_cm"]
    r_out = lato / 2 - 0.1
    r_in = r_out * 0.5
    fs_c, fs_e = st["font_centro_pt"], st["font_esterno_pt"]
    # lunghezza massima di una riga radiale: spessore dell'anello meno i margini
    max_riga_pt = (r_out - r_in - 0.5) * _CM * 72

    blocchi = []                                    # (area, [(sub, score)], valore)
    for a in aree:
        subs = sub_by_area.get(a["nome"], [])
        sub_scores = [max(0.0, s["score"]) for s in subs]
        valore = sum(sub_scores) if sub_scores else max(0.0, a["score"])
        blocchi.append((a, list(zip(subs, sub_scores)), valore))
    totale = sum(v for _, _, v in blocchi) or 1.0

    with _plt.rc_context({"font.family": _FONT_FAMILY}):
        fig = _plt.figure(figsize=(lato * _CM, lato * _CM))
        ax = fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(-lato / 2, lato / 2)
        ax.set_ylim(-lato / 2, lato / 2)
        ax.set_aspect("equal")
        ax.axis("off")

        theta = 0.0
        for a, subs, valore in blocchi:
            pieno, chiaro = st["colori"].get(a["id"], ("#7D4199", "#CAC0DC"))
            ampiezza = valore / totale * 360
            ax.add_patch(_Wedge((0, 0), r_in, theta, theta + ampiezza,
                                facecolor=pieno, edgecolor="white", linewidth=1.5))
            mid = math.radians(theta + ampiezza / 2)
            rc = r_in * 0.56
            ax.text(rc * math.cos(mid), rc * math.sin(mid),
                    f"{a['nome'].upper()}\n{a['score']:.2f}",
                    ha="center", va="center", multialignment="center",
                    fontsize=fs_c, fontweight="bold", color="white", linespacing=1.1)

            t = theta
            for s, sc in subs:
                amp = sc / totale * 360
                ax.add_patch(_Wedge((0, 0), r_out, t, t + amp, width=r_out - r_in,
                                    facecolor=chiaro, edgecolor="white", linewidth=1.5))
                m = (t + amp / 2) % 360
                rot = m if m <= 90 or m > 270 else m - 180   # testo mai capovolto
                rm = (r_in + r_out) / 2
                testo = _a_capo(s["nome"].upper(), max_riga_pt, fs_e) + f"\n{sc:.2f}"
                ax.text(rm * math.cos(math.radians(m)), rm * math.sin(math.radians(m)),
                        testo, rotation=rot, rotation_mode="anchor",
                        ha="center", va="center", multialignment="center",
                        fontsize=fs_e, color="black", linespacing=1.15)
                t += amp
            theta += ampiezza
        return _png(fig)


def _dimensione_fisica(img):
    """(larghezza, altezza) in EMU se il PNG dichiara la propria risoluzione
    (i grafici generati qui la scrivono sempre), altrimenti None."""
    img.seek(0)
    with Image.open(img) as im:
        iw, ih = im.size
        dpi = im.info.get("dpi")
    img.seek(0)
    if not dpi or not dpi[0] or not dpi[1]:
        return None
    return Emu(round(iw / float(dpi[0]) * 914400)), Emu(round(ih / float(dpi[1]) * 914400))


def _swap_shape_with_image(shape, slide, img):
    """Rimuove 'shape' (un segnaposto testuale) e inserisce 'img' (BytesIO PNG).

    - PNG con risoluzione nei metadati (tutti i grafici generati da
      mod1/mod2): inserito alla sua dimensione fisica, cioe' quella prevista
      dalla grafica, con l'angolo in alto a sinistra nella posizione del
      segnaposto. Cosi' anche i corpi del testo (pt) restano quelli previsti,
      qualunque sia la misura del riquadro segnaposto.
    - altrimenti: centrata nel riquadro del segnaposto, adattata senza
      distorsione ne' ritaglio (comportamento storico)."""
    l, t, w, h = shape.left, shape.top, shape.width, shape.height
    shape._element.getparent().remove(shape._element)

    fisica = _dimensione_fisica(img)
    if fisica:
        pic_w, pic_h = fisica
        left, top = l, t
    else:
        iw, ih = Image.open(img).size
        img.seek(0)
        if iw / ih > w / h:             # immagine più "larga" del box: vincola la larghezza
            pic_w, pic_h = w, round(w * ih / iw)
        else:                           # vincola l'altezza
            pic_h, pic_w = h, round(h * iw / ih)
        left = l + (w - pic_w) // 2
        top = t + (h - pic_h) // 2
    slide.shapes.add_picture(img, left, top, pic_w, pic_h)


# ------------------------------------------------------------ tabelle native
_ALLINEA = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCORA = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}


def _rgb(colore):
    """RGBColor da RGBColor / 'RRGGBB' / '#RRGGBB' (None resta None)."""
    if colore is None or isinstance(colore, RGBColor):
        return colore
    return RGBColor.from_string(str(colore).lstrip("#").upper())


def _bordi_cella(cell, colore, spessore_pt=1.0, lati=None):
    """Imposta i 4 bordi della cella (lnL/lnR/lnT/lnB, in testa a tcPr come
    vuole lo schema, prima del riempimento).

    lati: {"L"/"R"/"T"/"B": (colore, spessore_pt) o None} per decidere lato
    per lato (None = nessuna linea); i lati non indicati usano colore e
    spessore_pt."""
    from pptx.oxml.xmlchemy import OxmlElement
    tcPr = cell._tc.get_or_add_tcPr()
    tags = ("a:lnL", "a:lnR", "a:lnT", "a:lnB")
    lati = lati or {}
    for tag in tags:
        for vecchio in tcPr.findall(qn(tag)):
            tcPr.remove(vecchio)
    for i, tag in enumerate(tags):
        linea = lati.get(tag[-1], (colore, spessore_pt))
        ln = OxmlElement(tag)
        if linea is None:
            ln.set("w", "0")
            ln.append(OxmlElement("a:noFill"))
            tcPr.insert(i, ln)
            continue
        col, spessore = linea
        ln.set("w", str(int(Pt(spessore))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        fill = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", str(_rgb(col)))
        fill.append(clr)
        ln.append(fill)
        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
        ln.append(dash)
        tcPr.insert(i, ln)


def _scrivi_cella(cell, testo, font, stile, allinea=None, ancora=None, riempimento=None):
    cell.text = "" if testo is None else str(testo)
    cell.text_frame.word_wrap = True
    for p in cell.text_frame.paragraphs:
        if allinea is not None:
            p.alignment = allinea
        targets = [p.font] + [r.font for r in p.runs]
        for f in targets:
            if font:
                f.name = font
            if stile.get("size"):
                f.size = Pt(stile["size"])
            if "bold" in stile:
                f.bold = stile["bold"]
            if stile.get("color"):
                f.color.rgb = _rgb(stile["color"])
    if ancora is not None:
        cell.vertical_anchor = ancora
    if riempimento is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(riempimento)


def _swap_shape_with_table(shape, slide, spec):
    """Rimuove 'shape' e inserisce al suo posto una tabella PowerPoint nativa.

    'spec' (solo 'rows' e' obbligatoria):
      headers        intestazioni; None = tabella senza riga di intestazione
      rows           [[valore, ...], ...]
      row_colors     riempimento per riga dati (RGBColor / 'RRGGBB' / None)
      size_cm        (larghezza, altezza): misura fissa della grafica, con
                     l'angolo in alto a sinistra sul segnaposto; senza, la
                     tabella occupa il riquadro del segnaposto
      col_widths_cm  larghezze relative delle colonne (riscalate sul totale)
      header_height_cm  altezza della riga di intestazione (le righe dati si
                     dividono il resto); senza, righe tutte uguali
      font           nome del font di tutte le celle
      header_fill / header_font / merge_header
                     intestazione: colore, {size, bold, color, caps}, e se
                     unire le celle in un'unica barra
      body_font      {size, bold, color} delle righe dati
      col_fill / col_font / col_align
                     {indice colonna: ...} per le righe dati
      body_anchor    'top' / 'middle' / 'bottom'
      border         colore di tutti i bordi delle celle
      row_lines      (colore, spessore_pt): al posto di 'border', solo linee
                     orizzontali sotto ogni riga, nessuna linea verticale
      header_line    (colore, spessore_pt): con 'row_lines', la linea sotto
                     l'intestazione
    """
    headers = spec.get("headers")
    rows = spec["rows"]
    row_colors = spec.get("row_colors") or [None] * len(rows)
    font = spec.get("font")
    h_font = {"size": 10, "bold": True, **(spec.get("header_font") or {})}
    b_font = {"size": 9, **(spec.get("body_font") or {})}
    col_fill = spec.get("col_fill") or {}
    col_font = spec.get("col_font") or {}
    col_align = spec.get("col_align") or {}
    ancora = _ANCORA.get(spec.get("body_anchor"))

    l, t, w, h = shape.left, shape.top, shape.width, shape.height
    if spec.get("size_cm"):
        w, h = Cm(spec["size_cm"][0]), Cm(spec["size_cm"][1])
    shape._element.getparent().remove(shape._element)

    n_head = 1 if headers else 0
    n_col = len(headers) if headers else max(len(r) for r in rows)
    tbl = slide.shapes.add_table(len(rows) + n_head, n_col, l, t, w, h).table
    tbl.first_row = bool(headers)
    if spec.get("header_fill") or spec.get("border") or font:
        tbl.horz_banding = False        # colori decisi qui, non dallo stile tabella

    if spec.get("col_widths_cm"):
        tot = sum(spec["col_widths_cm"])
        for j, cw in enumerate(spec["col_widths_cm"][:n_col]):
            tbl.columns[j].width = Emu(round(w * cw / tot))
    if headers and spec.get("header_height_cm") and rows:
        h_head = Cm(spec["header_height_cm"])
        tbl.rows[0].height = h_head
        for r in list(tbl.rows)[1:]:
            r.height = Emu(round((h - h_head) / len(rows)))

    if headers:
        if spec.get("merge_header") and n_col > 1:
            tbl.cell(0, 0).merge(tbl.cell(0, n_col - 1))
        for j, testo in enumerate(headers):
            testo = "" if testo is None else str(testo)
            if h_font.get("caps"):
                testo = testo.upper()
            _scrivi_cella(tbl.cell(0, j), testo, font, h_font,
                          ancora=MSO_ANCHOR.MIDDLE, riempimento=spec.get("header_fill"))

    for i, riga in enumerate(rows):
        colore = row_colors[i] if i < len(row_colors) else None
        for j in range(n_col):
            valore = riga[j] if j < len(riga) else ""
            _scrivi_cella(tbl.cell(i + n_head, j), valore, font,
                          {**b_font, **col_font.get(j, {})},
                          allinea=_ALLINEA.get(col_align.get(j)), ancora=ancora,
                          riempimento=col_fill.get(j, colore))

    if spec.get("row_lines"):
        riga_l = tuple(spec["row_lines"])
        testa_l = tuple(spec.get("header_line") or riga_l)

        def sotto(r):                   # linea fra la riga r e la successiva
            return testa_l if headers and r == 0 else riga_l

        for r in range(len(rows) + n_head):
            for c in range(n_col):
                _bordi_cella(tbl.cell(r, c), None, lati={
                    "L": None, "R": None,
                    "T": sotto(r - 1) if r > 0 else None, "B": sotto(r)})
    elif spec.get("border"):
        for r in range(len(rows) + n_head):
            for c in range(n_col):
                _bordi_cella(tbl.cell(r, c), spec["border"])


def _install_dynamic_images(prs, mapping, details=None, immagini_extra=None):
    """Sostituisce i marcatori immagine dinamici con il grafico generato:
      - {{radar.aree}}    -> radar delle 4 aree (dal mapping)
      - {{sunburst.aree}} -> sunburst macro/micro (da 'details', se presente)
      - qualsiasi altra chiave presente in 'immagini_extra' (bytes PNG),
        marcatori generici popolati da chi chiama fill_pptx (es. i radar e il
        grafico della matrice di trasparenza del modulo mod2)
    """
    immagini_extra = immagini_extra or {}
    for slide in prs.slides:
        for shape in list(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            full = "".join(r.text for p in shape.text_frame.paragraphs for r in p.runs)
            if RADAR_RE.search(full):
                if not _HAS_MPL:
                    continue
                img = _radar_image(_area_scores(mapping))
                _swap_shape_with_image(shape, slide, img)
                continue
            if SUNBURST_RE.search(full):
                img = _sunburst_image(details) if details else None
                if img is not None:
                    _swap_shape_with_image(shape, slide, img)
                else:
                    # nessun 'details' numerico disponibile: marcatore
                    # rimosso senza lasciare {{graffe}} residue nel testo
                    shape.text_frame.text = ""
                continue
            m = PLACEHOLDER_RE.search(full)
            if m and m.group(1).strip() in immagini_extra:
                img = immagini_extra[m.group(1).strip()]
                if img is not None:
                    _swap_shape_with_image(shape, slide, img)
                else:
                    shape.text_frame.text = ""


def _install_dynamic_tables(prs, tabelle_extra=None):
    """Sostituisce i marcatori tabella generici (chiave presente in
    'tabelle_extra') con una tabella PowerPoint nativa. Vedi
    _swap_shape_with_table per il formato di ogni voce."""
    tabelle_extra = tabelle_extra or {}
    for slide in prs.slides:
        for shape in list(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            full = "".join(r.text for p in shape.text_frame.paragraphs for r in p.runs)
            m = PLACEHOLDER_RE.search(full)
            if not m or m.group(1).strip() not in tabelle_extra:
                continue
            spec = tabelle_extra[m.group(1).strip()]
            if spec is not None:
                _swap_shape_with_table(shape, slide, spec)
            else:
                shape.text_frame.text = ""


def _clear_unresolved_special_markers(prs):
    """Ultima passata: qualsiasi marcatore {{radar...}}/{{sunburst...}}/
    {{matrice...}}/{{descrizioni...}} rimasto testo letterale (perche' la
    chiamata a fill_pptx non ha fornito il dato corrispondente) viene svuotato
    senza lasciare graffe residue, cosi' come gia' accade oggi per il sunburst
    senza 'details'."""
    for slide in prs.slides:
        for shape in list(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            full = "".join(r.text for p in shape.text_frame.paragraphs for r in p.runs)
            m = PLACEHOLDER_RE.search(full)
            if m and m.group(1).strip().startswith(_SPECIAL_PREFIXES):
                shape.text_frame.text = ""


def extract_placeholders(pptx):
    prs = Presentation(pptx)
    found = set()
    for tf in _iter_text_frames(prs):
        for para in tf.paragraphs:
            full = "".join(r.text for r in para.runs)
            for m in PLACEHOLDER_RE.finditer(full):
                key = m.group(1).strip()
                if key.startswith(_SPECIAL_PREFIXES):
                    continue                         # marcatori immagine/tabella, non testo
                found.add(key)
    return found


def fill_pptx(pptx, mapping, details=None, immagini_extra=None, tabelle_extra=None):
    """Compila il pptx. 'details' (opzionale) alimenta il grafico sunburst
    macro/micro e le tabelle {{sintesi.tabella_forza}} /
    {{sintesi.tabella_rafforzare}}; senza, quei marcatori vengono svuotati.
    'immagini_extra'/'tabelle_extra' (opzionali) popolano marcatori generici
    aggiuntivi (vedi _install_dynamic_images/_install_dynamic_tables) — senza,
    quei marcatori vengono svuotati senza lasciare graffe residue.
    Ritorna (BytesIO, stats)."""
    prs = Presentation(pptx)
    tabelle = _tabelle_sintesi(details) if details else {}
    tabelle.update(tabelle_extra or {})
    _install_dynamic_images(prs, mapping, details, immagini_extra)  # prima le immagini
    _install_dynamic_tables(prs, tabelle)                           # poi le tabelle
    _clear_unresolved_special_markers(prs)      # infine, ripulisce i marcatori senza dati
    used, unresolved = set(), set()
    for tf in _iter_text_frames(prs):
        _replace_in_text_frame(tf, mapping, used, unresolved)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    stats = {
        "sostituiti": sorted(used),
        "non_risolti": sorted(unresolved),
        "n_sostituiti": len(used),
        "n_non_risolti": len(unresolved),
        "inutilizzati": sorted(set(mapping) - used),
    }
    return buf, stats
