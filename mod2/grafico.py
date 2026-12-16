# -*- coding: utf-8 -*-
"""
Grafico della matrice: scatter 1-5 x 1-5 con la croce delle soglie.

Una sola serie di colore: e' la posizione a codificare il quadrante, quindi il
colore non deve ripeterla. I dieci temi portano etichetta diretta, cosi'
l'identita' non passa mai dal colore soltanto.

L'asse Y e' un intero di content analysis, percio' molti temi finiscono
esattamente alla stessa quota: le etichette vengono distanziate da un
posizionamento calcolato (nessuna sovrapposizione) e ricollegate al proprio
punto da una linea guida sottile.

Palette verificata con lo strumento di controllo del design system (banda di
luminosita', chroma, contrasto >= 3:1) sulle superfici di Streamlit #ffffff e
#0e1117.
"""

import io

import altair as alt
import pandas as pd
import plotly.graph_objects as go

SERIE = {"light": "#2a78d6", "dark": "#3987e5"}
INK = {"light": "#0b0b0b", "dark": "#ffffff"}
GRIGLIA = {"light": "#e1e0d9", "dark": "#2c2c2a"}
MUTED = "#898781"

ANGOLI = (
    (1.04, 4.97, "SOVRAESPOSIZIONE", "left", "top"),
    (4.96, 4.97, "ALLINEAMENTO VIRTUOSO", "right", "top"),
    (1.04, 1.03, "AREA FRAGILE", "left", "bottom"),
    (4.96, 1.03, "POTENZIALE NASCOSTO", "right", "bottom"),
)

DOMINIO = [1, 5]
SCALA = alt.Scale(domain=DOMINIO, nice=False)
TACCHE = [1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5]

PASSO_ETICHETTA = 17       # px fra due etichette accatastate
LARGHEZZA_CARATTERE = 6.6  # px per carattere a 12px, stima per il test di collisione
SCARTO_X = 10              # px fra punto ed etichetta
RAGGIO_PUNTO = 8           # px, meta' del marker: serve come ingombro
MARGINE = 9                # px di rispetto dai bordi del riquadro


TITOLO_X = "X — maturità praticata (survey)"
TITOLO_Y = "Y — maturità comunicata (reporting)"


def _asse(titolo, modo):
    """Un layer con asse diverso dagli altri ne annulla il merge: sempre identico."""
    return alt.Axis(title=titolo, values=TACCHE, grid=True, gridColor=GRIGLIA[modo],
                    domainColor=MUTED, tickColor=MUTED, labelColor=MUTED,
                    titleColor=MUTED, labelFontSize=11)


def _x(campo, modo):
    return alt.X(f"{campo}:Q", scale=SCALA, axis=_asse(TITOLO_X, modo))


def _y(campo, modo):
    return alt.Y(f"{campo}:Q", scale=SCALA, axis=_asse(TITOLO_Y, modo))


def _posiziona_etichette(plot, altezza, larghezza):
    """Sposta in verticale le etichette finche' nessuna coppia si sovrappone.

    Lavora in pixel (stima) e restituisce la quota in unita' di dato, cosi'
    Altair riceve solo coordinate gia' risolte.
    """
    span = DOMINIO[1] - DOMINIO[0]

    def a_px_y(v):
        return (DOMINIO[1] - v) / span * altezza

    def a_dato_y(py):
        return DOMINIO[1] - py / altezza * span

    def a_px_x(v):
        return (v - DOMINIO[0]) / span * larghezza

    righe = []
    for _, r in plot.iterrows():
        larg = len(str(r["Tema"])) * LARGHEZZA_CARATTERE
        px = a_px_x(r["X praticata"])
        # a destra del punto; a sinistra se l'etichetta uscirebbe dal riquadro
        a_destra = px + SCARTO_X + larg <= larghezza
        sinistra = px + SCARTO_X if a_destra else px - SCARTO_X - larg
        righe.append({
            "Tema": r["Tema"], "x": r["X praticata"], "y": r["Y comunicata"],
            "ancora": "left" if a_destra else "right",
            "py": a_px_y(r["Y comunicata"]), "sx": sinistra, "dx": sinistra + larg,
        })

    # i marker sono ostacoli quanto le altre etichette: il testo non li attraversa
    ostacoli = [{"tema": r["Tema"], "sx": a_px_x(r["x"]) - RAGGIO_PUNTO,
                 "dx": a_px_x(r["x"]) + RAGGIO_PUNTO, "py_lab": r["py"]}
                for r in righe]

    def libero(r, py):
        for p in piazzate + ostacoli:
            if p.get("tema") == r["Tema"]:      # il proprio punto non e' ostacolo
                continue
            if (abs(py - p["py_lab"]) < PASSO_ETICHETTA
                    and r["sx"] < p["dx"] and p["sx"] < r["dx"]):
                return False
        return True

    # dall'alto verso il basso: ogni etichetta scende finche' trova posto
    righe.sort(key=lambda r: (r["py"], r["x"]))
    piazzate = []
    for r in righe:
        py = max(r["py"], MARGINE)  # niente testo tagliato dal bordo alto
        while py < altezza - MARGINE and not libero(r, py):
            py += PASSO_ETICHETTA
        r["py_lab"] = min(py, altezza - MARGINE)
        piazzate.append(r)

    etichette = pd.DataFrame(piazzate)
    etichette["y_lab"] = etichette["py_lab"].map(a_dato_y)
    etichette["dx_px"] = etichette["ancora"].map(
        {"left": SCARTO_X, "right": -SCARTO_X})
    return etichette


def matrice_chart(df, soglia, modo="light", altezza=460, larghezza=760):
    """df: colonne Tema, X praticata, Y comunicata, Differenza Y-X, Quadrante."""
    plot = df.dropna(subset=["X praticata", "Y comunicata"]).copy()
    if plot.empty:
        return None

    etichette = _posiziona_etichette(plot, altezza, larghezza)

    punti = alt.Chart(plot).mark_circle(
        size=150, opacity=1, color=SERIE[modo]).encode(
        x=_x("X praticata", modo), y=_y("Y comunicata", modo),
        tooltip=[alt.Tooltip("Tema:N"),
                 alt.Tooltip("X praticata:Q", format=".2f", title="X praticata"),
                 alt.Tooltip("Y comunicata:Q", format=".2f", title="Y comunicata"),
                 alt.Tooltip("Differenza Y-X:Q", format="+.2f", title="Scarto Y-X"),
                 alt.Tooltip("Quadrante:N")])

    # linea guida punto -> etichetta, solo dove l'etichetta e' stata spostata
    spostate = etichette[abs(etichette["y_lab"] - etichette["y"]) > 1e-9]
    guide = alt.Chart(spostate).mark_rule(
        color=MUTED, strokeWidth=1, opacity=0.55).encode(
        x=_x("x", modo), y=_y("y", modo), y2="y_lab:Q")

    testi = alt.layer(*[
        alt.Chart(gruppo).mark_text(
            fontSize=12, color=INK[modo], align=lato, baseline="middle",
            dx=int(gruppo["dx_px"].iloc[0])).encode(
            x=_x("x", modo), y=_y("y_lab", modo), text="Tema:N")
        for lato, gruppo in etichette.groupby("ancora") if not gruppo.empty])

    regola = alt.Chart(pd.DataFrame({"v": [soglia]}))
    croce = (regola.mark_rule(strokeDash=[5, 4], color=MUTED, strokeWidth=1)
             .encode(x=_x("v", modo)) +
             regola.mark_rule(strokeDash=[5, 4], color=MUTED, strokeWidth=1)
             .encode(y=_y("v", modo)))

    note = alt.layer(*[
        alt.Chart(pd.DataFrame([{"x": x, "y": y, "t": testo}])).mark_text(
            fontSize=11, fontWeight="bold", color=MUTED, opacity=0.9,
            align=ax, baseline=ay).encode(
            x=_x("x", modo), y=_y("y", modo), text="t:N")
        for x, y, testo, ax, ay in ANGOLI])

    return ((croce + note + guide + punti + testi)
            .properties(height=altezza, width=larghezza)
            .configure_view(strokeWidth=0))


def _it(v, dec=1):
    """Numero in formato italiano (virgola decimale), per le tacche del radar."""
    return f"{v:.{dec}f}".replace(".", ",")


def radar_figure(labels, valori, titolo, colore, riempimento):
    """Spider/radar chart Plotly 0-4, chiuso (il primo punto e' ripetuto in
    coda), stile a righe punteggiate con area riempita. Usato sia nella pagina
    Streamlit (st.plotly_chart); per il PPTX c'e' radar_png (matplotlib,
    grafica Galactica)."""
    r = [valori.get(lb, 0) for lb in labels]
    fig = go.Figure(go.Scatterpolar(
        r=r + r[:1], theta=labels + labels[:1],
        fill="toself", fillcolor=riempimento,
        line=dict(color=colore, width=2, dash="dot"),
        marker=dict(size=4, color=colore),
    ))
    tick = [0, 0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4]
    fig.update_layout(
        polar=dict(
            radialaxis=dict(
                range=[0, 4], tickvals=tick,
                ticktext=[_it(v) for v in tick],
                tickfont=dict(size=9, color="#999999"),
                gridcolor="#e1e0d9",
            ),
            angularaxis=dict(tickfont=dict(size=11, color="#333333")),
            bgcolor="rgba(0,0,0,0)",
        ),
        showlegend=False,
        title=dict(text=titolo, font=dict(size=15, color="#666666"), x=0.5),
        paper_bgcolor="rgba(0,0,0,0)",
        margin=dict(t=60, b=30, l=40, r=40),
        height=440,
    )
    return fig


# ======================================================================
# Grafici statici per il PowerPoint (report completo), con la grafica
# Galactica del PDF "Report in grafica": matplotlib + Raleway incluso nel
# repo (assets/fonts), alla misura fisica prevista in slide. Il PNG porta
# la risoluzione nei metadati: mod1/pptx_filler lo inserisce a quella misura,
# cosi' i corpi del testo (pt) sono esattamente quelli indicati.
# matplotlib e' importato solo qui dentro: l'app standalone mod2/app.py non
# ne ha bisogno.
# ======================================================================
import math
from pathlib import Path

FONT = "Raleway"
_FONT_DIR = Path(__file__).resolve().parents[1] / "assets" / "fonts"
_DPI = 300
_CM = 1 / 2.54
_PT_CM = 2.54 / 72

# colori dei quadranti, condivisi da tabella e grafico della matrice
COLORI_QUADRANTE = {
    "Sovraesposizione": "#DCEAF7",        # celeste chiaro
    "Allineamento virtuoso": "#FAE4F7",   # rosa chiaro
    "Area fragile": "#CAC0DC",            # viola chiaro
    "Potenziale nascosto": "#D9F2D0",     # verde chiaro
}
BORDO_MATRICE = "#2B2B2B"                 # contorno celle tabella e pallini

# radar di benchmark (slide "Benchmark reporting" / "Benchmark dimensioni DEIA")
RADAR_PPTX = {"size_cm": (16.7, 10.5), "font_titolo_pt": 12, "font_temi_pt": 10,
              "font_tacche_pt": 7}
# colori (cornice, riempimento) dei quattro radar
RADAR_COLORI = {
    "reporting.azienda": ("#E73E97", "#FAE4F7"),
    "reporting.settore": ("#0083A9", "#BBD2DF"),
    "diversita.azienda": ("#7D4199", "#C8C0DA"),
    "diversita.settore": ("#F78F1E", "#F0CCB1"),
}
# grafico a quadranti della matrice (slide "Matrice di trasparenza"): assi
# da 1 a 4 come la scala dei punteggi
MATRICE_PPTX = {"size_cm": (12.2, 11.8), "font_quadranti_pt": 8.4, "font_valori_pt": 9,
                "font_assi_pt": 10, "diametro_pallino_pt": 16, "dominio": (1, 4)}
ARANCIO_BARRA = "#F78F1E"                 # barra sotto/sopra i titoli dei quadranti
TESTO_TITOLI = "#222222"                  # titoli dei quadranti
TESTO_ASSI = "#444444"                    # numeri e titoli degli assi
# titolo di ogni quadrante: meta' (lato x) e posizione, sopra o sotto il riquadro
_QUADRANTI = (("SOVRAESPOSIZIONE", "left", "top"),
              ("ALLINEAMENTO VIRTUOSO", "right", "top"),
              ("AREA FRAGILE", "left", "bottom"),
              ("POTENZIALE NASCOSTO", "right", "bottom"))


def _mpl():
    """matplotlib (backend headless) con Raleway registrato. Ritorna
    (pyplot, famiglie font)."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager as fm

    trovato = False
    for ttf in sorted(_FONT_DIR.glob("*.ttf")):
        try:
            fm.fontManager.addfont(str(ttf))
            trovato = True
        except Exception:
            pass
    return plt, ([FONT, "DejaVu Sans"] if trovato else ["DejaVu Sans"])


def _larghezza_pt(testo, size, famiglie, bold=False):
    """Larghezza (pt) della riga piu' lunga di un testo nel font dei grafici."""
    from matplotlib.font_manager import FontProperties
    from matplotlib.textpath import TextPath
    prop = FontProperties(family=famiglie, weight="bold" if bold else "normal")
    return max(TextPath((0, 0), r, size=size, prop=prop).get_extents().width
               for r in str(testo).split("\n"))


def _png(fig, plt):
    """PNG alla misura esatta della figura, con la risoluzione nei metadati."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=_DPI, transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


def _scosta(ax, dx_pt, dy_pt):
    """Trasformazione dati + scostamento in punti."""
    from matplotlib.transforms import offset_copy
    return offset_copy(ax.transData, fig=ax.figure, x=dx_pt, y=dy_pt, units="points")


def radar_png(labels, valori, titolo, cornice, riempimento):
    """Radar 0-4 per il PPTX (16,7 x 10,5 cm): titolo Raleway 12, temi 10,
    poligono pieno col colore di riempimento e cornice punteggiata. Prima
    etichetta a ore 3, poi in senso antiorario (come il radar Plotly)."""
    plt, famiglie = _mpl()
    st = RADAR_PPTX
    w_cm, h_cm = st["size_cm"]
    fs_t, fs_e, fs_k = st["font_titolo_pt"], st["font_temi_pt"], st["font_tacche_pt"]
    r = [min(max(float(valori.get(lb, 0) or 0), 0), 4) for lb in labels]
    n = len(labels)
    angoli = [i / n * 2 * math.pi for i in range(n)]

    # spazio: titolo in alto, sotto il cerchio con le etichette dei temi attorno
    titolo_cm = 0.15 + fs_t * 1.3 * _PT_CM + 0.2
    stacco = 6                                       # pt fra cerchio ed etichetta
    oltre_x = oltre_y = 0.0
    for ang, lab in zip(angoli, labels):
        dx, dy = math.cos(ang), math.sin(ang)
        larg, alt = _larghezza_pt(lab, fs_e, famiglie), fs_e * 1.3
        oltre_x = max(oltre_x, stacco + larg if abs(dx) > 0.2 else larg / 2)
        oltre_y = max(oltre_y, stacco + alt if abs(dy) > 0.2 else alt / 2)
    h_disp = h_cm - titolo_cm
    raggio = min(w_cm / 2 - oltre_x * _PT_CM, h_disp / 2 - oltre_y * _PT_CM) - 0.1
    cx, cy = w_cm / 2, h_disp / 2

    with plt.rc_context({"font.family": famiglie}):
        fig = plt.figure(figsize=(w_cm * _CM, h_cm * _CM))
        fig.text(0.5, 1 - 0.15 / h_cm, titolo, ha="center", va="top",
                 fontsize=fs_t, color="#333333")
        ax = fig.add_axes([(cx - raggio) / w_cm, (cy - raggio) / h_cm,
                           2 * raggio / w_cm, 2 * raggio / h_cm], polar=True)
        ax.set_ylim(0, 4)
        tacche = [0.5 * i for i in range(9)]
        ax.set_yticks(tacche)
        ax.set_yticklabels([])
        ax.set_xticks(angoli)
        ax.set_xticklabels([])
        ax.grid(color=GRIGLIA["light"], linewidth=0.7)
        ax.spines["polar"].set_color("#666666")
        ax.spines["polar"].set_linewidth(0.9)
        ax.set_axisbelow("line")                     # griglia sopra il riempimento

        ang_c, r_c = angoli + angoli[:1], r + r[:1]
        ax.fill(ang_c, r_c, color=riempimento, zorder=1)
        ax.plot(ang_c, r_c, color=cornice, linewidth=1.6, linestyle=(0, (1, 1.6)),
                zorder=3, clip_on=False)
        ax.scatter(angoli, r, color=cornice, s=9, zorder=4, clip_on=False)

        for v in tacche:                             # valori lungo l'asse a ore 3
            ax.text(0, v, _it(v), ha="center", va="top", fontsize=fs_k,
                    color="#999999", transform=_scosta(ax, 0, -1.5), zorder=5)
        for ang, lab in zip(angoli, labels):
            dx, dy = math.cos(ang), math.sin(ang)
            ha = "left" if dx > 0.2 else "right" if dx < -0.2 else "center"
            va = "bottom" if dy > 0.2 else "top" if dy < -0.2 else "center"
            ax.text(ang, 4, lab, ha=ha, va=va, fontsize=fs_e, color="#333333",
                    clip_on=False, transform=_scosta(ax, stacco * dx, stacco * dy))
        return _png(fig, plt)


def _sovrapposti(a, b):
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def matrice_png(righe, soglia):
    """Grafico a quadranti per il PPTX (12,2 x 11,8 cm). Pallini nei colori
    dei quadranti (gli stessi della tabella), etichettati con il codice del
    tema (F, RR, E...) sopra o sotto il pallino. I titoli dei quadranti stanno
    fuori dal riquadro, sopra (Sovraesposizione, Allineamento virtuoso) e
    sotto l'asse X (Area fragile, Potenziale nascosto), ciascuno con una barra
    arancio lunga quanto il proprio quadrante. Le etichette che non trovano
    posto accanto al pallino vengono spostate e ricollegate da una linea
    guida. None se non c'e' nulla da disegnare.

    righe: lista di dict (o DataFrame) con Codice, X praticata, Y comunicata,
    Quadrante, come restituite da deia_core.costruisci_matrice."""
    if hasattr(righe, "to_dict"):
        righe = righe.to_dict("records")

    def _num(v):
        try:
            v = float(v)
        except (TypeError, ValueError):
            return None
        return None if math.isnan(v) else v

    punti = [(r.get("Codice") or r["Tema"], _num(r["X praticata"]), _num(r["Y comunicata"]),
              r.get("Quadrante", "")) for r in righe]
    punti = [p for p in punti if p[1] is not None and p[2] is not None]
    if not punti:
        return None

    from matplotlib.lines import Line2D

    plt, famiglie = _mpl()
    st = MATRICE_PPTX
    w_cm, h_cm = st["size_cm"]
    fs_q, fs_v, fs_a = st["font_quadranti_pt"], st["font_valori_pt"], st["font_assi_pt"]
    diam = st["diametro_pallino_pt"]
    lo, hi = st["dominio"]
    tacche = [lo + 0.5 * i for i in range(int(round((hi - lo) * 2)) + 1)]
    # margini (cm): a sinistra per numeri e titolo dell'asse Y; sopra per i
    # titoli dei quadranti alti (sopra ai pallini a quota 4); sotto per numeri,
    # titoli dei quadranti bassi e titolo dell'asse X; a destra lo spazio dei
    # pallini sul bordo (punteggio 4)
    m_sx, m_dx, m_inf, m_sup = 1.45, 0.45, 1.95, 1.0
    W, H = w_cm - m_sx - m_dx, h_cm - m_inf - m_sup        # riquadro, cm

    def fx(cm):                                          # cm -> frazione figura
        return cm / w_cm

    def fy(cm):
        return cm / h_cm

    def x_cm(v):                                         # valore X -> cm figura
        return m_sx + (v - lo) / (hi - lo) * W

    with plt.rc_context({"font.family": famiglie}):
        fig = plt.figure(figsize=(w_cm * _CM, h_cm * _CM))
        ax = fig.add_axes([fx(m_sx), fy(m_inf), W / w_cm, H / h_cm])
        ax.set_xlim(lo, hi)
        ax.set_ylim(lo, hi)
        ax.set_xticks(tacche)
        ax.set_yticks(tacche)
        ax.set_xticklabels([_it(v) for v in tacche])
        ax.set_yticklabels([_it(v) for v in tacche])
        # numeri degli assi staccati quanto il raggio del pallino: un tema con
        # punteggio 1 o 4 sta sul bordo e non deve coprirli
        ax.tick_params(labelsize=fs_v, colors=TESTO_ASSI, length=0, pad=diam / 2 + 1)
        ax.grid(color=GRIGLIA["light"], linewidth=0.6)
        ax.set_axisbelow(True)
        for lato in ("top", "right"):
            ax.spines[lato].set_color(GRIGLIA["light"])
            ax.spines[lato].set_linewidth(0.6)
        for lato in ("left", "bottom"):
            ax.spines[lato].set_color("#9A9A9A")
            ax.spines[lato].set_linewidth(0.8)
        ax.set_ylabel(TITOLO_Y, fontsize=fs_a, color=TESTO_ASSI, labelpad=6)
        ax.axvline(soglia, color=MUTED, linewidth=0.8, linestyle=(0, (4, 3)), zorder=1)
        ax.axhline(soglia, color=MUTED, linewidth=0.8, linestyle=(0, (4, 3)), zorder=1)

        fig.canvas.draw()
        renderer = fig.canvas.get_renderer()
        px_pt = 72 / fig.dpi                             # da pixel a punti

        def bbox_pt(artista):
            bb = artista.get_window_extent(renderer)
            return (bb.x0 * px_pt, bb.y0 * px_pt, bb.x1 * px_pt, bb.y1 * px_pt)

        # titoli dei quadranti fuori dal riquadro, con la barra arancio
        pt = _PT_CM                                      # 1 pt in cm
        stacco_barra = 0.12                              # cm fra le due barre
        sotto_numeri = min(bbox_pt(t)[1] for t in ax.get_xticklabels()) * pt
        y_barra = {"top": (h_cm - m_sup) + (diam / 2 + 4) * pt,   # sopra i pallini a 4
                   "bottom": sotto_numeri - 4 * pt}
        for testo, lato_x, lato_y in _QUADRANTI:
            x0, x1 = (lo, soglia) if lato_x == "left" else (soglia, hi)
            a, b = x_cm(x0) + stacco_barra, x_cm(x1) - stacco_barra
            yb = y_barra[lato_y]
            fig.add_artist(Line2D([fx(a), fx(b)], [fy(yb), fy(yb)], color=ARANCIO_BARRA,
                                  linewidth=2.2, solid_capstyle="butt",
                                  transform=fig.transFigure))
            dy = 3 * pt
            fig.text(fx((a + b) / 2), fy(yb + dy if lato_y == "top" else yb - dy), testo,
                     ha="center", va="bottom" if lato_y == "top" else "top",
                     fontsize=fs_q, fontweight="bold", color=TESTO_TITOLI)
        # titolo dell'asse X sotto ai titoli dei quadranti bassi
        y_tit_x = y_barra["bottom"] - (3 + fs_q * 1.25 + 6) * pt
        fig.text(fx(m_sx + W / 2), fy(y_tit_x), TITOLO_X, ha="center", va="top",
                 fontsize=fs_a, color=TESTO_ASSI)

        area = bbox_pt(ax.patch)
        raggio = diam / 2
        centri = []
        for _cod, x, y, _q in punti:
            px, py = ax.transData.transform((x, y))
            centri.append((px * px_pt, py * px_pt))
        ostacoli = [(cx - raggio, cy - raggio, cx + raggio, cy + raggio)
                    for cx, cy in centri]                # rettangoli occupati, in pt

        ax.scatter([p[1] for p in punti], [p[2] for p in punti], s=diam ** 2,
                   c=[COLORI_QUADRANTE.get(p[3], "#FFFFFF") for p in punti],
                   edgecolors=BORDO_MATRICE, linewidths=0.8, zorder=4, clip_on=False)

        # etichette: sopra il pallino, poi sotto, a destra, a sinistra; poi in
        # diagonale e infine a gradini, con una linea guida verso il pallino
        alt = fs_v * 1.15
        gap = raggio + 2
        ordine = sorted(range(len(punti)), key=lambda i: (-centri[i][1], centri[i][0]))
        for i in ordine:
            cod = str(punti[i][0])
            larg = _larghezza_pt(cod, fs_v, famiglie, bold=True)
            cx, cy = centri[i]
            vert = gap + alt / 2
            diag_x = raggio + larg / 2 + 2
            candidati = [(0, vert, "center", False), (0, -vert, "center", False),
                         (gap + 1, 0, "left", False), (-gap - 1, 0, "right", False)]
            for k in range(0, 6):
                for sy in (-1, 1):
                    for sx in (1, -1):
                        candidati.append((sx * diag_x, sy * (vert + 4 + k * (alt + 1)),
                                          "center", True))
            scelto = None
            for ddx, ddy, ha, guida in candidati:
                lx, ly = cx + ddx, cy + ddy
                x0 = lx if ha == "left" else lx - larg if ha == "right" else lx - larg / 2
                box = (x0 - 1, ly - alt / 2, x0 + larg + 1, ly + alt / 2)
                dentro = (box[0] >= area[0] - 2 and box[2] <= area[2] + 6
                          and box[1] >= area[1] and box[3] <= area[3])
                if dentro and not any(_sovrapposti(box, o) for o in ostacoli):
                    scelto = (lx, ly, ha, box, guida)
                    break
            if scelto is None:                           # nessun posto libero: a destra
                lx, ly = cx + gap + 1, cy
                scelto = (lx, ly, "left", (lx, ly - alt / 2, lx + larg, ly + alt / 2), False)
            lx, ly, ha, box, guida = scelto
            ostacoli.append(box)
            xd, yd = ax.transData.inverted().transform((lx / px_pt, ly / px_pt))
            ax.text(xd, yd, cod, ha=ha, va="center", fontsize=fs_v, fontweight="bold",
                    color=INK["light"], zorder=5, clip_on=False)
            if guida:
                # dal pallino al punto del riquadro dell'etichetta piu' vicino
                ex = min(max(cx, box[0] + 1), box[2] - 1)
                ey = min(max(cy, box[1] + 1), box[3] - 1)
                xe, ye = ax.transData.inverted().transform((ex / px_pt, ey / px_pt))
                ax.plot([punti[i][1], xe], [punti[i][2], ye], color=MUTED,
                        linewidth=0.6, zorder=3, clip_on=False)
        return _png(fig, plt)
