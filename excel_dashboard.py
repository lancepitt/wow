"""Layout der Dashboards im Excel-Bericht (Dashboard BLZ und Dashboard KST), Optik wie die bisherige Vorlage.

Alle Werte kommen per Formel aus dem versteckten Blatt 'Rechnung' (Auswahlfelder oben, Filterleiste außerhalb des Druckbereichs).
Diagramme: Balken mit Vergleichsmarke und Streuung (Balken + Punktdiagramm), Halbkreis-Tacho, gestapelte Balken je Frage.
"""
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageDraw
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import kennzahlen as kz
from . import kundentexte as kt

NAVY, MID, GREY, DARK, BEIGE = "#21527A", "#5B9BD5", "#A5A5A5", "#404A57", "#D9B99B"
ORANGE, TILE, CYAN, PURPLE, TEXT = "#F5A21B", "#D9D9D9", "#D5F1F5", "#8E6B8A", "#0B2A45"
STAPEL = [NAVY, MID, GREY, DARK, BEIGE]
NPSF = [NAVY, GREY, DARK, BEIGE]
CODES = (4, 3, 2, 1)
BILDER = Path(__file__).with_name("bilder")
CARD_PAD = 8
CARD_RADIUS = 8
_CARD_CORNERS = {}

LABELS = kt.LABELS
KAT_ZF = ["sehr zufrieden", "eher zufrieden", "weniger zufrieden", "gar nicht zufrieden", "k.A."]
KAT_ZU = ["trifft voll und ganz zu", "trifft eher zu", "trifft weniger zu", "trifft gar nicht zu", "k.A."]
KAT_NPS = ["Promotoren (9 bis 10)", "Passive (7 bis 8)", "Detraktoren (0 bis 6)", "k.A."]

# Spaltenraster in Pixel: Rand | Bank-Spalte (8) | Lücke | Beratung-Spalte (8) | Lücke | Struktur 3 (6) | Lücke | Struktur 4 (6) | Rand
SPALTEN = [18, *[43, 42] * 4, 8, *[43, 42] * 4, 8, *[44] * 6, 8, *[44] * 6, 18]
X = [0]
for _w in SPALTEN:
    X.append(X[-1] + _w)
LETZTE = len(SPALTEN) - 1  # Randspalte rechts
HELFER = 100  # versteckte Spalte für Bedingungen

# Breite der Symbole in Pixel, wie im bisherigen Bericht
ICON_BREITE = {"gruppe.png": 33, "familie.png": 58, "flipchart.png": 27, "bank.png": 37, "handschlag.png": 46,
               "werkzeug.png": 33, "sterne.png": 52}
_STRICH = {}


def _strich_null():
    """Dünner grauer Strich (Markierung 0 am Tacho), 2 x 24 px."""
    if "png" not in _STRICH:
        im = Image.new("RGBA", (2, 24), (191, 191, 191, 255))
        b = BytesIO()
        im.save(b, format="PNG", dpi=(96, 96))
        _STRICH["png"] = b.getvalue()
    return _STRICH["png"]


MONAT_KURZ = ["Jän", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]


class Formate:
    """Format-Cache: F(bg_color=..., bold=True) liefert jeweils dasselbe Format-Objekt."""

    def __init__(self, wb):
        self.wb, self.cache = wb, {}

    def __call__(self, **kw):
        key = tuple(sorted(kw.items()))
        if key not in self.cache:
            self.cache[key] = self.wb.add_format({"font_name": "Arial", **kw})
        return self.cache[key]


def _spalte_bei(x):
    c = max(i for i in range(len(X) - 1) if X[i] <= x)
    return c, x - X[c]


def bild(ws, r, x, name, breite=None, dy=0, ersatz=None, hoehe=None, mitte=None, rechts=False):
    """Bild mit linker Kante bei Pixel x (vom Blattanfang) in Zeile r.

    Größe über `breite` oder `hoehe` (Pixel, Seitenverhältnis bleibt). `mitte`: senkrechte Bildmitte in Pixel ab Zeile r
    (statt dy). `rechts`: x ist die rechte Kante. Fehlt das Bild in qc/bilder, wird `ersatz` genommen bzw. nichts eingefügt.
    """
    pfad = BILDER / name
    if not pfad.exists():
        if ersatz and (BILDER / ersatz).exists():
            pfad = BILDER / ersatz
        else:
            return
    with Image.open(pfad) as im:
        w, h = im.size
        dpi = (im.info.get("dpi") or (96, 96))[0] or 96
    s = hoehe / (h * 96 / dpi) if hoehe else breite / (w * 96 / dpi)
    if mitte is not None:
        dy = max(0, round(mitte - h * 96 / dpi * s / 2))
    if rechts:
        x = x - round(w * 96 / dpi * s)
    c, dx = _spalte_bei(x)
    ws.insert_image(r, c, str(pfad), {"x_offset": dx, "y_offset": dy, "x_scale": s, "y_scale": s, "object_position": 2})


def diagramm(ws, r, x, ch, dy=0):
    c, dx = _spalte_bei(x)
    ws.insert_chart(r, c, ch, {"x_offset": dx, "y_offset": dy, "object_position": 2})


def _card_corner(fill, outside, corner, border_color=None, border_width=0, radius=CARD_RADIUS):
    key = (fill, outside, corner, border_color, border_width, radius)
    if key not in _CARD_CORNERS:
        scale = 4
        size = radius * scale
        rgba = lambda color: (*tuple(int(color[i:i + 2], 16) for i in (1, 3, 5)), 255)
        bounds = {
            "TL": (0, 0, 2 * size - 1, 2 * size - 1),
            "TR": (-size, 0, size - 1, 2 * size - 1),
            "BL": (0, -size, 2 * size - 1, size - 1),
            "BR": (-size, -size, size - 1, size - 1),
        }[corner]
        image = Image.new("RGBA", (size, size), rgba(outside))
        ImageDraw.Draw(image).ellipse(
            bounds,
            fill=rgba(fill),
            outline=rgba(border_color) if border_color else None,
            width=max(1, round(border_width * scale)) if border_color else 1,
        )
        image = image.resize((radius, radius), Image.Resampling.LANCZOS)
        stream = BytesIO()
        image.save(stream, format="PNG", dpi=(96, 96))
        _CARD_CORNERS[key] = stream.getvalue()
    return _CARD_CORNERS[key]


def _runde_karte(ws, x0, x1, r0, r1, fill, outside, bottom_row_px=20,
                 border_color=None, border_width=0, radius=CARD_RADIUS, corners=("TL", "TR", "BL", "BR")):
    for corner in corners:
        row = r0 if corner.startswith("T") else r1
        x = x0 if corner.endswith("L") else x1 - radius
        dy = 0 if corner.startswith("T") else bottom_row_px - radius
        col, dx = _spalte_bei(x)
        name = f"card_{corner}_{radius}.png"
        ws.insert_image(row, col, name, {
            "image_data": BytesIO(_card_corner(fill, outside, corner, border_color, border_width, radius)),
            "x_offset": dx, "y_offset": dy, "object_position": 2,
        })


def flaeche(ws, r0, c0, r1, c1, fmt):
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            ws.write_blank(r, c, None, fmt)


def zentriert(ws, r, c0, c1, wert, fmt, formel=False, cached=""):
    """Text über mehrere Zellen zentriert (ohne verbundene Zellen)."""
    for c in range(c0 + 1, c1 + 1):
        ws.write_blank(r, c, None, fmt)
    if formel:
        ws.write_formula(r, c0, wert, fmt, cached)
    else:
        ws.write(r, c0, wert, fmt)


def _runden(x):
    return int(kz.runden(x))


def _deutsch(n):
    return f"{n:,}".replace(",", ".")


def _tb(feld):
    return feld if feld in ("BeratungsQ", "ServiceQ", "GesamtZF") else f"{feld}_4"


def _monat_text(m):
    return f"{m[:4]}-{m[5:]}"


# ---- Kopf ----------------------------------------------------------------------------------------
def _navy_zeilen(b, ws, r0, r1):
    flaeche(ws, r0, 0, r1, LETZTE, b.F(bg_color=NAVY))


def _kopf(b, ws, p, r, untertitel, dritte=None, kst_formel=False, satz="K"):
    F, rc = b.F, b.rc
    ws.set_row(r, 30)
    ws.set_row(r + 1, 18)
    ws.set_row(r + 2, 24 if dritte else 6)
    _navy_zeilen(b, ws, r, r + 2)
    ws.write(r, 1, f"BERATUNGSQUALITÄT {b.name}", F(bg_color=NAVY, font_color="white", font_size=20, valign="vcenter"))
    st = F(bg_color=NAVY, font_color="white", font_size=11, valign="vcenter")
    if kst_formel:  # Untertitel folgt dem KST-Filter, z. B. "AUSWERTUNG KOSTENSTELLEN - KST 0, 24"
        ws.write_formula(r + 1, 1, f'="{untertitel} - "&{rc.wf.S[satz]["kst_text"]}', st, f"{untertitel} - {rc.wf.kst_cached(satz)}")
    else:
        ws.write(r + 1, 1, untertitel, st)
    if dritte:
        ws.write(r + 2, 1, dritte, F(bg_color=NAVY, font_color="white", font_size=14, valign="vcenter"))
        n_ref = rc.ref("n", p)
        ws.write_formula(r + 2, 14, f'=IF({n_ref}<Mind,"Weniger als "&Mind&" Befragte in dieser Auswahl: keine belastbare Auswertung","")',
                         F(bg_color=NAVY, font_color=ORANGE, bold=True, font_size=10, valign="vcenter"), "")
    bild(ws, r, X[LETZTE] - 200, "logo.png", 190, dy=4)


# ---- Diagramme -----------------------------------------------------------------------------------
def _kpi_diagramm(b, p, feld, breite):
    """Balken 0-100 % mit Vergleichsmarke (Dreieck mit Text) und gestrichelten Linien für Min und Max."""
    wb, rc = b.wb, b.rc
    ws, kst = rc.ws, p == "K"
    r = rc.reserviere(7)
    name = _tb(feld)
    wert = rc.wert(name)
    q = kt.BANK_KURZ if kst else kt.GRUPPE_KURZ
    ws.write(r, 0, f"{p} {feld}")
    ws.write_formula(r, 1, f"={rc.ref(name, p)}", None, wert)
    ws.write_formula(r + 1, 1, f"=MAX(0,1-B{r + 1})", None, 1 - wert)
    if kst:
        ws.write_formula(r + 2, 1, f"={rc.ref(name, 'D')}", None, rc.wert(name))
        for off, art in ((3, "min"), (5, "max")):
            ref = rc.kst_stat(feld, art)
            for i in range(2):
                ws.write_formula(r + off + i, 1, f"=IF({ref}=\"\",NA(),{ref})", None, "#N/A")
                ws.write_number(r + off + i, 2, i)
    else:
        vgl = b.oe["k"][feld]
        s = b.ctx["stat"][feld]
        ws.write_number(r + 2, 1, vgl)
        for off, key in ((3, "min"), (5, "max")):
            for i in range(2):
                ws.write_number(r + off + i, 1, s[key])
                ws.write_number(r + off + i, 2, i)
    ws.write_number(r + 2, 2, 1)
    # Beschriftung über dem Dreieck: Leerzeilen schaffen Platz für das große Dreieck (eigene Reihe, wie im bisherigen Bericht);
    # Excel lässt die letzte Leerzeile weg, daher zwei
    ws.write_formula(r + 2, 3, f'="{q}: "&TEXT(B{r + 3},"0%")&CHAR(10)&" "&CHAR(10)&" "', None, "")
    farbe = MID if kst else ORANGE
    bar = wb.add_chart({"type": "bar", "subtype": "stacked"})
    kat = ["Rechnung", r, 0, r, 0]
    bar.add_series({"categories": kat, "values": ["Rechnung", r, 1, r, 1], "fill": {"color": NAVY}, "gap": 15,
                    "data_labels": {"value": True, "num_format": "0%", "position": "inside_end", "font": {"color": "white", "size": 13, "bold": True}}})
    bar.add_series({"categories": kat, "values": ["Rechnung", r + 1, 1, r + 1, 1], "fill": {"color": TILE}})
    bar.set_x_axis({"min": 0, "max": 1, "major_unit": 1, "num_format": '[=0]"0";[=1]"100";""', "num_font": {"size": 7},
                    "major_gridlines": {"visible": False}, "major_tick_mark": "none", "line": {"none": True}})
    bar.set_y_axis({"visible": False})
    sc = wb.add_chart({"type": "scatter", "subtype": "straight"})
    sc.add_series({"categories": ["Rechnung", r + 2, 1, r + 2, 1], "values": ["Rechnung", r + 2, 2, r + 2, 2], "marker": {"type": "none"},
                   "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                   "data_labels": {"custom": [{"value": f"=Rechnung!$D${r + 3}"}], "position": "above", "font": {"color": farbe, "size": 9, "bold": False}}})
    sc.add_series({"categories": ["Rechnung", r + 2, 1, r + 2, 1], "values": ["Rechnung", r + 2, 2, r + 2, 2], "marker": {"type": "none"},
                   "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                   "data_labels": {"custom": [{"value": "▼"}], "position": "above", "font": {"color": farbe, "size": 14}}})
    for off in (3, 5):  # Streuung: gepunktete Linien bei Min und Max, auf dem Balken und auf dem grauen Rest sichtbar
        sc.add_series({"categories": ["Rechnung", r + off, 1, r + off + 1, 1], "values": ["Rechnung", r + off, 2, r + off + 1, 2], "marker": {"type": "none"},
                       "line": {"color": "#8C8C8C", "dash_type": "square_dot", "width": 1.75}, "y2_axis": True, "x2_axis": True})
    sc.set_x2_axis({"min": 0, "max": 1, "visible": False})
    sc.set_y2_axis({"min": 0, "max": 1, "visible": False})
    bar.combine(sc)
    bar.set_legend({"none": True})
    # 100 px hoch ab der Zeile über dem Diagrammbereich: Balken an derselben Stelle wie vorher, darüber Platz für Dreieck und Text
    bar.set_plotarea({"layout": {"x": 0.05, "y": 0.52, "width": 0.90, "height": 0.27}, "fill": {"none": True}})
    bar.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    bar.set_size({"width": breite, "height": 100})
    return bar


def _tacho(b, p, nps_feld):
    rc = b.rc
    ref_n = rc.ref(f"{nps_feld}_nps", p)
    zeile0, spalte0 = rc.tacho_zellen(ref_n, rc.wert(f"{nps_feld}_nps"))
    dc = b.wb.add_chart({"type": "doughnut"})
    dc.add_series({"values": ["Rechnung", zeile0, spalte0, zeile0 + 2, spalte0],
                   "points": [{"fill": {"color": NAVY}}, {"fill": {"color": TILE}}, {"fill": {"none": True}, "border": {"none": True}}]})
    dc.set_rotation(270)
    dc.set_hole_size(62)
    dc.set_legend({"none": True})
    dc.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    dc.set_plotarea({"layout": {"x": 0.0, "y": 0.0, "width": 1.0, "height": 1.0}, "fill": {"none": True}})
    dc.set_size({"width": 160, "height": 120})
    return dc


def _kpi(b, ws, p, k, c0, c1, titel, sub, feld, icon=None, nps_feld=None, nps_titel=None, gross=False):
    F, rc = b.F, b.rc
    kst = p == "K"
    q = kt.BANK_KURZ if kst else kt.GRUPPE_KURZ
    weiss = dict(bg_color="white")
    breite = X[c1 + 1] - X[c0]
    hoehe = 13 if nps_feld else 8 if gross else 7
    flaeche(ws, k, c0, k + hoehe - 1, c1, F(**weiss))
    _runde_karte(ws, X[c0], X[c1 + 1], k, k + hoehe - 1, "#FFFFFF", NAVY,
                 bottom_row_px=35 if hoehe == 7 else 20)
    ws.write(k, c0, titel, F(**weiss, font_size=14 if gross else 11, font_color=TEXT, valign="vcenter", indent=2))
    ws.write(k + 1, c0, sub, F(**weiss, font_size=13 if gross else 10, font_color="#333333", valign="vcenter", indent=2))
    if icon:  # Größe wie im bisherigen Bericht
        breite_icon = ICON_BREITE.get(icon, 30)
        bild(ws, k, X[c1 + 1] - breite_icon - 10, icon, breite_icon, dy=7)
    diagramm(ws, k + 1, X[c0] + CARD_PAD, _kpi_diagramm(b, p, feld, breite - CARD_PAD * 2))
    mitte = c0 + (c1 - c0 + 1) // 2
    ws.set_row(k + 6, 26)
    klein = F(**weiss, font_size=7, font_color="#333333", text_wrap=True, valign="top", indent=2)
    klein_r = F(**weiss, font_size=7, font_color="#333333", text_wrap=True, valign="top", align="right", indent=2)
    s = b.ctx["stat"]
    if kst:
        def txt(f, art, nps=False):
            ref = rc.kst_stat(f, art)
            fmt = "0" if nps else "0%"
            return f'="{"Min" if art == "min" else "Max"} KST: "&IF({ref}="","-",TEXT({ref},"{fmt}"))'
        for (zc0, zc1, art, fm) in ((c0, mitte - 1, "min", klein), (mitte, c1, "max", klein_r)):
            ws.merge_range(k + 6, zc0, k + 6, zc1, "", fm)
            ws.write_formula(k + 6, zc0, txt(feld, art), fm, "")
    else:
        st = s[feld]
        pf = lambda x: f"{_runden(x * 100)}%"
        ws.merge_range(k + 6, c0, k + 6, mitte - 1, f"Min: {pf(st['min'])}\n1. Drittel: {pf(st['d1'])}", klein)
        ws.merge_range(k + 6, mitte, k + 6, c1, f"Max: {pf(st['max'])}\n3. Drittel: {pf(st['d3'])}", klein_r)
    if not nps_feld:
        return
    zentriert(ws, k + 7, c0, c1, nps_titel, F(**weiss, font_size=10, font_color="#333333", align="center_across", valign="vcenter"))
    diagramm(ws, k + 8, X[c0] + (breite - 160) // 2, _tacho(b, p, nps_feld), dy=9)
    zentriert(ws, k + 8, c0 + 3, c0 + 4, 0, F(**weiss, font_size=7, font_color="#555555", align="center_across", valign="top"))  # "0" über dem Bogen
    # Strich bei 0 quer über den Bogen (Mitte der Karte = Spaltengrenze c0 + 4), wie im bisherigen Bericht
    c_mitte, dx = _spalte_bei(X[c0] + breite // 2 - 1)
    ws.insert_image(k + 8, c_mitte, "strich_null.png", {"image_data": BytesIO(_strich_null()), "x_offset": dx, "y_offset": 9,
                                                       "object_position": 2})
    ref_n = rc.ref(f"{nps_feld}_nps", p)
    zentriert(ws, k + 10, c0 + 3, c0 + 4, f"={ref_n}", F(**weiss, font_size=16, bold=True, font_color=NAVY, align="center_across", valign="bottom", num_format="0"),
              formel=True, cached=rc.wert(f"{nps_feld}_nps"))
    kl = F(**weiss, font_size=7, font_color="#555555", align="center", valign="bottom")
    ws.write_number(k + 11, c0 + 2, -100, kl)  # als Zahl: als Text zeigte Excel das grüne Fehlerdreieck
    ws.write_number(k + 11, c0 + 5, 100, kl)
    key = {"BankWeiterempfehlung": "NPS_Bank", "BeratungWeiterempfehlung": "NPS_Beratung"}[nps_feld]
    orange = F(**weiss, font_size=10, font_color=MID if kst else ORANGE, align="center_across", valign="top")
    if kst:
        zentriert(ws, k + 11, c0 + 3, c0 + 4, f'="{kt.BANK_KURZ}: "&TEXT({rc.ref(nps_feld + "_nps", "D")},"0")', orange, formel=True, cached="")
        for (zc0, zc1, art, fm) in ((c0, c0 + 1, "min", klein), (c0 + 6, c1, "max", klein_r)):
            ws.merge_range(k + 11, zc0, k + 12, zc1, "", fm)
            ws.write_formula(k + 11, zc0, txt(nps_feld, art, True), fm, "")
    else:
        zentriert(ws, k + 11, c0 + 3, c0 + 4, f"{kt.GRUPPE_KURZ}: {_runden(b.oe['k'][key]['nps'])}", orange)
        st = s[key]
        ws.merge_range(k + 11, c0, k + 12, c0 + 1, f"Min: {_runden(st['min'])}\n1. Drittel: {_runden(st['d1'])}", klein)
        ws.merge_range(k + 11, c0 + 6, k + 12, c1, f"Max: {_runden(st['max'])}\n3. Drittel: {_runden(st['d3'])}", klein_r)


# ---- Struktur der Befragten ----------------------------------------------------------------------
def _schritt_befragte(rows):
    """Abstand der Hilfslinien im Diagramm Anzahl Befragte: höchstens etwa 5 Linien bis zum größten Monatswert der Bank.

    Vorher fest 2: bei 30 Befragten je Monat 15 Linien und Beschriftungen, die zu einem schwarzen Balken verschmolzen.
    Für eine kleinere Auswahl im Dashboard KST werden es entsprechend weniger Linien.
    """
    je_monat = {}
    for r in rows:
        d = r["Kontaktdatum"]
        je_monat[(d.year, d.month)] = je_monat.get((d.year, d.month), 0) + 1
    hoechst = max(je_monat.values(), default=1)
    for schritt in (1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000):
        if hoechst / schritt <= 5:
            return schritt
    return 2000


def _struktur(b, ws, p, S0):
    F, rc, wb = b.F, b.rc, b.wb
    spalte = {"B": 1, "K": 2}[p]
    ws.set_row(S0, 22)
    ws.set_row(S0 + 1, 4)
    ws.set_row(S0 + 11, 4)
    ws.set_row(S0 + 12, 6)
    # Karte mit orangem Rand
    for r in range(S0, S0 + 12):
        for c in range(1, 32):
            kw = {"bg_color": "white"}
            if r == S0:
                kw.update(top=1, top_color=ORANGE)
            if r == S0 + 11:
                kw.update(bottom=1, bottom_color=ORANGE)
            if c == 1:
                kw.update(left=1, left_color=ORANGE)
            if c == 31:
                kw.update(right=1, right_color=ORANGE)
            ws.write_blank(r, c, None, F(**kw))
    ws.write(S0, 1, "STRUKTUR DER BEFRAGTEN", F(bg_color="white", font_size=15, font_color=TEXT, valign="vcenter", indent=1, top=1, top_color=ORANGE,
                                                 left=1, left_color=ORANGE))
    T0 = S0 + 2
    kachel = F(bg_color=TILE)
    kopf = F(bg_color=TILE, bold=True, font_size=12, font_color=TEXT, align="center_across", valign="vcenter")
    kachel_spalten = [(1, 8), (10, 17), (19, 24), (26, 31)]
    for c0, c1 in kachel_spalten:
        flaeche(ws, T0, c0, T0 + 8, c1, kachel)
        _runde_karte(ws, X[c0], X[c1 + 1], T0, T0 + 8, TILE, "#FFFFFF")
    n_ref = rc.ref("n", p)
    # Kachel 1: Anzahl und Verlauf
    zentriert(ws, T0, 1, 8, f'={n_ref}&" Befragte"', kopf, formel=True, cached=f"{rc.wert('n')} Befragte")
    bild(ws, T0, X[1] + 8, "gruppe.png", ICON_BREITE["gruppe.png"], dy=1)
    ch = wb.add_chart({"type": "line"})
    if p == "K":
        # Achse folgt dem Zeitraumfilter: benannte Bereiche (BEREICH.VERSCHIEBEN) nur über die Monate im gewählten Zeitraum
        blatt = f"'{ws.get_name()}'"
        z0 = rc.monat_start + 2
        # zweistufig wie im Dashboard BLZ: Jahr (Spalte F, steht beim ersten gezeigten Monat und im Jänner) und Monat (Spalte G)
        wb.define_name(f"{blatt}!BefrAchse", f"=OFFSET(Rechnung!$F${z0},Rechnung!{rc.monat_anf},0,Rechnung!{rc.monat_anz},2)")
        wb.define_name(f"{blatt}!BefrWerte", f"=OFFSET(Rechnung!$C${z0},Rechnung!{rc.monat_anf},0,Rechnung!{rc.monat_anz},1)")
        kat, werte = f"={blatt}!BefrAchse", f"={blatt}!BefrWerte"
    else:
        kat = ["Rechnung", rc.monat_start + 1, 3, rc.monat_ende, 4]
        werte = ["Rechnung", rc.monat_start + 1, spalte, rc.monat_ende, spalte]
    ch.add_series({"categories": kat, "values": werte, "line": {"color": NAVY, "width": 2.75}, "marker": {"type": "none"}})
    ch.set_legend({"none": True})
    ch.set_x_axis({"num_font": {"size": 6, "rotation": 0}, "line": {"color": "#999999"}, "major_tick_mark": "none",
                   "name": "Zeitpunkt SiCo-Kontakt", "name_font": {"size": 7, "bold": False}})
    ch.set_y_axis({"num_font": {"size": 7}, "min": 0, "major_unit": _schritt_befragte(b.rows),
                   "major_gridlines": {"visible": True, "line": {"color": "#BBBBBB", "width": 0.5}},
                   "name": "Anzahl Befragte", "name_font": {"size": 7, "bold": False}, "line": {"none": True}})
    ch.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    ch.set_plotarea({"fill": {"none": True}})
    ch.set_size({"width": X[9] - X[1] - CARD_PAD * 2, "height": 156})
    diagramm(ws, T0 + 1, X[1] + CARD_PAD, ch, dy=2)
    # Kachel 2: Geschlecht
    zentriert(ws, T0, 10, 17, "Geschlechtsverteilung", kopf)
    gl = b.stats["geschlechter"]
    g0, g1 = rc.zeile[f"ges_{gl[0]}"], rc.zeile[f"ges_{gl[-1]}"]
    dn = wb.add_chart({"type": "doughnut"})
    # wie im bisherigen Bericht: Verlauf rosé-violett und blau, dicker Ring
    farben = {"Weiblich": ["#7E6B9E", "#C98BB0"], "Männlich": ["#9DC3E6", "#2E75B6"]}
    dn.add_series({"categories": ["Rechnung", g0, 4, g1, 4], "values": ["Rechnung", g0, spalte, g1, spalte],
                   "points": [{"gradient": {"colors": farben[g], "type": "linear", "angle": 90},
                               "border": {"color": "#FFFFFF", "width": 1.25}}
                              if g in farben else {"fill": {"color": GREY}, "border": {"none": True}} for g in gl]})
    dn.set_hole_size(72)
    dn.set_legend({"none": True})
    dn.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    dn.set_plotarea({"layout": {"x": 0.0, "y": 0.0, "width": 1.0, "height": 1.0}, "fill": {"none": True}})
    # großer, schmaler Ring über die ganze Kartenhöhe wie im bisherigen Bericht, Paar im Loch, Prozente links und rechts
    dn.set_size({"width": 132, "height": 132})
    xm = X[10] + (X[18] - X[10]) // 2
    diagramm(ws, T0 + 1, xm - 66, dn, dy=0)
    bild(ws, T0 + 1, xm - 1, "frau.png", hoehe=44, mitte=66, rechts=True)
    bild(ws, T0 + 1, xm + 1, "mann.png", hoehe=44, mitte=66)
    for gname, c0, c1, farbe in (("Weiblich", 10, 11, "#7F8797"), ("Männlich", 16, 17, "#4A78B5")):
        fm = F(bg_color=TILE, font_size=18, font_color=farbe, align="center", valign="vcenter", num_format="0%")
        ws.merge_range(T0 + 3, c0, T0 + 5, c1, "", fm)
        if gname in gl:
            ws.write_formula(T0 + 3, c0, f"={rc.ref(f'ges_{gname}', p)}", fm, rc.wert(f"ges_{gname}"))
    # Kacheln 3 und 4: Balken
    for titel, (c0, c1), namen, praefix, icon in (("Altersgruppen", kachel_spalten[2], b.stats["alter"], "alt", "familie.png"),
                                                  ("Kundentyp", kachel_spalten[3], b.stats["typen"], "typ", "flipchart.png")):
        zentriert(ws, T0, c0, c1, titel, kopf)
        breite_icon = ICON_BREITE.get(icon, 26)
        bild(ws, T0, X[c1 + 1] - breite_icon - 8, icon, breite_icon, dy=1, ersatz="gruppe.png")
        a0, a1 = rc.zeile[f"{praefix}_{namen[0]}"], rc.zeile[f"{praefix}_{namen[-1]}"]
        bc = wb.add_chart({"type": "bar"})
        bc.add_series({"categories": ["Rechnung", a0, 4, a1, 4], "values": ["Rechnung", a0, spalte, a1, spalte], "fill": {"color": NAVY}, "gap": 60,
                       "data_labels": {"value": True, "num_format": "0%", "position": "outside_end", "font": {"size": 8}}})
        bc.set_legend({"none": True})
        bc.set_y_axis({"reverse": True, "num_font": {"size": 9 if praefix == "alt" else 8}, "line": {"none": True}, "major_tick_mark": "none"})
        bc.set_x_axis({"visible": False, "min": 0, "max": 1, "major_gridlines": {"visible": False}})
        bc.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
        # Altersgruppen: kurze Beschriftung, die Balken nutzen die Breite (wie im bisherigen Bericht)
        lage = {"x": 0.34, "width": 0.50} if praefix == "alt" else {"x": 0.50, "width": 0.38}
        bc.set_plotarea({"layout": {**lage, "y": 0.06, "height": 0.88}, "fill": {"none": True}})
        bc.set_size({"width": X[c1 + 1] - X[c0] - CARD_PAD * 2, "height": 156})
        diagramm(ws, T0 + 1, X[c0] + CARD_PAD, bc, dy=2)


# ---- Ranking / Top 3 -----------------------------------------------------------------------------
def _ranking(b, ws, p, r):
    F, rc, cfg = b.F, b.rc, b.cfg
    weiss = dict(bg_color="white")
    flaeche(ws, r, 19, r + 11, 31, F(**weiss))
    kopf = F(**weiss, font_size=14, font_color="#404040", valign="vcenter", indent=1)
    if p == "K":
        _runde_karte(ws, X[19], X[32], r, r + 11, "#FFFFFF", NAVY)
        ws.merge_range(r, 19, r + 1, 31, f"TOP 3 RANKING IN {kt.BANK_KURZ} - GESAMTSCORE", kopf)
        kopf_tab = F(bg_color=NAVY, font_color="white", font_size=12, align="center", valign="vcenter")  # dunkel wie bisher
        ws.merge_range(r + 3, 22, r + 3, 23, "Rang", kopf_tab)
        ws.merge_range(r + 3, 24, r + 3, 27, "Kostenstelle", kopf_tab)
        for i in range(3):
            rr = r + 4 + i
            ws.merge_range(rr, 22, rr, 23, f"{i + 1}.", F(**weiss, font_size=12, align="center", valign="vcenter"))
            fm = F(**weiss, font_size=12, align="center", valign="vcenter")
            ws.merge_range(rr, 24, rr, 27, "", fm)
            ws.write_formula(rr, 24, f'=IFERROR(INDEX({rc.kst_namen},MATCH(LARGE({rc.kst_rang},{i + 1}),{rc.kst_rang},0)),"")', fm, "")
        return
    rg = b.ctx["ranking"]
    _runde_karte(ws, X[19], X[32], r, r + 11, "#FFFFFF", NAVY)
    ws.merge_range(r, 19, r + 1, 31, f"RANKING IN {kt.GRUPPE_KURZ} - GESAMTSCORE", kopf)
    bild(ws, r, X[31 + 1] - 100, "karte.png", 74, dy=4)
    bild(ws, r + 1, X[31 + 1] - 32, "podest.png", 24, dy=12)  # Siegertreppchen wie im bisherigen Bericht
    for i, (nr, rest, delta) in enumerate([(rg["rang"], f"Platz von {rg['von']} ausgewerteten Banken", rg["delta"]),
                                           (rg["cluster_rang"], f"Platz von {rg['cluster_von']} gleichen Cluster-Banken", rg["cluster_delta"])]):
        rr = r + 3 + i * 3
        ws.merge_range(rr, 19, rr + 1, 19, f"{nr}.", F(**weiss, bold=True, font_size=18, align="right", valign="vcenter"))
        ws.merge_range(rr, 20, rr + 1, 28, rest, F(**weiss, font_size=13, valign="vcenter", indent=1))
        ws.merge_range(rr, 29, rr + 1, 31, f"Δ {delta:.1f} PP".replace(".", ","), F(**weiss, font_size=12, align="right", valign="vcenter", indent=1))


# ---- Eckdaten ------------------------------------------------------------------------------------
def _eckdaten(b, ws, p, r):
    F, rc = b.F, b.rc
    kst = p == "K"
    _navy_zeilen(b, ws, r, r + 5)
    ws.set_row(r + 5, 6)
    weiss = dict(bg_color=NAVY, font_color="white", font_size=11, bold=True, valign="vcenter")  # alle Zeilen fett wie bisher
    ws.write(r, 1, "Eckdaten zur Studie:" if kst else f"Eckdaten zur Studie / {kt.GRUPPE_KURZ} Vergleichsdaten:", F(**weiss))
    n_ref = rc.ref("n", p)
    datum = lambda ref: f'TEXT(DAY({ref}),"00")&"."&TEXT(MONTH({ref}),"00")&"."&YEAR({ref})'
    if kst:
        ws.write_formula(r + 1, 1, f'="n="&{n_ref}&" Kund:innen der {b.bank} nach einem persönlichen Beratungsgespräch"', F(**weiss), f"n={rc.wert('n')}")
        dmin, dmax = rc.ref("datum_min", p), rc.ref("datum_max", p)
        ws.write_formula(r + 2, 1, f'=IF({n_ref}=0,"","Befragungszeitraum: "&{datum(dmin)}&" - "&{datum(dmax)})', F(**weiss), "")
        ws.write_formula(r + 3, 1, f'="Dauer des Interviews: Ø "&ROUND({rc.ref("loi", p)},0)&" Sekunden | Online-Befragung"', F(**weiss), "")
    else:
        rows = b.oe["rows"]
        loi = [x["LoI"] for x in rows if x["LoI"] is not None and 0 <= x["LoI"] <= 600]
        d0, d1 = min(x["Befragungsdatum"] for x in rows), max(x["Befragungsdatum"] for x in rows)
        ws.write(r + 1, 1, f"n={_deutsch(len(rows))} {kt.KUNDEN_GRUPPE} nach einem persönlichen Beratungsgespräch", F(**weiss))
        ws.write(r + 2, 1, f"Befragungszeitraum: {d0:%d.%m.%Y} - {d1:%d.%m.%Y}", F(**weiss))
        ws.write(r + 3, 1, f"Dauer des Interviews: Ø {_runden(sum(loi) / len(loi)) if loi else 0} Sekunden | Online-Befragung", F(**weiss))
    sel_fmt = F(bg_color=NAVY, font_color="#C9D6E2", font_size=8, valign="vcenter")
    if kst:  # Fußzeile wie im bisherigen Bericht: "GESCHLECHT Männlich, Weiblich  |  ALTER ...  |  KUNDENTYP ..."
        ws.write_formula(r + 4, 1, f"={rc.wf.fuss_text}", sel_fmt, rc.wf.fuss_cached())
    # Legende
    box = F(bg_color=NAVY, font_color="white", font_size=11, bold=True, border=1, border_color="white", text_wrap=True, valign="vcenter", indent=1)
    marker, farbe = ("▼", MID) if kst else ("▼", ORANGE)
    rb = kt.BANK_KURZ if kst else kt.GRUPPE_LANG
    streu = "auswertbaren KST" if kst else f"auswertbaren BLZ in der {kt.GRUPPE_VERBUND}"
    ws.merge_range(r + 1, 19, r + 3, 31, "", box)
    ws.write_rich_string(r + 1, 19, F(font_color=farbe, bold=True, font_size=13), marker, F(font_color="white", bold=True, font_size=11), f" ... Ø Wert {rb}\n",
                         F(font_color="white", bold=True, font_size=11), "¦¦", F(font_color="white", bold=True, font_size=11),
                         f" ... Streuung: niedrigster/höchster Wert einer {streu}", box)


# ---- Details -------------------------------------------------------------------------------------
def _details(b, ws, p, r):
    F, rc, wb = b.F, b.rc, b.wb
    kst = p == "K"
    oek = b.oe["k"]
    ZH = 18  # Zeilenhöhe in pt (24 px)
    ZP = 24
    breite_chart = X[LETZTE] - X[14] - 6
    _kopf(b, ws, p, r, "AUSWERTUNG KOSTENSTELLEN IM DETAIL*" if kst else "BANKERGEBNISSE IM DETAIL*", None, kst_formel=kst)
    r += 3
    rot = wb.add_format({"font_color": "#9C1C1C", "bold": True})

    def block(r, band, kat, zeilen, farben, nps=False, kopf_links=None):
        n = len(zeilen)
        ws.set_row(r, 22)
        flaeche(ws, r, 1, r, 31, F(bg_color=CYAN))
        ws.write(r, 1, band, F(bg_color=CYAN, bold=True, font_size=11, font_color=TEXT, valign="vcenter", indent=1))
        flaeche(ws, r + 1, 1, r + 1 + n, 31, F(bg_color="white"))
        _runde_karte(ws, X[1], X[32], r, r, CYAN, NAVY, corners=("TL", "TR"))
        _runde_karte(ws, X[1], X[32], r + 1, r + 1 + n, "#FFFFFF", NAVY,
                     bottom_row_px=24, corners=("BL", "BR"))
        ws.set_row(r + 1, ZH)
        if kopf_links:
            ws.write(r + 1, 1, kopf_links, F(bg_color="white", italic=True, font_size=10, valign="vcenter", indent=1))
        if nps:
            ws.write(r + 1, 13, "NPS", F(bg_color="white", bold=True, font_size=11, align="center", valign="vcenter"))
        d0 = rc.reserviere(n)
        for i, z in enumerate(zeilen):
            rr = r + 2 + i
            ws.set_row(rr, ZH)
            rc.ws.write_string(d0 + i, 0, z["label"])
            for j, nm in enumerate(z["namen"]):
                rc.ws.write_formula(d0 + i, 1 + j, f"=100*{rc.ref(nm, p)}", None, 100 * rc.wert(nm))
            nk = len(z["namen"])
            rc.ws.write_formula(d0 + i, 1 + nk, f"=MAX(0,100-SUM(B{d0 + i + 1}:{xl_col_to_name(nk)}{d0 + i + 1}))", None,
                                max(0, 100 - sum(100 * rc.wert(nm) for nm in z["namen"])))
            gross = z.get("art") == "gesamt"
            kw = dict(bg_color="white", font_size=12 if gross else 10, font_color=TEXT if gross else "black", align="right", valign="vcenter", indent=1)
            if z.get("linie"):
                kw.update(top=1, top_color=NAVY)
            c_von = 2 if z.get("gruppe") else 1
            c_bis = 12
            ws.merge_range(rr, c_von, rr, c_bis, z["label"], F(**kw))
            if nps:
                nref = rc.ref(z["vgl"] + "_nps", p)
                ws.write_formula(rr, 13, f"={nref}", F(bg_color="white", font_size=12, align="center", valign="vcenter", num_format="0"), rc.wert(z["vgl"] + "_nps"))
            elif not gross:
                tbn = _tb(z["vgl"])
                vgl = f"{rc.ref(tbn, 'D')}" if kst else repr(float(oek[z["vgl"]]))
                ws.write_formula(rr, HELFER, f"=IF({rc.ref(tbn, p)}<{vgl}-Abw,1,0)", None, 0)
                ws.conditional_format(rr, c_von, rr, c_bis, {"type": "formula", "criteria": f"=${xl_col_to_name(HELFER)}{rr + 1}=1", "format": rot})
        for g in {z["gruppe"]: z for z in zeilen if z.get("gruppe")}:
            idx = [i for i, z in enumerate(zeilen) if z.get("gruppe") == g]
            ws.merge_range(r + 2 + idx[0], 1, r + 2 + idx[-1], 1, "im Gespräch" if g == "im" else "der Berater /\ndie Beraterin",  # wie im bisherigen Bericht und im PDF
                           F(bg_color="white", italic=True, font_size=9, rotation=90, align="center", valign="vcenter", text_wrap=True,
                             top=1, top_color=NAVY))
        ch = wb.add_chart({"type": "bar", "subtype": "stacked"})
        for j, k in enumerate(kat):
            ch.add_series({"name": k, "categories": ["Rechnung", d0, 0, d0 + n - 1, 0], "values": ["Rechnung", d0, 1 + j, d0 + n - 1, 1 + j],
                           "fill": {"color": farben[j]}, "gap": 25,
                           "data_labels": {"value": True, "num_format": '[<0.5]"";0', "font": {"size": 9, "color": "white"}}})
        ch.set_y_axis({"reverse": True, "visible": False})
        ch.set_x_axis({"min": 0, "max": 100, "visible": False, "major_gridlines": {"visible": False}})
        anteil = 1 / (n + 1)
        ch.set_legend({"position": "top", "font": {"size": 8}, "layout": {"x": 0.0, "y": 0.0, "width": 1.0, "height": anteil}})
        ch.set_plotarea({"layout": {"x": 0.0, "y": anteil, "width": 1.0, "height": 1 - anteil}, "fill": {"none": True}})
        ch.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
        ch.set_size({"width": breite_chart - CARD_PAD * 2, "height": ZP * (n + 1)})
        diagramm(ws, r + 1, X[14] + CARD_PAD, ch)
        ws.set_row(r + 2 + n, 6)
        return r + 3 + n

    z_zf = [dict(label=LABELS[x], namen=[f"{x}_{c}" for c in CODES], vgl=x) for x in ("BankZufriedenheit", "BeratungZufriedenheit")]
    r = block(r, kt.BLOCK_ZUFRIEDENHEIT,
              KAT_ZF, z_zf, STAPEL)
    z_ber = [dict(label="GESAMTBEURTEILUNG", namen=[f"mBER_{c}" for c in CODES], vgl="BeratungsQ", art="gesamt")]
    for i, x in enumerate(kz.BERATUNG_ITEMS):
        z_ber.append(dict(label=LABELS[x], namen=[f"{x}_{c}" for c in CODES], vgl=x, gruppe="im" if i < 4 else "berater", linie=i in (0, 4)))
    z_ber[0]["linie"] = False
    r = block(r, kt.BLOCK_BERATUNG, KAT_ZU, z_ber, STAPEL,
              kopf_links="Im Beratungsgespräch - / Der Berater / Die Beraterin -")
    z_svc = [dict(label="GESAMTBEURTEILUNG", namen=[f"mSVC_{c}" for c in CODES], vgl="ServiceQ", art="gesamt")]
    for i, x in enumerate(kz.SERVICE_ITEMS):
        z_svc.append(dict(label=LABELS[x], namen=[f"{x}_{c}" for c in CODES], vgl=x, linie=i == 0))
    r = block(r, kt.BLOCK_SERVICE, KAT_ZU, z_svc, STAPEL)
    z_nps = [dict(label="Weiterempfehlung Bank", namen=["BankWeiterempfehlung_pro", "BankWeiterempfehlung_pas", "BankWeiterempfehlung_det"], vgl="BankWeiterempfehlung"),
             dict(label="Weiterempfehlung Beratung", namen=["BeratungWeiterempfehlung_pro", "BeratungWeiterempfehlung_pas", "BeratungWeiterempfehlung_det"],
                  vgl="BeratungWeiterempfehlung")]
    r = block(r, kt.BLOCK_WEITEREMPFEHLUNG, KAT_NPS, z_nps, NPSF, nps=True)
    bez = kt.BANK_KURZ if kst else kt.GRUPPE_LANG
    ws.set_row(r, 22)
    flaeche(ws, r, 0, r, LETZTE, F(bg_color=NAVY))
    ws.write(r, 1, f"* Ergebnisse in Prozent | Ergebnisse auf ganze Zahlen gerundet, daher Rundungsdifferenzen möglich | rot geschriebene Items: "
                   f"Abweichung vom Ø Wert {bez} >-{b.cfg.abweichung_pp} %-Pkte",
             F(bg_color=NAVY, font_color="white", font_size=9, valign="vcenter"))
    if kst:  # wie im bisherigen Bericht: Auswahl unter der Fußnote
        r += 1
        ws.set_row(r, 18)
        flaeche(ws, r, 0, r, LETZTE, F(bg_color=NAVY))
        ws.write_formula(r, 1, f"={b.rc.wf.fuss_text}", F(bg_color=NAVY, font_color="#C9D6E2", font_size=8, valign="vcenter"),
                         b.rc.wf.fuss_cached())
    return r


# ---- Dashboard -----------------------------------------------------------------------------------
def zeichne(b, ws, p):
    """Schreibt Dashboard BLZ (p = 'B') bzw. Dashboard KST (p = 'K') einschließlich Detailseite."""
    F = b.F
    kst = p == "K"
    ws.hide_gridlines(2)
    ws.set_default_row(15)
    ws.set_zoom(75 if kst else 100)
    navy = F(bg_color=NAVY)
    for c, w in enumerate(SPALTEN):
        ws.set_column_pixels(c, c, w, navy)
    ws.set_column(HELFER, HELFER, 8, None, {"hidden": True})
    R0 = 0 if kst else 3
    if not kst:
        for rr in range(3):
            ws.set_row(rr, 0)
    _kopf(b, ws, p, R0, "AUSWERTUNG KOSTENSTELLEN" if kst else f"BANKERGEBNISSE - VERGLEICH {b.cfg.gruppe}", "Ergebnisdashboard",
          kst_formel=kst)
    ws.set_row(R0 + 3, 6)
    S0 = R0 + 4
    _struktur(b, ws, p, S0)
    K0 = S0 + 13
    _kpi(b, ws, p, K0, 1, 8, "BANK", "Top Box Zufriedenheit", "BankZufriedenheit", "bank.png", "BankWeiterempfehlung",
         "NPS Weiterempfehlung Bank nach Beratungsgespräch")
    _kpi(b, ws, p, K0, 10, 17, "BERATUNG", "Top Box Zufriedenheit", "BeratungZufriedenheit", "handschlag.png", "BeratungWeiterempfehlung",
         "NPS Weiterempfehlung Beratung")
    _kpi(b, ws, p, K0, 19, 31, "GESAMTSCORE", "Top Box Ø aller Kategorien", "GesamtZF", None, gross=True)
    _ranking(b, ws, p, K0 + 9)
    _kpi(b, ws, p, K0 + 14, 1, 8, "SERVICEQUALITÄT", "Top Box Ø der Einzelfragen", "ServiceQ", "werkzeug.png")
    _kpi(b, ws, p, K0 + 14, 10, 17, "BERATUNGSQUALITÄT", "Top Box Ø der Einzelfragen", "BeratungsQ", "sterne.png")
    ws.set_row(K0 + 21, 6)
    E0 = K0 + 22
    _eckdaten(b, ws, p, E0)
    D0 = E0 + 6
    letzte = _details(b, ws, p, D0)
    ws.set_landscape()
    ws.set_paper(9)
    ws.set_margins(left=0.2, right=0.2, top=0.2, bottom=0.2)
    ws.center_horizontally()
    ws.fit_to_pages(1, 0)
    ws.print_area(R0, 0, letzte, LETZTE)
    ws.set_h_pagebreaks([D0])
    ws.freeze_panes(3, 0)
    if kst:  # Häkchen-Leiste rechts neben dem Druckbereich (erst jetzt, weil sie die Zeilenhöhen des Dashboards braucht)
        b.rc.wf.filterleiste(ws, F, LETZTE + 1, R0 + 3, b.rc.ref("n", "K"), "Mind")
