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
BALKEN_RAND = 30  # px vom Kartenrand bis Balkenanfang bzw. -ende (links "0", rechts "100" daneben)
CARD_RADIUS = 8
_CARD_CORNERS = {}

LABELS = kt.LABELS
KAT_ZF = ["sehr zufrieden", "eher zufrieden", "weniger zufrieden", "gar nicht zufrieden", "k.A."]
KAT_ZU = ["trifft voll und ganz zu", "trifft eher zu", "trifft weniger zu", "trifft gar nicht zu", "k.A."]
KAT_NPS = ["Promotoren (9 bis 10)", "Passive (7 bis 8)", "Detraktoren (0 bis 6)", "k.A."]

# Spaltenraster in Pixel: Rand | Bank-Spalte (8) | Lücke | Beratung-Spalte (8) | Lücke | Struktur 3 (6) | Lücke | Struktur 4 (6) | Rand
# Inhaltsspalten rund 20 % breiter als zuerst (vorher 43/42 und 44 px; Wunsch 05.12.2026: Karten breiter, unter Windows wurden
# Texte abgeschnitten oder überlagert); Ränder (18) und Lücken (8) bleiben, alles in den Karten richtet sich nach X
SPALTEN = [18, *[52, 51] * 4, 8, *[52, 51] * 4, 8, *[53] * 6, 8, *[53] * 6, 18]
X = [0]
for _w in SPALTEN:
    X.append(X[-1] + _w)
LETZTE = len(SPALTEN) - 1  # Randspalte rechts
HELFER = 100  # versteckte Spalte für Bedingungen
TACHO_B, TACHO_H, TACHO_DY = 160, 120, 13  # Tacho-Diagramm, Mitte = Grundlinie des Halbkreises
TACHO_RING = 102  # gezeichneter Außendurchmesser des Rings (Excel lässt innen etwas Rand), in Excel gemessen

# Breite der Symbole in Pixel, wie im bisherigen Bericht
ICON_BREITE = {"gruppe.png": 33, "familie.png": 58, "flipchart.png": 27, "bank.png": 37, "handschlag.png": 46,
               "werkzeug.png": 33, "sterne.png": 52}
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


# Arial fett: Zeichenbreiten in 1/2048 em (aus arialbd.ttf), für Texte, deren Länge vom Banknamen abhängt
_ARIAL_FETT_EM = {z: w for w, zs in (
    (487, "'"), (569, " ,./I\\ijlí"), (573, "|"), (682, "!()-:;[]`ft²³"), (797, "*r{}"), (819, "°"), (971, '"'), (1024, "z"),
    (1139, "#$0123456789J_acekvsxyäéèáà€–"), (1196, "+<=>^~"), (1251, "?FLTZbdghnopquößóúø"), (1366, "EPSVXYÉ"),
    (1479, "&ABCDHKNRUÄÜ"), (1593, "GOQwÖØ"), (1706, "M"), (1821, "%m"), (1933, "W"), (1997, "@"), (2048, "—…")) for z in zs}


_ARIAL_EM = {z: w for w, zs in ((391, "'"), (455, "ijl"), (532, "|"), (569, " !,./:;I[\\]ftí"), (682, "()-`r²³"), (684, "{}"),
    (727, '"'), (797, "*"), (819, "°"), (961, "^"), (1024, "Jcksvxyz"), (1139, "#$0123456789?L_abdeghnopquäöüéèáàóú€–"),
    (1196, "+<=>~"), (1251, "FTZßø"), (1366, "&ABEKPSVXYÄ"), (1479, "CDHNRUwÜ"), (1593, "GOQÖØ"), (1706, "Mm"), (1821, "%"),
    (1933, "W"), (2048, "—…"), (2079, "@")) for z in zs}


_SCHRIFTDATEIEN = {False: ("C:/Windows/Fonts/arial.ttf", "/Applications/Microsoft Excel.app/Contents/Resources/DFonts/arial.ttf"),
                   True: ("C:/Windows/Fonts/arialbd.ttf", "/Applications/Microsoft Excel.app/Contents/Resources/DFonts/arialbd.ttf")}
_SCHRIFTEN = {}


def _breite(text, pt, fett, tabelle):
    """Breite in px wie Excel unter Windows (Arial, 96 dpi, 6 % Reserve): mit der Schriftdatei (gehintet wie unter Windows),
    sonst aus der Tabelle der Zeichenbreiten mit 10 % mehr Reserve (kleine Schriften laufen gehintet bis 9 % breiter)."""
    from PIL import ImageFont
    key = (fett, pt)
    if key not in _SCHRIFTEN:
        _SCHRIFTEN[key] = None
        for datei in _SCHRIFTDATEIEN[fett]:
            try:
                _SCHRIFTEN[key] = ImageFont.truetype(datei, size=pt * 96 / 72)
                break
            except OSError:
                pass
    if _SCHRIFTEN[key] is not None:
        return 1.06 * _SCHRIFTEN[key].getlength(text)
    ppem = pt * 96 / 72
    em = [tabelle.get(z, 1479) * ppem / 2048 for z in text]
    return 1.16 * max(sum(map(round, em)), sum(em))


def textbreite(text, pt):
    return _breite(text, pt, False, _ARIAL_EM)


def textbreite_fett(text, pt):
    return _breite(text, pt, True, _ARIAL_FETT_EM)


def _spalte_bei(x):
    c = max(i for i in range(len(X) - 1) if X[i] <= x)
    return c, x - X[c]


def bild(ws, r, x, name, breite=None, dy=0, ersatz=None, hoehe=None, mitte=None, rechts=False, max_hoehe=None):
    """Bild mit linker Kante bei Pixel x (vom Blattanfang) in Zeile r.

    Größe über `breite` oder `hoehe` (Pixel, Seitenverhältnis bleibt). `mitte`: senkrechte Bildmitte in Pixel ab Zeile r
    (statt dy). `rechts`: x ist die rechte Kante. `max_hoehe`: kleiner skalieren, falls das Bild sonst höher würde. Fehlt das Bild in qc/bilder, wird `ersatz` genommen bzw. nichts eingefügt.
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
    if max_hoehe:
        s = min(s, max_hoehe / (h * 96 / dpi))
    if mitte is not None:
        dy = max(0, round(mitte - h * 96 / dpi * s / 2))
    if rechts:
        x = x - round(w * 96 / dpi * s)
    c, dx = _spalte_bei(x)
    ws.insert_image(r, c, str(pfad), {"x_offset": dx, "y_offset": dy, "x_scale": s, "y_scale": s, "object_position": 2})


def diagramm(ws, r, x, ch, dy=0):
    c, dx = _spalte_bei(x)
    ws.insert_chart(r, c, ch, {"x_offset": dx, "y_offset": dy, "object_position": 2})


def _textfeld(ws, r, mx, my, breite, hoehe, text, groesse, farbe, fett=False):
    """Textfeld ohne Rahmen und Füllung, Text mittig um (mx, my) in Pixel ab Zeile r. Text "=Blatt!$A$1" verknüpft die Zelle."""
    c, dx = _spalte_bei(round(mx - breite / 2))
    opt = {"x_offset": dx, "y_offset": round(my - hoehe / 2), "width": breite, "height": hoehe, "object_position": 2,
           "font": {"name": "Arial", "size": groesse, "color": farbe, "bold": fett},
           "align": {"vertical": "middle", "horizontal": "center"}, "fill": {"none": True}, "line": {"none": True}}
    if text.startswith("="):
        opt["textlink"] = text
        text = ""
    ws.insert_textbox(r, c, text, opt)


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
        ecke = _card_corner(fill, outside, corner, border_color, border_width, radius)
        if corner.endswith("R") and x1 in X and X[X.index(x1) - 1] <= x:
            # Rechte Ecke als Streifen über die ganze letzte Spalte, an Zellen verankert (endet genau am Spaltenende).
            # Ein frei gesetztes Bild am Spaltenende landet in Excel für Mac einige Pixel zu früh (heller Rand rechts).
            col = X.index(x1) - 1
            breite = x1 - X[col]
            # 1 px durchsichtig über das Spaltenende hinaus, damit der Anker in der nächsten Spalte liegt (sonst rechnet
            # Excel für Mac das Ende wieder als Abstand innerhalb der Spalte)
            with Image.open(BytesIO(ecke)) as eck:
                band = Image.new("RGBA", (breite + 1, radius), (0, 0, 0, 0))
                band.paste(eck, (breite - radius, 0))
            stream = BytesIO()
            band.save(stream, format="PNG", dpi=(96, 96))
            ws.insert_image(row, col, f"card_{corner}_{radius}_{breite}.png", {
                "image_data": stream, "x_offset": 0, "y_offset": dy, "object_position": 1,
            })
            continue
        col, dx = _spalte_bei(x)
        name = f"card_{corner}_{radius}.png"
        ws.insert_image(row, col, name, {
            "image_data": BytesIO(ecke), "x_offset": dx, "y_offset": dy, "object_position": 2,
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


NPS_SCHLUESSEL = {"BankWeiterempfehlung": "NPS_Bank", "BeratungWeiterempfehlung": "NPS_Beratung"}
DETAIL_TITEL_PT = 36  # Titelzeile der Detailseite (vorher 30 pt), Abstand unter dem Trennstrich
KOPF_OBEN_PT = 38  # Titelzeile ganz oben (vorher 30 pt, Titel klebte am oberen Rand)


def _kopf(b, ws, p, r, untertitel, dritte=None, kst_formel=False, satz="K", logo=True):
    F, rc = b.F, b.rc
    # Kopf ganz oben (mit Logo) mit Abstand über dem Titel (Wunsch 05.12.2026): Titelzeile höher, Titel unten in der Zeile
    h0 = KOPF_OBEN_PT if logo else 30
    ws.set_row(r, h0)
    ws.set_row(r + 1, 18)
    ws.set_row(r + 2, 24 if dritte else 6)
    _navy_zeilen(b, ws, r, r + 2)
    # Titel bis vor das Logo; bei langem Banknamen kleinere Schrift statt ins Logo zu laufen
    titel = f"BERATUNGSQUALITÄT {b.name}"
    platz = X[LETZTE] - 200 - X[1] - 3 - 12
    groesse = next((g for g in (20, 19, 18, 17, 16, 15, 14, 13) if textbreite(titel, g) <= platz), 12)
    ws.write(r, 1, titel, F(bg_color=NAVY, font_color="white", font_size=groesse, valign="bottom" if logo else "vcenter"))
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
    if logo:  # je Blatt nur einmal ganz oben (wie im bisherigen Bericht), nicht nochmals über der Detailseite
        # senkrecht mittig im blauen Kopf (bisher bündig oben, saß zu hoch)
        kopf_px = (h0 + 18 + (24 if dritte else 6)) / 0.75
        bild(ws, r, X[LETZTE] - 200, "logo.png", 190, mitte=kopf_px / 2, max_hoehe=kopf_px - 16)


# ---- Diagramme -----------------------------------------------------------------------------------
def _kpi_diagramm(b, p, feld, breite, gross=False, tiefer=0, frei_ab=0):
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
    else:
        vgl = b.oe["k"][feld]
        s = b.ctx["stat"][feld]
        ws.write_number(r + 2, 1, vgl)
        for off, key in ((3, "min"), (5, "max")):
            for i in range(2):
                ws.write_number(r + off + i, 1, s[key])
    # Lage in px ab Oberkante des Diagramms: Balken oben, darunter Min und Max (wie im bisherigen Bericht direkt unter dem Balken,
    # links bündig mit dem Balkenanfang, rechts bündig mit dem Balkenende). Der Balken steht in der oberen von zwei gleich hohen
    # Kategorien, die untere bleibt leer und trägt die Beschriftung, so sitzt alles unabhängig von Excel-Version und Bildschirm.
    oben, dick = (48, 52) if gross else (50, 36)  # Gesamtscore deutlich dicker
    # Lücke zwischen den Kategorien: bestimmt, wie weit die Zeichenfläche unter den Balken reicht. Mit `tiefer` (Bank, Beratung)
    # stünde "1. Drittel" sonst knapp über der Unterkante; Excel unter Windows schiebt die Beschriftung dann nach oben auf
    # "Min". Größere Lücke = Zeichenfläche rund 24 px länger, Balken und Beschriftungen bleiben, wo sie sind
    luecke = 0.6 if tiefer else 0.15
    band = dick * (1 + luecke)
    y0 = oben - dick * luecke / 2
    hoehe_plot = 2 * band
    y2 = lambda px: round(1 - (px - y0) / hoehe_plot, 4)
    # Waagerecht: Achsen von -rest bis 1 + rest, damit Beschriftungen knapp neben 0 und 100 Platz haben; Excel rückt
    # Beschriftungen rund 8 px vom Punkt ab, daher sitzen Min/Max-Punkte um diese 8 px außerhalb des Balkens
    balken_px = breite - 2 * (BALKEN_RAND - CARD_PAD)
    # Überstand der Achse links und rechts; bei breiten Karten (Gesamtscore) kleiner, damit die Zeichenfläche im Diagramm bleibt
    rest = min(0.04, round((breite * 0.99 - balken_px) / (2 * balken_px), 4))
    versatz = round(8 / balken_px, 4)
    # Dreieck mit der Spitze ein Stück im Balken (wie im bisherigen Bericht), Text knapp darüber: eigener Punkt je Reihe
    # (Spalte C Dreieck, Spalte E Text), damit der Abstand zwischen beiden fest ist
    ws.write_number(r + 2, 2, y2(oben + 19))
    ws.write_number(r + 2, 4, y2(oben + 19 - 21))
    # Text der Vergleichsmarke steht auf Höhe des Untertitels links: käme er ihm näher als bis `frei_ab` (px ab linkem
    # Diagrammrand), rückt nur der Text so weit nach rechts, das Dreieck bleibt am Wert (seit 06.12.2026, Arial ist breiter
    # als Calibri). Der Vergleichswert hängt nicht am Filter, daher reicht eine feste Verschiebung
    vgl_wert = rc.wert(name) if kst else b.oe["k"][feld]
    vgl_txt = f"{q}: {_runden(vgl_wert * 100)}%"
    rand_px = (breite - balken_px * (1 + 2 * rest)) / 2
    links = rand_px + (vgl_wert + rest) / (1 + 2 * rest) * balken_px * (1 + 2 * rest) - textbreite(vgl_txt, 9) / 2
    schub = round(max(0.0, frei_ab - links) / balken_px, 4)
    ws.write_formula(r + 2, 12, f"=B{r + 3}+{schub}", None, vgl_wert + schub)
    ws.write_formula(r + 2, 3, f'="{q}: "&TEXT(B{r + 3},"0%")', None, "")
    farbe = MID if kst else ORANGE
    # Balkenwerte in der oberen Kategorie (Zeile r + 1), untere Kategorie (Zeile r) leer
    ws.write_formula(r + 1, 7, f"=B{r + 1}", None, wert)
    ws.write_formula(r + 1, 8, f"=B{r + 2}", None, 1 - wert)
    bar = wb.add_chart({"type": "bar", "subtype": "stacked"})
    kat = ["Rechnung", r, 0, r + 1, 0]
    bar.add_series({"categories": kat, "values": ["Rechnung", r, 7, r + 1, 7], "fill": {"color": NAVY}, "gap": round(luecke * 100)})
    bar.add_series({"categories": kat, "values": ["Rechnung", r, 8, r + 1, 8], "fill": {"color": TILE}})
    bar.set_x_axis({"min": -rest, "max": 1 + rest, "major_unit": 1, "label_position": "none",
                    "major_gridlines": {"visible": False}, "major_tick_mark": "none", "line": {"none": True}})
    bar.set_y_axis({"visible": False})
    sc = wb.add_chart({"type": "scatter", "subtype": "straight"})
    sc.add_series({"categories": ["Rechnung", r + 2, 12, r + 2, 12], "values": ["Rechnung", r + 2, 4, r + 2, 4], "marker": {"type": "none"},
                   "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                   "data_labels": {"custom": [{"value": f"=Rechnung!$D${r + 3}"}], "position": "above", "font": {"name": "Arial", "color": farbe, "size": 9, "bold": False}}})
    sc.add_series({"categories": ["Rechnung", r + 2, 1, r + 2, 1], "values": ["Rechnung", r + 2, 2, r + 2, 2], "marker": {"type": "none"},
                   "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                   "data_labels": {"custom": [{"value": "▼"}], "position": "above", "font": {"color": farbe, "size": 14}}})
    # Beschriftungen: "0" links und "100" rechts neben dem Balken (unten bündig), Min/Max darunter.
    # Je Beschriftung eine Zeile ab r in den Spalten J (x), K (y), L (Text)
    if kst:
        def kst_txt(art):
            ref = rc.kst_stat(feld, art)
            return f'="{"Min" if art == "min" else "Max"} KST: "&IF({ref}="","-",TEXT({ref},"0%"))'
        texte = [(-versatz, oben + dick + 13 + tiefer, "right", kst_txt("min")), (1 + versatz, oben + dick + 13 + tiefer, "left", kst_txt("max"))]
    else:
        st = b.ctx["stat"][feld]
        pf = lambda x: f"{_runden(x * 100)}%"
        # 16 px Zeilenabstand: bei 12 px überlagern sich Min und Drittel unter Windows
        u1, u2 = oben + dick + 12 + tiefer, oben + dick + 28 + tiefer
        texte = [(-versatz, u1, "right", f"Min: {pf(st['min'])}"), (-versatz, u2, "right", f"1. Drittel: {pf(st['d1'])}"),
                 (1 + versatz, u1, "left", f"Max: {pf(st['max'])}"), (1 + versatz, u2, "left", f"3. Drittel: {pf(st['d3'])}")]
    texte = [(0, oben + dick - 6, "left", "0"), (1, oben + dick - 6, "right", "100")] + texte
    for i, (x, px, lage, text) in enumerate(texte):
        ws.write_number(r + i, 9, x)
        ws.write_number(r + i, 10, y2(px))
        if text.startswith("="):
            ws.write_formula(r + i, 11, text, None, "")
        else:
            ws.write_string(r + i, 11, text)
        sc.add_series({"categories": ["Rechnung", r + i, 9, r + i, 9], "values": ["Rechnung", r + i, 10, r + i, 10], "marker": {"type": "none"},
                       "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                       "data_labels": {"custom": [{"value": f"=Rechnung!$L${r + i + 1}"}], "position": lage,
                                       "font": {"name": "Arial", "color": "#333333", "size": 7 if text in ("0", "100") else 8}}})
    # Wert im Balken (rechts bündig am Balkenende) als eigener Punkt: liegt eine gestrichelte Min/Max-Linie im Text, rückt der
    # Text links vor die Linie (Werte im Dashboard KST ändern sich mit dem Filter, daher als Formel). Spalte F: Zeile r Zwischen-
    # schritt (Max-Linie), Zeile r + 1 x des Punkts, Zeile r + 2 Text; Spalte G Zeile r + 1 y. Excel setzt "left" rund 7 px links
    # vom Punkt, der Text endet also 4 px vor dem Balkenende bzw. 7 px vor der Linienmitte (Linie knapp 2 px breit)
    u = 1 / balken_px
    w_txt, rand_e, luft, abst = (40 if gross else 35) * u, 4 * u, 7 * u, 7 * u
    v, mn, mx = f"B{r + 1}", f"IFERROR(B{r + 4},-9)", f"IFERROR(B{r + 6},-9)"
    stoesst = lambda lin, x: f"AND({lin}>={x}-{w_txt:.5f}-{luft:.5f},{lin}<={x}+{luft:.5f})"
    ws.write_formula(r, 5, f"=IF({stoesst(mx, f'({v}-{rand_e:.5f})')},{mx}-{luft:.5f},{v}-{rand_e:.5f})", None, 0)
    ws.write_formula(r + 1, 5, f"=IF({stoesst(mn, f'F{r + 1}')},{mn}-{luft:.5f},F{r + 1})+{abst:.5f}", None, 0)
    ws.write_formula(r + 2, 5, f'=IFERROR(TEXT({v},"0%"),"")', None, "")  # unter der Mindestanzahl (#NV) leer
    ws.write_number(r + 1, 6, y2(oben + dick / 2))
    sc.add_series({"categories": ["Rechnung", r + 1, 5, r + 1, 5], "values": ["Rechnung", r + 1, 6, r + 1, 6], "marker": {"type": "none"},
                   "line": {"none": True}, "y2_axis": True, "x2_axis": True,
                   "data_labels": {"custom": [{"value": f"=Rechnung!$F${r + 3}"}], "position": "left",
                                   "font": {"name": "Arial", "color": "white", "size": 15 if gross else 13, "bold": True}}})
    ueber = dick * 0.075  # Linien ragen wie bisher knapp (rund 3 px) über und unter den Balken
    for off in (3, 5):  # Streuung: gepunktete Linien bei Min und Max, über die Höhe des Balkens
        for i, px in enumerate((oben + dick + ueber, oben - ueber)):
            ws.write_number(r + off + i, 2, y2(px))
        sc.add_series({"categories": ["Rechnung", r + off, 1, r + off + 1, 1], "values": ["Rechnung", r + off, 2, r + off + 1, 2], "marker": {"type": "none"},
                       "line": {"color": "#8C8C8C", "dash_type": "square_dot", "width": 1.75}, "y2_axis": True, "x2_axis": True})
    sc.set_x2_axis({"min": -rest, "max": 1 + rest, "visible": False})
    sc.set_y2_axis({"min": 0, "max": 1, "visible": False})
    bar.combine(sc)
    bar.set_legend({"none": True})
    hoehe = round(y0 + hoehe_plot + 2)
    rand = (breite - balken_px * (1 + 2 * rest)) / 2 / breite
    bar.set_plotarea({"layout": {"x": rand, "width": 1 - 2 * rand, "y": y0 / hoehe, "height": hoehe_plot / hoehe}, "fill": {"none": True}})
    bar.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    bar.set_size({"width": breite, "height": hoehe})
    # Lage der Beschriftungen für die Abstandsprüfung (ändert am Diagramm nichts): x in Achseneinheiten, y in px ab Oberkante
    # Lage von Wert und Linien liest die Prüfung aus dem durchgerechneten Rechenblatt (Zellen in Spalte F bzw. B)
    bar.qc = {"x0": rand * breite, "x1": (1 - rand) * breite, "xmin": -rest, "xmax": 1 + rest,
              "linien": [(("rechnung", z, 1), oben - ueber, oben + dick + ueber) for z in (r + 3, r + 5)], "texte": [
        (("rechnung", r + 1, 5), oben + dick / 2, "left", ("rechnung", r + 2, 5), 15 if gross else 13, True),
        (vgl_wert + schub, oben - 2, "above", vgl_txt, 9, False)] + [
        (x, px, lage, ("Min KST: 100%" if "Min" in text else "Max KST: 100%") if text.startswith("=") else text,
         7 if text in ("0", "100") else 8, False) for x, px, lage, text in texte]}
    return bar


def _tacho(b, p, nps_feld):
    rc = b.rc
    ref_n = rc.ref(f"{nps_feld}_nps", p)
    zeile0, spalte0 = rc.tacho_zellen(ref_n, rc.wert(f"{nps_feld}_nps"))
    dc = b.wb.add_chart({"type": "doughnut"})
    weiss = {"color": "#FFFFFF", "width": 1.5}  # weiße Trennlinie bei 0 und am Ende des Werts (wie im bisherigen Bericht)
    dc.add_series({"values": ["Rechnung", zeile0, spalte0, zeile0 + 4, spalte0],
                   "points": [{"fill": {"color": NAVY}, "border": weiss}, {"fill": {"color": TILE}, "border": weiss},
                              {"fill": {"color": NAVY}, "border": weiss}, {"fill": {"color": TILE}, "border": weiss},
                              {"fill": {"none": True}, "border": {"none": True}}]})
    dc.set_rotation(270)
    dc.set_hole_size(62)
    dc.set_legend({"none": True})
    dc.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    dc.set_plotarea({"layout": {"x": 0.0, "y": 0.0, "width": 1.0, "height": 1.0}, "fill": {"none": True}})
    dc.set_size({"width": TACHO_B, "height": TACHO_H})
    return dc


TITEL_PT = 24  # Titelzeile der Karten (32 px); über 21 pt, damit der Filter rechts sie nicht als Kachelzeile nimmt.
               # Ganze Punkt: Excel für Mac rundet Zeilenhöhen auf ganze Punkt ab (21,75 wird 21)
KST_UNTEN_PT = 6    # Dashboard KST: letzte Zeile der unteren Karten (8 px statt 23 px)
KST_BAND1_PT = 2    # Dashboard KST: Zeile k + 6 im oberen Band (3 px statt 23 px)
ICON_DY = 13   # Symbol oben rechts: Abstand zur Kartenkante wie rechts (Excel für Mac setzt es 1 bis 3 px höher)


def _kpi(b, ws, p, k, c0, c1, titel, sub, feld, icon=None, nps_feld=None, nps_titel=None, gross=False):
    F, rc = b.F, b.rc
    kst = p == "K"
    q = kt.BANK_KURZ if kst else kt.GRUPPE_KURZ
    weiss = dict(bg_color="white")
    breite = X[c1 + 1] - X[c0]
    hoehe = 13 if nps_feld else 8 if gross else 7
    flaeche(ws, k, c0, k + hoehe - 1, c1, F(**weiss))
    # Dashboard KST: unter dem Balken nur Min/Max (keine Drittel-Zeile), daher letzte Zeile der unteren Karten flacher
    # (KST_UNTEN_PT statt 17 pt), damit unten so viel Rand bleibt wie an den Seiten
    unten_px = (round(KST_UNTEN_PT / 0.75) if kst else 23) if hoehe == 7 else 20
    _runde_karte(ws, X[c0], X[c1 + 1], k, k + hoehe - 1, "#FFFFFF", NAVY,
                 bottom_row_px=unten_px)  # letzte Zeile 17 pt (KST flacher) bzw. Standard 15 pt
    # Rand oben wie links/rechts/unten (rund 12 px, seit 05.12.2026): Titelzeile TITEL_PT (32 px) hoch, Titel unten
    # in der Zeile; die Zeile darunter um denselben Betrag flacher, damit alles darunter (Balken, Tacho, Rangtabelle der
    # Nachbarkarte in denselben Zeilen) genau an seinem Platz bleibt
    ws.write(k, c0, titel, F(**weiss, font_size=14 if gross else 11, bold=True, font_color=TEXT, valign="bottom", indent=2))
    # Untertitel über zwei Zeilen mittig: sitzt näher am Balken (Vergleichswert darüber liegt tiefer, rechts beim Wert);
    # über die ganze Kartenbreite, sonst schneidet Excel unter Windows "Top Box Ø der Einzelfragen" ab
    ws.merge_range(k + 1, c0, k + 2, c1, sub,
                   F(**weiss, font_size=13 if gross else 10, font_color="#333333", valign="vcenter", indent=2))
    if icon:  # Größe wie im bisherigen Bericht
        breite_icon = ICON_BREITE.get(icon, 30)
        bild(ws, k, X[c1 + 1] - 10, icon, breite_icon, dy=ICON_DY, rechts=True, max_hoehe=24)  # Abstand zur Vergleichsmarke
    # Vorher hatte die Titelzeile keine feste Höhe: Excel machte sie im oberen Band (GESAMTSCORE 14 pt) 18 pt hoch, im
    # unteren 15 pt. Diagramm an der Titelzeile verankert, um diese alte Höhe tiefer = genau dort, wo es vorher stand
    alt_pt = 18 if gross else 15
    frei_ab = 3 + 2 * 9 + textbreite(sub, 13 if gross else 10) + 6 - CARD_PAD  # Ende Untertitel (Zellrand, Einzug 2) + 6 px
    diagramm(ws, k, X[c0] + CARD_PAD, _kpi_diagramm(b, p, feld, breite - CARD_PAD * 2, gross, tiefer=8 if nps_feld else 0,
                                                    frei_ab=frei_ab),
             dy=round(alt_pt / 0.75))
    mitte = c0 + (c1 - c0 + 1) // 2
    # Zeilen unter Titel bis Ende des Balkens gleich hoch (zusammen wie vorher 5 x 15 pt + 26 pt): keine einzelne hohe Zeile,
    # die rechts in der Filterleiste eine Kachel zu hoch machen würde
    # Titelzeile + Zeile darunter zusammen wie vorher (alte Titelzeile + 17 pt); beim oberen Band setzt der letzte Aufruf
    # (GESAMTSCORE, gross) die Höhen
    ws.set_row(k, TITEL_PT)
    ws.set_row(k + 1, alt_pt + 17 - TITEL_PT)
    for i in range(2, 7):
        ws.set_row(k + i, 17)
    if kst and hoehe == 7:
        ws.set_row(k + 6, KST_UNTEN_PT)
    if kst and gross:
        # oberes Band im Dashboard KST: Zeile unter dem Balken flacher, damit GESAMTSCORE unten so viel Rand hat wie an den
        # Seiten; Bank und Beratung (gleiche Zeilen) werden dadurch etwas kürzer, ihr Inhalt rückt mit (Abstand Min/Max zum
        # NPS-Titel bleibt über 4 px, dort fehlt im KST die Drittel-Zeile)
        ws.set_row(k + 6, KST_BAND1_PT)
    # Min und Max unter dem Balken stehen im Diagramm (_kpi_diagramm); hier nur noch die Formate für den Tacho
    klein = F(**weiss, font_size=7, font_color="#333333", text_wrap=True, valign="top", indent=2)
    klein_r = F(**weiss, font_size=7, font_color="#333333", text_wrap=True, valign="top", align="right", indent=2)
    s = b.ctx["stat"]
    if kst:
        def txt(f, art, nps=False):
            ref = rc.kst_stat(f, art)
            fmt = "0" if nps else "0%"
            return f'="{"Min" if art == "min" else "Max"} KST: "&IF({ref}="","-",TEXT({ref},"{fmt}"))'
    if not nps_feld:
        return
    zentriert(ws, k + 7, c0, c1, nps_titel, F(**weiss, font_size=10, font_color="#333333", align="center_across", valign="vcenter"))
    x_tacho = X[c0] + (breite - TACHO_B) // 2
    diagramm(ws, k + 8, x_tacho, _tacho(b, p, nps_feld), dy=TACHO_DY)
    # Zahlen am Halbkreis als Textfelder, damit sie unabhängig von den Spalten genau sitzen (wie im bisherigen Bericht):
    # Wert unten im Halbkreis auf der Grundlinie, Vergleichswert darunter, -100 und 100 links und rechts neben den Enden
    mx, grund, radius = x_tacho + TACHO_B / 2, TACHO_DY + TACHO_H / 2, TACHO_RING / 2
    key = {"BankWeiterempfehlung": "NPS_Bank", "BeratungWeiterempfehlung": "NPS_Beratung"}[nps_feld]
    ref_n = rc.ref(f"{nps_feld}_nps", p)
    hz = rc.reserviere(2)
    ws_r = rc.ws
    ws_r.write(hz, 0, f"{p} {nps_feld} Tacho")
    ws_r.write_formula(hz, 1, f'=IFERROR(TEXT({ref_n},"0"),"")', None, str(_runden(rc.wert(f"{nps_feld}_nps"))))
    if kst:
        ws_r.write_formula(hz + 1, 1, f'="{kt.BANK_KURZ}: "&TEXT({rc.ref(nps_feld + "_nps", "D")},"0")', None, "")
    else:
        ws_r.write_string(hz + 1, 1, f"{kt.GRUPPE_KURZ}: {_runden(b.oe['k'][key]['nps'])}")
    _textfeld(ws, k + 8, mx, grund - 12, 70, 30, f"=Rechnung!$B${hz + 1}", 16, NAVY, fett=True)
    _textfeld(ws, k + 8, mx, grund + 9, 90, 24, f"=Rechnung!$B${hz + 2}", 10, MID if kst else ORANGE)
    _textfeld(ws, k + 8, mx, grund - radius - 14, 30, 20, "0", 8, "#404040")  # über dem Bogen, genau über der Trennlinie bei 0
    _textfeld(ws, k + 8, mx - radius - 26, grund - 5, 44, 20, "-100", 7, "#555555")  # mit Abstand zum Bogen (berührte ihn unter Windows)
    _textfeld(ws, k + 8, mx + radius + 22, grund - 5, 44, 20, "100", 7, "#555555")
    if kst:
        for (zc0, zc1, art, fm) in ((c0, c0 + 1, "min", klein), (c0 + 6, c1, "max", klein_r)):
            ws.merge_range(k + 11, zc0, k + 12, zc1, "", fm)
            ws.write_formula(k + 11, zc0, txt(nps_feld, art, True), fm, "")
    else:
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
    # Weißer Rand um die grauen Kacheln überall 8 px (wie die Lücken zwischen den Kacheln): oben und unten über die Zeilen
    ws.set_row(S0 + 1, 6)
    ws.set_row(S0 + 11, 6)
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
    ws.write(S0, 1, "STRUKTUR DER BEFRAGTEN", F(bg_color="white", font_size=15, bold=True, font_color=TEXT, valign="vcenter", indent=1, top=1, top_color=ORANGE,
                                                 left=1, left_color=ORANGE))
    T0 = S0 + 2
    # Kachel 9 Zeilen: Überschrift 26 px, 7 Inhaltszeilen je ZH_S px, unten 14 px. Seit 05.12.2026 Inhaltszeilen 25 statt
    # 20 px (Kachel 215 statt 180 px, Wunsch Dennis): Ring und Diagramme größer. Höhere Zeilen statt zusätzlicher Zeilen,
    # damit alles darunter auf denselben Zeilen bleibt; der Filter rechts im Dashboard KST nutzt Zeilen bis 21 pt mit
    ZH_S = 25
    ws.set_row(T0, 19.5)
    for rr in range(T0 + 1, T0 + 8):
        ws.set_row(rr, ZH_S * 0.75)
    ws.set_row(T0 + 8, 10.5)
    plus = 7 * (ZH_S - 20)  # Zuwachs der Inhaltsfläche gegenüber früher (Diagrammhöhen wachsen mit)
    kachel = F(bg_color=TILE)
    kopf = F(bg_color=TILE, bold=True, font_size=12, font_color=TEXT, align="center_across", valign="bottom")
    kachel_spalten = [(1, 8), (10, 17), (19, 24), (26, 31)]
    # links und rechts liegt die äußere Kachel in der Randspalte der Karte: dort deckt ein weißer Streifen (Bild) die
    # äußeren 8 px ab, die Kachel beginnt bzw. endet entsprechend weiter innen (x0/x1 je Kachel)
    rand = 8
    kx = {c0: (X[c0] + (rand if c0 == 1 else 0), X[c1 + 1] - (rand if c1 == 31 else 0)) for c0, c1 in kachel_spalten}
    for c0, c1 in kachel_spalten:
        flaeche(ws, T0, c0, T0 + 8, c1, kachel)
        _runde_karte(ws, *kx[c0], T0, T0 + 8, TILE, "#FFFFFF", bottom_row_px=14,
                     corners=("TL", "BL") if c1 == 31 else ("TL", "TR", "BL", "BR"))
    hoehe_k = 26 + 7 * ZH_S + 14
    # links frei gesetzt, 1 px Abstand zum orangen Rand der Karte
    streifen = BytesIO()
    Image.new("RGB", (rand - 1, hoehe_k), "white").save(streifen, format="PNG", dpi=(96, 96))
    c, dx = _spalte_bei(X[1] + 1)
    ws.insert_image(T0, c, "rand_links.png", {"image_data": streifen, "x_offset": dx, "y_offset": 0, "object_position": 2})
    # rechts wie die rechten Kartenecken als Band über die ganze letzte Spalte (frei gesetzt endet es in Excel für Mac zu
    # früh, dann bleibt ein grauer Strich); weiß bis 1 px vor dem Spaltenende (dort der orange Rand), Rest durchsichtig.
    # Die rechten runden Ecken der Kachel sitzen im selben Band, sonst landen sie ebenfalls zu früh
    breite = X[32] - X[31]
    band = Image.new("RGBA", (breite + 1, hoehe_k), (0, 0, 0, 0))
    band.paste(Image.new("RGBA", (rand - 1, hoehe_k), (255, 255, 255, 255)), (breite - rand, 0))
    for ecke, y in (("TR", 0), ("BR", hoehe_k - CARD_RADIUS)):
        with Image.open(BytesIO(_card_corner(TILE, "#FFFFFF", ecke))) as bild_e:
            band.paste(bild_e.convert("RGBA"), (breite - rand - CARD_RADIUS, y))
    streifen = BytesIO()
    band.save(streifen, format="PNG", dpi=(96, 96))
    ws.insert_image(T0, 31, "rand_rechts.png", {"image_data": streifen, "x_offset": 0, "y_offset": 0, "object_position": 1})
    n_ref = rc.ref("n", p)
    # Kachel 1: Anzahl und Verlauf
    zentriert(ws, T0, 1, 8, f'={n_ref}&" Befragte"', kopf, formel=True, cached=f"{rc.wert('n')} Befragte")
    bild(ws, T0, kx[1][0] + 8, "gruppe.png", ICON_BREITE["gruppe.png"], dy=6)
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
    ch.set_x_axis({"num_font": {"name": "Arial", "size": 6, "rotation": 0}, "line": {"color": "#999999"}, "major_tick_mark": "none",
                   "name": "Zeitpunkt SiCo-Kontakt", "name_font": {"name": "Arial", "size": 7, "bold": False}})
    ch.set_y_axis({"num_font": {"name": "Arial", "size": 7}, "min": 0, "major_unit": _schritt_befragte(b.rows),
                   "major_gridlines": {"visible": True, "line": {"color": "#BBBBBB", "width": 0.5}},
                   "name": "Anzahl Befragte", "name_font": {"name": "Arial", "size": 7, "bold": False}, "line": {"none": True}})
    ch.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
    ch.set_plotarea({"fill": {"none": True}})
    ch.set_size({"width": kx[1][1] - kx[1][0] - CARD_PAD * 2, "height": 150 + plus})
    diagramm(ws, T0 + 1, kx[1][0] + CARD_PAD, ch, dy=8)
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
    ring, frei_oben = 150, 22  # Fläche unter der Überschrift: 7 x 25 px + 14 px = 189 px, Ring etwas unter der Mitte (wie Überschrift und Balken)
    dn.set_size({"width": ring, "height": ring})
    dn.qc = {"flaechen": [(0, 0, ring, ring, "Geschlechter-Ring")]}  # für die Abstandsprüfung, ändert nichts
    xm = X[10] + (X[18] - X[10]) // 2
    diagramm(ws, T0 + 1, xm - ring // 2, dn, dy=frei_oben)
    bild(ws, T0 + 1, xm - 1, "frau.png", hoehe=ring // 3, mitte=frei_oben + ring // 2, rechts=True)
    bild(ws, T0 + 1, xm + 1, "mann.png", hoehe=ring // 3, mitte=frei_oben + ring // 2)
    # Prozente nah am Ring (rund 12 px Abstand): links rechtsbündig in den Spalten vor dem Ring, rechts linksbündig dahinter;
    # Einzug (9 px je Stufe) nach Ringgröße
    einzug_l = max(0, round((X[13] - (xm - ring // 2 - 12)) / 9))
    einzug_r = max(0, round(((xm + ring // 2 + 12) - X[15]) / 9))
    # Frauen-Anteil leicht rötlich-violett wie im bisherigen PDF (seit 05.12.2026, Wunsch Dennis; vorher grau #7F8797)
    for gname, c0, c1, farbe, seite, einzug in (("Weiblich", 10, 12, PURPLE, "right", einzug_l),
                                                ("Männlich", 15, 17, "#4A78B5", "left", einzug_r)):
        fm = F(bg_color=TILE, font_size=18, font_color=farbe, align=seite, indent=einzug, valign="vcenter", num_format="0%")
        ws.merge_range(T0 + 4, c0, T0 + 5, c1, "", fm)  # Mitte der Zeilen (100 px) etwa Mitte des Rings (97 px)
        if gname in gl:
            ws.write_formula(T0 + 4, c0, f"=IFERROR({rc.ref(f'ges_{gname}', p)},\"\")", fm, rc.wert(f"ges_{gname}"))
    # Kacheln 3 und 4: Balken
    for titel, (c0, c1), namen, praefix, icon in (("Altersgruppen", kachel_spalten[2], b.stats["alter"], "alt", "familie.png"),
                                                  ("Kundentyp", kachel_spalten[3], b.stats["typen"], "typ", "flipchart.png")):
        zentriert(ws, T0, c0, c1, titel, kopf)
        breite_icon = ICON_BREITE.get(icon, 26)
        bild(ws, T0, kx[c0][1] - breite_icon - 8, icon, breite_icon, dy=6, ersatz="gruppe.png")
        a0, a1 = rc.zeile[f"{praefix}_{namen[0]}"], rc.zeile[f"{praefix}_{namen[-1]}"]
        bc = wb.add_chart({"type": "bar"})
        bc.add_series({"categories": ["Rechnung", a0, 4, a1, 4], "values": ["Rechnung", a0, spalte, a1, spalte], "fill": {"color": NAVY}, "gap": 60,
                       "data_labels": {"value": True, "num_format": "0%;-0%;;" if p == "K" else "0%", "position": "outside_end",
                                       "font": {"name": "Arial", "size": 8}}})  # KST: unter der Mindestanzahl leer statt "0%"
        bc.set_legend({"none": True})
        bc.set_y_axis({"reverse": True, "num_font": {"name": "Arial", "size": 9 if praefix == "alt" else 8}, "line": {"none": True}, "major_tick_mark": "none"})
        bc.set_x_axis({"visible": False, "min": 0, "max": 1, "major_gridlines": {"visible": False}})
        bc.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
        # Altersgruppen: Beschriftung, Balken und Prozente zusammen mittig in der Kachel
        # Kundentyp: links Platz für "Vermögender Privatkunde" (wurde unter Windows mit "..." gekürzt)
        lage = {"x": 0.43, "width": 0.47} if praefix == "alt" else {"x": 0.55, "width": 0.33}
        bc.set_plotarea({"layout": {**lage, "y": 0.08, "height": 0.84}, "fill": {"none": True}})
        bc.set_size({"width": kx[c0][1] - kx[c0][0] - CARD_PAD * 2, "height": 150 + plus})
        bc.qc = {"kategorien": ("Rechnung", a0, a1, 4), "pt": 9 if praefix == "alt" else 8, "x_anteil": lage["x"]}
        diagramm(ws, T0 + 1, X[c0] + CARD_PAD, bc, dy=8)


# ---- Ranking / Top 3 -----------------------------------------------------------------------------
def _ranking(b, ws, p, r):
    F, rc, cfg = b.F, b.rc, b.cfg
    weiss = dict(bg_color="white")
    flaeche(ws, r, 19, r + 11, 31, F(**weiss))
    if p == "K":
        _runde_karte(ws, X[19], X[32], r, r + 11, "#FFFFFF", NAVY,
                     bottom_row_px=round(KST_UNTEN_PT / 0.75))  # letzte Zeile = letzte Zeile der unteren Karten (KST flacher)
        # Überschrift fett und mittig über der (mittigen) Rangtabelle (Wunsch 05.12.2026)
        ws.merge_range(r, 19, r + 1, 31, f"TOP 3 RANKING IN {kt.BANK_KURZ} - GESAMTSCORE",
                       F(**weiss, font_size=14, bold=True, font_color="#404040", align="center", valign="vcenter"))
        # Tabelle über die Breite und Höhe der Karte: Kopf dunkel wie bisher, je Platz zwei Zeilen, große Schrift
        kopf_tab = F(bg_color=NAVY, font_color="white", font_size=14, align="center", valign="vcenter")
        ws.merge_range(r + 3, 21, r + 4, 23, "Rang", kopf_tab)
        ws.merge_range(r + 3, 24, r + 4, 29, "Kostenstelle", kopf_tab)
        for i in range(3):
            rr = r + 5 + i * 2
            linie = dict(bottom=1, bottom_color="#D9D9D9") if i < 2 else {}
            ws.merge_range(rr, 21, rr + 1, 23, f"{i + 1}.", F(**weiss, **linie, bold=True, font_size=18, align="center", valign="vcenter"))
            fm = F(**weiss, **linie, font_size=18, align="center", valign="vcenter")
            ws.merge_range(rr, 24, rr + 1, 29, "", fm)
            ws.write_formula(rr, 24, f'=IFERROR(INDEX({rc.kst_namen},MATCH(LARGE({rc.kst_rang},{i + 1}),{rc.kst_rang},0)),"")', fm, "")
        return
    rg = b.ctx["ranking"]
    _runde_karte(ws, X[19], X[32], r, r + 11, "#FFFFFF", NAVY, bottom_row_px=23)
    # Inhalt senkrecht mittig in der Karte wie im bisherigen Bericht (Wunsch 05.12.2026; vorher alles oben, unten leer):
    # Titel in Zeilen r+2/r+3 (Mitte rund 1/4 der Kartenhöhe), Platz-Zeilen r+5/r+6 (Mitte) und r+7/r+8 (rund 2/3)
    ws.merge_range(r + 2, 19, r + 3, 31, f"RANKING IN {kt.GRUPPE_KURZ} - GESAMTSCORE", F(**weiss, font_size=14, bold=True, font_color="#404040", valign="vcenter", indent=2))  # fett seit 05.12.2026
    # Karte wie im bisherigen Bericht bei rund zwei Dritteln der Kartenbreite, rechts über dem Titel, Siegertreppchen rechts darunter
    karte = X[32] - X[19]  # Lage anteilig an der Kartenbreite (wie zuerst bei 356 bzw. 452 von 536 px)
    bild(ws, r, X[19] + round(karte * 0.664), "karte.png", 82, dy=18)
    zeilen = [(rg["rang"], f"Platz von {rg['von']} ausgewerteten Banken", f"Δ {rg['delta']:.1f} PP".replace(".", ",")),
              (rg["cluster_rang"], f"Platz von {rg['cluster_von']} gleichen Cluster-Banken", f"Δ {rg['cluster_delta']:.1f} PP".replace(".", ","))]
    # Siegertreppchen wie im bisherigen Bericht genau über der Spalte Δ: rechts bündig mit dem Δ-Text (rechtsbündig mit
    # Einzug 1, rund 8 bis 9 px vom rechten Rand der Spalte 31), Unterkante wie bisher knapp über der ersten Δ-Zeile.
    # Rechte Kante statt Mitte, weil die Textbreite je nach Excel und Schrift schwankt, die rechte Kante nicht
    groesse = 38
    bild(ws, r + 3, X[32] - 9, "podest.png", groesse, dy=44 - groesse, rechts=True)
    for i, (nr, rest, delta) in enumerate(zeilen):
        rr = r + 5 + i * 2
        ws.merge_range(rr, 19, rr + 1, 19, f"{nr}.", F(**weiss, bold=True, font_size=18, align="right", valign="vcenter"))
        ws.merge_range(rr, 20, rr + 1, 28, rest, F(**weiss, font_size=13, valign="vcenter", indent=1))
        ws.merge_range(rr, 29, rr + 1, 31, delta, F(**weiss, font_size=12, align="right", valign="vcenter", indent=1))


# ---- Hinweis Mindestanzahl ----------------------------------------------------------------------
def _hinweis_mindestanzahl(b, ws, r_oben, r_unten):
    """Großer Hinweis mitten auf dem Dashboard KST, solange die Auswahl im Filter weniger als Mind Befragte hat (wie im
    bisherigen Bericht). Das Feld selbst (dunkelblau, runde Ecken, leicht schräg, Ausrufezeichen links) legt das Makro
    HinweisAktualisieren in vba.py an und entfernt es wieder; ein Diagramm ließe sich weder drehen noch runden.
    Hier stehen nur der Text im Rechenblatt (leer, sobald n >= Mind; Name HinweisText) und die Fläche des Dashboards,
    über der das Feld mittig liegt (Name HinweisFlaeche, ohne Kopf und ohne Filterleiste). Die Grafiken sind unter
    Mind leer, weil Spalte C im Rechenblatt dann #NV liefert (excel_bericht.py)."""
    rc = b.rc
    z = rc.reserviere(1)
    n_ref = rc.ref("n", "K")
    rc.ws.write(z, 0, "Hinweis Mindestanzahl (Dashboard KST)")
    rc.ws.write_formula(z, 2, f'=IF({n_ref}<Mind,"Zu wenig Befragungen!"&CHAR(10)&"Es müssen mindestens "&Mind&'
                              f'" Befragungen vorhanden sein.","")', None, "")
    b.wb.define_name("HinweisText", f"=Rechnung!$C${z + 1}")
    b.wb.define_name("HinweisFlaeche", f"='{ws.get_name()}'!${xl_col_to_name(1)}${r_oben + 1}:"
                                       f"${xl_col_to_name(LETZTE - 1)}${r_unten + 1}")


# ---- Eckdaten ------------------------------------------------------------------------------------
def _eckdaten(b, ws, p, r):
    F, rc = b.F, b.rc
    kst = p == "K"
    _navy_zeilen(b, ws, r, r + 5)
    # Trennstrich über der Detailseite wie im bisherigen Bericht (Wunsch 05.12.2026): Unterkante der letzten Eckdaten-Zeile,
    # hellblau über die ganze Breite; Zeile 12 statt 6 pt für Abstand nach oben, Abstand nach unten über die Titelzeile
    # der Detailseite (DETAIL_TITEL_PT)
    ws.set_row(r + 5, 12)
    flaeche(ws, r + 5, 0, r + 5, LETZTE, F(bg_color=NAVY, bottom=2, bottom_color=MID))
    # Überschrift fett 11 pt, die drei Zeilen darunter normal 10 pt. Abstand Überschrift - Zeilen und Zeilen - Fußzeile
    # (GESCHLECHT ...) über höhere Zeilen mit Text unten bündig (28 statt 20 px), keine zusätzlichen Zeilen
    weiss = dict(bg_color=NAVY, font_color="white", font_size=11, bold=True, valign="vcenter")
    ws.write(r, 1, "Eckdaten zur Studie:" if kst else f"Eckdaten zur Studie / {kt.GRUPPE_KURZ} Vergleichsdaten:", F(**weiss))
    weiss = dict(bg_color=NAVY, font_color="white", font_size=10, valign="vcenter")
    ws.set_row(r + 1, 21)
    erste = F(**{**weiss, "valign": "bottom"})
    n_ref = rc.ref("n", p)
    datum = lambda ref: f'TEXT(DAY({ref}),"00")&"."&TEXT(MONTH({ref}),"00")&"."&YEAR({ref})'
    if kst:
        # Länge hängt vom Banknamen ab: Schrift so groß wie möglich, ohne an die Legende rechts zu stoßen (bis zu 5 Ziffern bei n)
        rest = f" Kund:innen der {b.bank} nach einem persönlichen Beratungsgespräch"
        platz = X[19] - X[1] - 16
        groesse = next((g for g in (10, 9.5, 9, 8.5, 8, 7.5) if textbreite("n=99999" + rest, g) <= platz), 7)
        ws.write_formula(r + 1, 1, f'="n="&{n_ref}&"{rest}"', F(**{**weiss, "valign": "bottom", "font_size": groesse}), f"n={rc.wert('n')}{rest}")
        dmin, dmax = rc.ref("datum_min", p), rc.ref("datum_max", p)
        ws.write_formula(r + 2, 1, f'=IF({n_ref}=0,"","Befragungszeitraum: "&{datum(dmin)}&" - "&{datum(dmax)})', F(**weiss), "")
        ws.write_formula(r + 3, 1, f'="Dauer des Interviews: Ø "&ROUND({rc.ref("loi", p)},0)&" Sekunden | Online-Befragung"', F(**weiss), "")
    else:
        rows = b.oe["rows"]
        loi = [x["LoI"] for x in rows if x["LoI"] is not None and 0 <= x["LoI"] <= 600]
        d0, d1 = min(x["Befragungsdatum"] for x in rows), max(x["Befragungsdatum"] for x in rows)
        ws.write(r + 1, 1, f"n={_deutsch(len(rows))} {kt.KUNDEN_GRUPPE} nach einem persönlichen Beratungsgespräch", erste)
        ws.write(r + 2, 1, f"Befragungszeitraum: {d0:%d.%m.%Y} - {d1:%d.%m.%Y}", F(**weiss))
        ws.write(r + 3, 1, f"Dauer des Interviews: Ø {_runden(sum(loi) / len(loi)) if loi else 0} Sekunden | Online-Befragung", F(**weiss))
    sel_fmt = F(bg_color=NAVY, font_color="#C9D6E2", font_size=8, valign="bottom")
    if kst:  # Fußzeile wie im bisherigen Bericht: "GESCHLECHT Männlich, Weiblich  |  ALTER ...  |  KUNDENTYP ..."
        ws.set_row(r + 4, 21)
        ws.write_formula(r + 4, 1, f"={rc.wf.fuss_text}", sel_fmt, rc.wf.fuss_cached())
    else:  # Bankbericht ohne Fußzeile: Zeile flach, damit über und unter dem Trennstrich gleich viel Abstand bleibt
        ws.set_row(r + 4, 6)
    # Legende im Kasten über drei Zeilen (r+1 bis r+3), beide Zeilen in einer Zelle senkrecht mittig. Dreieck und Streuung
    # als kleine Bilder links im Einzug, gezeichnet wie im Diagramm (Dreieck) bzw. wie die gestrichelten Min/Max-Linien
    # (zwei senkrechte gestrichelte Striche, wie im bisherigen Bericht; Wunsch 05.12.2026: "¦¦" als Schriftzeichen sah
    # anders aus als die Linien). Schrift so klein, dass die zweite Zeile nicht umbricht (sonst stimmt die Lage der Bilder nicht)
    rb = kt.BANK_KURZ if kst else kt.GRUPPE_LANG
    streu = "auswertbaren KST" if kst else f"auswertbaren BLZ in der {kt.GRUPPE_VERBUND}"
    zeile2 = f"... Streuung: niedrigster/höchster Wert einer {streu}"
    platz = X[32] - X[19] - LEGENDE_EINZUG_PX - 12
    groesse = next((g for g in (11, 10.5, 10, 9.5, 9) if textbreite_fett(zeile2, g) <= platz), 8.5)
    box = F(bg_color=NAVY, font_color="white", font_size=groesse, bold=True, border=1, border_color="white", text_wrap=True,
            valign="vcenter", indent=LEGENDE_EINZUG)
    ws.merge_range(r + 1, 19, r + 3, 31, f"... Ø Wert {rb}\n{zeile2}", box)
    hoehe = (21 + 15 + 15) / 0.75   # Zeilen r+1 bis r+3 in px
    zeile = round(groesse * 96 / 72 * 1.25)  # Zeilenabstand von Arial fett in Excel, rund 18 px bei 11 pt
    _legende_zeichen(ws, r + 1, X[19] + 12, "dreieck", MID if kst else ORANGE, mitte=hoehe / 2 - zeile / 2)
    _legende_zeichen(ws, r + 1, X[19] + 12, "streuung", "#D9D9D9", mitte=hoehe / 2 + zeile / 2)


LEGENDE_EINZUG = 4       # Einzug der Legendentexte (Platz für die Zeichen links), rund 9 px je Stufe
LEGENDE_EINZUG_PX = 36


def _legende_zeichen(ws, r, x, art, farbe, mitte):
    """Kleines Bild für die Legende, waagrecht mittig um x+8, senkrecht mittig um `mitte` px ab Zeile r. Vierfach
    gezeichnet und verkleinert (glatte Kanten). "dreieck": wie die Vergleichsmarke im Balken; "streuung": zwei senkrechte
    gestrichelte Striche wie die Min/Max-Linien (Strich 3 px, Lücke 2 px, 2 px breit, 6 px Abstand)."""
    S = 4
    w, h = (16, 13) if art == "dreieck" else (12, 17)
    im = Image.new("RGBA", (w * S, h * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    if art == "dreieck":
        d.polygon([(0, 0), (w * S, 0), (w * S / 2, h * S)], fill=farbe)
    else:
        for lx in (1, 9):
            y = 0
            while y < h:
                d.rectangle([lx * S, y * S, (lx + 2) * S - 1, min(h, y + 3) * S - 1], fill=farbe)
                y += 5
    im = im.resize((w, h), Image.LANCZOS)
    stream = BytesIO()
    im.save(stream, format="PNG", dpi=(96, 96))
    c, dx = _spalte_bei(round(x + 8 - w / 2))
    ws.insert_image(r, c, f"legende_{art}.png", {"image_data": stream, "x_offset": dx, "y_offset": max(0, round(mitte - h / 2)),
                                                "object_position": 2})


# ---- Details -------------------------------------------------------------------------------------
def _details(b, ws, p, r):
    F, rc, wb = b.F, b.rc, b.wb
    kst = p == "K"
    oek = b.oe["k"]
    ZH = 18  # Zeilenhöhe in pt (24 px)
    ZP = 24
    breite_chart = X[LETZTE] - X[14] - 6
    _kopf(b, ws, p, r, "AUSWERTUNG KOSTENSTELLEN IM DETAIL*" if kst else "BANKERGEBNISSE IM DETAIL*", None, kst_formel=kst, logo=False)
    ws.set_row(r, DETAIL_TITEL_PT)  # Abstand zwischen Trennstrich und Titel
    r += 3
    rot = wb.add_format({"font_color": "#9C1C1C", "bold": True})

    def block(r, band, kat, zeilen, farben, nps=False, kopf_links=None):
        n = len(zeilen)
        ws.set_row(r, 22)
        flaeche(ws, r, 1, r, 31, F(bg_color=CYAN))
        ws.write(r, 1, band, F(bg_color=CYAN, bold=True, font_size=11, font_color=TEXT, valign="vcenter", indent=1))
        # weißer Rand doppelt so breit wie vorher: unter dem letzten Balken eine weiße Zeile (12 px), rechts 28 statt 14 px
        flaeche(ws, r + 1, 1, r + 2 + n, 31, F(bg_color="white"))
        _runde_karte(ws, X[1], X[32], r, r, CYAN, NAVY, corners=("TL", "TR"))
        _runde_karte(ws, X[1], X[32], r + 1, r + 2 + n, "#FFFFFF", NAVY,
                     bottom_row_px=12, corners=("BL", "BR"))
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
            if z.get("linie"):
                # Trennstrich über die ganze Karte, auch unter den Balken (seit 06.12.2026, Wunsch Dennis): oberer Rand der
                # Zellen hinter dem Diagramm; Diagramm und Zeichenfläche sind durchsichtig, der Strich liegt in der Lücke
                # zwischen zwei Balken (Zeilengrenze = Kategoriegrenze)
                for c in range(c_bis + 1, 32):
                    ws.write_blank(rr, c, None, F(bg_color="white", top=1, top_color=NAVY))
            if nps:
                nref = rc.ref(z["vgl"] + "_nps", p)
                ws.write_formula(rr, 13, f'=IFERROR({nref},"")', F(bg_color="white", font_size=12, align="center", valign="vcenter", num_format="0"), rc.wert(z["vgl"] + "_nps"))
                # Weiterempfehlung rot, wenn der NPS mehr als Abw*100 Punkte unter dem Vergleichswert liegt (seit 05.12.2026,
                # Wunsch Dennis; vorher galt die Regel nur für die Top-Box-Items). Vergleich wie dort: Bank gegen Raiffeisen OÖ,
                # KST-Auswahl gegen die ganze RB (Spalte D). Nur die Beschriftung wird rot, die NPS-Zahl daneben bleibt
                # schwarz (Wunsch Dennis 05.12.2026)
                vgl = rc.ref(z["vgl"] + "_nps", "D") if kst else repr(float(oek[NPS_SCHLUESSEL[z["vgl"]]]["nps"]))
                ws.write_formula(rr, HELFER, f"=IFERROR(IF({nref}<{vgl}-Abw*100,1,0),0)", None, 0)
                ws.conditional_format(rr, c_von, rr, c_bis, {"type": "formula", "criteria": f"=${xl_col_to_name(HELFER)}{rr + 1}=1", "format": rot})
            elif not gross:
                tbn = _tb(z["vgl"])
                vgl = f"{rc.ref(tbn, 'D')}" if kst else repr(float(oek[z["vgl"]]))
                ws.write_formula(rr, HELFER, f"=IFERROR(IF({rc.ref(tbn, p)}<{vgl}-Abw,1,0),0)", None, 0)
                ws.conditional_format(rr, c_von, rr, c_bis, {"type": "formula", "criteria": f"=${xl_col_to_name(HELFER)}{rr + 1}=1", "format": rot})
        for g in {z["gruppe"]: z for z in zeilen if z.get("gruppe")}:
            idx = [i for i, z in enumerate(zeilen) if z.get("gruppe") == g]
            ws.merge_range(r + 2 + idx[0], 1, r + 2 + idx[-1], 1, "im Gespräch" if g == "im" else "der Berater /\ndie Beraterin",  # wie im bisherigen Bericht und im PDF
                           F(bg_color="white", italic=True, font_size=9, rotation=90, align="center", valign="vcenter", text_wrap=True,
                             top=1, top_color=NAVY))
        ch = wb.add_chart({"type": "bar", "subtype": "stacked"})
        for j, k in enumerate(kat):
            ch.add_series({"name": k, "categories": ["Rechnung", d0, 0, d0 + n - 1, 0], "values": ["Rechnung", d0, 1 + j, d0 + n - 1, 1 + j],
                           "fill": {"color": farben[j]}, "gap": 40,  # Lücke etwas größer (vorher 25), Trennstrich sichtbar
                           "data_labels": {"value": True, "num_format": '[<0.5]"";0', "font": {"name": "Arial", "size": 9, "color": "white"}}})
        ch.set_y_axis({"reverse": True, "visible": False})
        ch.set_x_axis({"min": 0, "max": 100, "visible": False, "major_gridlines": {"visible": False}})
        anteil = 1 / (n + 1)
        ch.set_legend({"position": "top", "font": {"name": "Arial", "size": 8}, "layout": {"x": 0.0, "y": 0.0, "width": 1.0, "height": anteil}})
        ch.set_plotarea({"layout": {"x": 0.0, "y": anteil, "width": 1.0, "height": 1 - anteil}, "fill": {"none": True}})
        ch.set_chartarea({"fill": {"none": True}, "border": {"none": True}})
        ch.set_size({"width": breite_chart - CARD_PAD * 2 - 14, "height": ZP * (n + 1)})
        diagramm(ws, r + 1, X[14] + CARD_PAD, ch)
        ws.set_row(r + 2 + n, 9)
        ws.set_row(r + 3 + n, 6)
        return r + 4 + n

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
                   f"Abweichung vom Ø Wert {bez} >-{b.cfg.abweichung_pp} %-Pkte (NPS: >-{b.cfg.abweichung_pp} Punkte)",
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
    # keine fixierten Kopfzeilen (wie im bisherigen Bericht; seit 06.12.2026 auf Wunsch Dennis, vorher Zeilen 1 bis 3)
    if kst:
        _hinweis_mindestanzahl(b, ws, S0, D0 - 1)
    if kst:  # Häkchen-Leiste rechts neben dem Druckbereich (erst jetzt, weil sie die Zeilenhöhen des Dashboards braucht)
        b.rc.wf.filterleiste(ws, F, LETZTE + 1, R0 + 3, b.rc.ref("n", "K"), "Mind")
