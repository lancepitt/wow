"""PDF-Bericht im Layout der bisherigen Vorlage (QC_Beratung_final.xlsm, Druck "Dashboard OÖ"), zwei Seiten A4 quer.

Seite 1 Ergebnisdashboard: Struktur der Befragten, Bank/Beratung mit NPS-Tacho, Gesamtscore mit Trend und Gruppen,
Servicequalität, Beratungsqualität, Eckdaten und Legende.
Seite 2 Ergebnisse im Detail: gestapelte Balken je Frage mit Top-Box-Min/Max der auswertbaren BLZ.

Aufruf: schreibe_pdf(ctx, cfg, ziel) mit einem Kontext aus kennzahlen.berichtskontexte (für die RBG OÖ der Kontext `oe`).
Braucht nur matplotlib, numpy und Pillow; Excel wird nicht benötigt.
"""
import logging

import matplotlib
from collections import Counter, defaultdict
from pathlib import Path

from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from matplotlib.patches import FancyBboxPatch, Polygon, Rectangle
from PIL import Image

from . import kennzahlen as kz
from . import kundentexte as kt
from . import steuerung

logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)

# Farben wie im Excel-Dashboard
NAVY, MID, GREY, DARK, BEIGE = "#21527A", "#5B9BD5", "#A5A5A5", "#404A57", "#D9B99B"
PURPLE, TEXT, CYAN = "#8E6B8A", "#0B2A45", "#D5F1F5"
PANEL, TILE, CARD, REST = "#EEF2F5", "#D9DEE3", "#F4F6F8", "#D9D9D9"
ROT, GRUEN = "#C0392B", "#3A9E3A"
STAPEL = [NAVY, MID, GREY, DARK, BEIGE]
NPSF = [NAVY, GREY, DARK, BEIGE]
KAT_ZF = ["sehr zufrieden", "eher zufrieden", "weniger zufrieden", "gar nicht zufrieden", "k.A."]
KAT_ZU = ["trifft voll und ganz zu", "trifft eher zu", "trifft weniger zu", "trifft gar nicht zu", "k.A."]
KAT_NPS = ["Promotoren (9 bis 10)", "Passive (7 bis 8)", "Detraktoren (0 bis 6)", "k.A."]
MONAT_KURZ = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
BILDER = Path(__file__).with_name("bilder")
SCHRIFT = ["Arial", "Liberation Sans", "DejaVu Sans"]

# Seite in Rasterpunkten: A4 quer, 1 Punkt = 0,2045 mm
W, H = 1452, 1027
PT = H / (210 / 25.4 * 72)  # Rasterpunkte je Schriftpunkt
RAHMEN = (55, 90, 1398, 898)  # x0, y0, x1, y1 des blauen Rahmens (Seite 2 endet nach dem Inhalt)


def _pz(x):
    """Prozent ganzzahlig (kaufmännisch) aus Anteil."""
    return kz.runden(x * 100)


def _deutsch(n):
    return f"{n:,}".replace(",", ".")


class Seite:
    """Eine PDF-Seite mit Koordinaten in Rasterpunkten, Ursprung oben links."""

    def __init__(self):
        self.fig = Figure(figsize=(297 / 25.4, 210 / 25.4))
        self.ax = self.fig.add_axes([0, 0, 1, 1])
        self.ax.set_xlim(0, W)
        self.ax.set_ylim(H, 0)
        self.ax.axis("off")

    def rect(self, x0, y0, x1, y1, farbe, rand=None, lw=0.6, radius=0, z=1):
        if radius:
            p = FancyBboxPatch((x0, y0), x1 - x0, y1 - y0, boxstyle=f"round,pad=0,rounding_size={radius}",
                               fc=farbe, ec=rand or "none", lw=lw if rand else 0, zorder=z)
        else:
            p = Rectangle((x0, y0), x1 - x0, y1 - y0, fc=farbe, ec=rand or "none", lw=lw if rand else 0, zorder=z)
        self.ax.add_patch(p)

    def text(self, x, y, s, size=7, farbe="black", ha="left", va="center", fett=False, kursiv=False, z=5, rot=0):
        if va == "ziffern":  # Ziffern optisch mittig um y: Grundlinie eine halbe Ziffernhöhe (Arial 0,716 em) unter y
            y, va = y + 0.716 * size * PT / 2, "baseline"
        self.ax.text(x, y, s, fontsize=size, color=farbe, ha=ha, va=va, fontweight="bold" if fett else "normal",
                     fontstyle="italic" if kursiv else "normal", zorder=z, rotation=rot, family=SCHRIFT)

    def breite(self, s, size=7, fett=False):
        """Breite eines Texts in Rasterpunkten (für Legenden mit gleichen Abständen)."""
        t = self.ax.text(0, 0, s, fontsize=size, fontweight="bold" if fett else "normal", family=SCHRIFT)
        if not hasattr(self, "_messer"):
            from matplotlib.backends.backend_agg import RendererAgg
            self._messer = RendererAgg(self.fig.bbox.width, self.fig.bbox.height, self.fig.dpi)
        bb = t.get_window_extent(renderer=self._messer)
        t.remove()
        return bb.width * W / self.fig.bbox.width

    def poly(self, punkte, farbe, z=3, rand=None, lw=0.5):
        self.ax.add_patch(Polygon(punkte, closed=True, fc=farbe, ec=rand or "none", lw=lw if rand else 0, zorder=z))

    def verlauf(self, punkte, farben, z=3, rand=None, lw=0.5):
        """Fläche mit senkrechtem Farbverlauf (oben farben[0], unten farben[1]) wie die Verläufe im Excel-Ring."""
        import numpy as np
        from matplotlib.colors import LinearSegmentedColormap
        form = Polygon(punkte, closed=True, fc="none", ec="none")
        self.ax.add_patch(form)
        xs, ys = [q[0] for q in punkte], [q[1] for q in punkte]
        bild = self.ax.imshow(np.linspace(0, 1, 256).reshape(-1, 1), cmap=LinearSegmentedColormap.from_list("v", farben),
                              extent=(min(xs), max(xs), max(ys), min(ys)), zorder=z, interpolation="bicubic")
        bild.set_clip_path(form)
        if rand:
            self.ax.add_patch(Polygon(punkte, closed=True, fc="none", ec=rand, lw=lw, zorder=z + 0.1))
        self.ax.set_xlim(0, W)
        self.ax.set_ylim(H, 0)
        self.ax.set_aspect("auto")

    def linie(self, xs, ys, farbe, lw=1.0, z=3, marker=None, ms=2):
        self.ax.plot(xs, ys, color=farbe, lw=lw, zorder=z, marker=marker, markersize=ms, solid_capstyle="round")

    def dreieck(self, x, y, farbe, groesse=9):
        """Nach unten zeigendes Dreieck, Spitze bei (x, y)."""
        self.poly([(x - groesse * 0.6, y - groesse), (x + groesse * 0.6, y - groesse), (x, y)], farbe, z=6)

    def bild_hoch(self, name, x, ym, hoehe, rechts=False):
        """Bild mit fester Höhe, senkrecht mittig um ym; x ist die linke (bzw. bei rechts=True die rechte) Kante."""
        pfad = BILDER / name
        if not pfad.exists():
            return
        with Image.open(pfad) as im:
            breite = hoehe * im.size[0] / im.size[1]
        self.bild(name, x - breite if rechts else x, ym - hoehe / 2, breite)

    def bild(self, name, x, y, breite):
        pfad = BILDER / name
        if not pfad.exists():
            return
        im = Image.open(pfad).convert("RGBA")
        hoehe = breite * im.size[1] / im.size[0]
        self.ax.imshow(im, extent=(x, x + breite, y + hoehe, y), zorder=6, interpolation="antialiased")
        self.ax.set_xlim(0, W)
        self.ax.set_ylim(H, 0)
        self.ax.set_aspect("auto")


# ---- Seite 1 -------------------------------------------------------------------------------------
KOPF_HOEHE = 118  # blauer Kopf über dem ersten Kasten (Seite 1 bis y=208)


def _kopf(s, titel, untertitel, dritte=None, logo=True, unten=None):
    """Kopf wie im Excel-Dashboard: Titel mit Abstand zum oberen Rand, Untertitel, dritte Zeile; Logo senkrecht mittig im
    Kopf (seit 05.12.2026; vorher klebte der Titel am oberen Rand und das Logo saß nicht mittig)."""
    x0, y0, x1, y1 = RAHMEN
    if unten is not False:
        s.rect(x0, y0, x1, unten or y1, NAVY, z=0)
    s.text(x0 + 16, y0 + 31, titel, 20, "white")
    s.text(x0 + 17, y0 + 58, untertitel, 11.5, "white")
    if dritte:
        s.text(x0 + 16, y0 + 85, dritte, 15, "white")
    if logo:
        s.bild_hoch("logo.png", x1 - 22, y0 + KOPF_HOEHE / 2, 52, rechts=True)


def _fuss(s, links, seite, y=None):
    y = (y or RAHMEN[3]) + 30
    s.text(RAHMEN[0], y, links, 6, "#808080")
    s.text(RAHMEN[2], y, seite, 6, "#808080", ha="right")


def _monate(rows):
    je = defaultdict(list)
    for r in rows:
        je[(r["Jahr"], r["Kontaktdatum"].month)].append(r)
    return [(jm, je[jm]) for jm in sorted(je)]


def _struktur(s, ctx):
    rows = ctx["rows"]
    x0, x1 = RAHMEN[0] + 7, RAHMEN[2] - 7
    y0, y1 = 208, 410
    s.rect(x0, y0, x1, y1, PANEL, radius=6)
    s.text(x0 + 14, y0 + 17, "STRUKTUR DER BEFRAGTEN", 11, TEXT, fett=True)
    breite = (x1 - x0 - 16 - 3 * 7) / 4
    kacheln = [(x0 + 8 + i * (breite + 7), y0 + 33, x0 + 8 + i * (breite + 7) + breite, y1 - 7) for i in range(4)]
    for k in kacheln:
        s.rect(*k, TILE, radius=6)

    # Kachel 1: Befragte je Kontaktmonat
    kx0, ky0, kx1, ky1 = kacheln[0]
    s.bild_hoch("gruppe.png", kx0 + 12, ky0 + KACHEL_TITEL, 16)
    s.text((kx0 + kx1) / 2, ky0 + KACHEL_TITEL, f"{_deutsch(len(rows))} Befragte", 9, NAVY, ha="center", fett=True)
    monate = _monate(rows)
    werte = [len(rs) for _, rs in monate]
    px0, px1, py0, py1 = kx0 + 46, kx1 - 16, ky0 + 40, ky1 - 44
    hoch = max(werte) if werte else 1
    schritt = _achsenschritt(hoch)
    top = schritt * (int(hoch / schritt) + 1)
    for t in range(0, int(top) + 1, int(schritt)):
        yy = py1 - (py1 - py0) * t / top
        if t:
            s.linie([px0, px1], [yy, yy], "#BBBBBB", lw=0.35, z=2)
        s.text(px0 - 5, yy, _deutsch(t), 4.8, "#404040", ha="right")
    s.text(kx0 + 14, (py0 + py1) / 2, "Anzahl Befragte", 4.8, "#404040", ha="center", rot=90)
    s.linie([px0, px1], [py1, py1], "#999999", lw=0.5, z=3)
    if werte:
        xs = [px0 + (px1 - px0) * (i + 0.5) / len(werte) for i in range(len(werte))]
        ys = [py1 - (py1 - py0) * v / top for v in werte]
        s.linie(xs, ys, NAVY, lw=1.8, z=4)
        jahre = defaultdict(list)
        for x, ((j, m), _) in zip(xs, monate):
            s.text(x, py1 + 8, MONAT_KURZ[m - 1], 4.2, "#404040", ha="center")
            jahre[j].append(x)
        # Jahresgruppen wie die zweistufige Achse im Excel: senkrechte Striche an den Grenzen der Jahre
        halb = (px1 - px0) / len(werte) / 2
        for j, xx in jahre.items():
            s.text(sum(xx) / len(xx), py1 + 19, str(j), 4.4, "#404040", ha="center")
            for gx in (xx[0] - halb, xx[-1] + halb):
                s.linie([gx, gx], [py1, py1 + 24], "#999999", lw=0.4, z=3)
    s.text((px0 + px1) / 2, ky1 - 10, "Zeitpunkt SiCo-Kontakt", 5, "#404040", ha="center")

    # Kachel 2: Geschlecht
    kx0, ky0, kx1, ky1 = kacheln[1]
    s.text((kx0 + kx1) / 2, ky0 + KACHEL_TITEL, "Geschlechtsverteilung", 9, "black", ha="center", fett=True)
    ges = Counter(r["Geschlecht"] for r in rows if r["Geschlecht"])
    summe = sum(ges.values()) or 1
    w_ant, m_ant = ges.get("Weiblich", 0) / summe, ges.get("Männlich", 0) / summe
    ra = 57
    cx, cy = (kx0 + kx1) / 2, (ky0 + KACHEL_TITEL + 10 + ky1) / 2
    # Wie im Dashboard: Frauen-Anteil links (Ring ab oben gegen den Uhrzeigersinn), Männer-Anteil rechts. Seit 05.12.2026
    # wie der Excel-Ring: Verläufe rosé-violett und blau mit weißen Trennlinien, Loch 72 %, Ring über fast die ganze
    # Kachelhöhe, Paar größer im Loch, Prozente nicht fett in den Excel-Farben
    _ring(s, cx, cy, ra, ra * 0.72, [(m_ant, ["#9DC3E6", "#2E75B6"]), (max(0.0, 1 - w_ant - m_ant), GREY),
                                     (w_ant, ["#7E6B9E", "#C98BB0"])])
    hoehe = ra * 0.8
    s.bild_hoch("frau.png", cx - 1.5, cy, hoehe, rechts=True)
    s.bild_hoch("mann.png", cx + 1.5, cy, hoehe)
    # Frauen-Anteil leicht rötlich-violett wie im bisherigen PDF (seit 05.12.2026, Wunsch Dennis; im Excel-Dashboard ebenso)
    s.text(cx - ra - 14, cy, f"{_pz(w_ant)}%", 15, PURPLE, ha="right")
    s.text(cx + ra + 14, cy, f"{_pz(m_ant)}%", 15, "#4A78B5", ha="left")

    # Kacheln 3 und 4: Anteile je Gruppe
    for kachel, titel, feld, namen, icon in ((kacheln[2], "Altersgruppen", "Altersgruppe", _alter(), "familie.png"),
                                             (kacheln[3], "Kundentyp", "KundenTyp", _typen(), "flipchart.png")):
        kx0, ky0, kx1, ky1 = kachel
        s.text((kx0 + kx1) / 2, ky0 + KACHEL_TITEL, titel, 9, "black", ha="center", fett=True)
        s.bild_hoch(icon, kx1 - 12, ky0 + KACHEL_TITEL, 20, rechts=True)
        anteile = Counter(r[feld] for r in rows)
        zeilen = [(n, anteile.get(n, 0) / len(rows)) for n in namen]
        # wie im Excel beide Kacheln in derselben kleinen Schrift; Balken beginnen nach der gemessenen längsten
        # Beschriftung (seit 05.12.2026; vorher Altersgruppen 7 pt, Kundentyp 5,2 pt, Balkenanfang fest)
        g = 5.6
        lx = kx0 + 18 + max(s.breite(n, g) for n, _ in zeilen) + 7
        voll = kx1 - lx - 34
        oben, unten = ky0 + KACHEL_TITEL + 16, ky1 - 10
        dz = (unten - oben) / len(zeilen)
        hb = min(dz * 0.55, 15)
        if feld == "Altersgruppe":  # Altersgruppen-Balken rund 50 % dicker (seit 06.12.2026, Wunsch Dennis)
            hb = min(dz * 0.7, 22.5)
        # Beschriftung und Prozent optisch mittig zum Balken (va="ziffern": nach Großbuchstaben-/Ziffernhöhe)
        for i, (n, a) in enumerate(zeilen):
            yy = oben + dz * (i + 0.5)
            s.text(lx - 7, yy, n, g, "black", ha="right", va="ziffern")
            s.rect(lx, yy - hb / 2, lx + max(voll * a, 1.5), yy + hb / 2, NAVY, z=3)
            s.text(lx + max(voll * a, 1.5) + 5, yy, f"{_pz(a)}%", g, "black", va="ziffern")


KACHEL_TITEL = 20  # Mitte der Kacheltitel unter dem oberen Kachelrand


def _achsenschritt(hoch):
    for schritt in (1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000, 2000, 5000):
        if hoch / schritt <= 5:
            return schritt
    return 10000


def _ring(s, cx, cy, ra, ri, teile):
    import math
    winkel = 90.0
    for anteil, farbe in teile:
        if anteil <= 0:
            continue
        w1 = winkel - anteil * 360
        n = max(4, int(anteil * 120))
        aussen = [(cx + ra * math.cos(math.radians(winkel + (w1 - winkel) * t / n)),
                   cy - ra * math.sin(math.radians(winkel + (w1 - winkel) * t / n))) for t in range(n + 1)]
        innen = [(cx + ri * math.cos(math.radians(w1 + (winkel - w1) * t / n)),
                  cy - ri * math.sin(math.radians(w1 + (winkel - w1) * t / n))) for t in range(n + 1)]
        if isinstance(farbe, list):
            s.verlauf(aussen + innen, farbe, rand="white", lw=0.9)
        else:
            s.poly(aussen + innen, farbe, rand="white", lw=0.9)
        winkel = w1


def _alter():
    return [g for _, g in sorted(steuerung.altersgruppen())]


def _typen():
    return sorted(steuerung.kundentypen())


def _stat(ctx, feld):
    st = ctx.get("stat")
    return st.get(feld) if st else None


def _balken(s, x0, x1, y0, y1, wert, st, wert_gross=11):
    """Top-Box-Balken 0..100 mit Wert, Min/Max-Dreiecken und Min/Drittel-Angaben darunter."""
    s.rect(x0, y0, x1, y1, REST, z=2)
    xv = x0 + (x1 - x0) * min(max(wert, 0), 1)
    s.rect(x0, y0, xv, y1, NAVY, z=3)
    # Wert nicht fett und optisch mittig im Balken; Min/Max-Dreiecke ragen leicht in den Balken wie die Vergleichsmarke
    # im Excel (seit 05.12.2026, Wunsch Dennis; vorher fett, durch die Unterlänge der Schrift zu hoch, Dreiecke darüber)
    s.text(xv - 8, (y0 + y1) / 2, f"{_pz(wert)}%", wert_gross, "white", ha="right", va="ziffern")
    s.text(x0 - 5, y1 - 4, "0", 4, "#404040", ha="right")
    s.text(x1 + 5, y1 - 4, "100", 4, "#404040", ha="left")
    if st:
        s.dreieck(x0 + (x1 - x0) * st["min"], y0 + 4, ROT, 10)
        s.dreieck(x0 + (x1 - x0) * st["max"], y0 + 4, GRUEN, 10)
        s.text(x0 + 3, y1 + 11, f"Min: {_pz(st['min'])}%", 4.4, "#404040")
        s.text(x0 + 3, y1 + 21, f"1. Drittel: {_pz(st['d1'])}%", 4.4, "#404040")
        s.text(x1 + 4, y1 + 11, f"Max: {_pz(st['max'])}%", 4.4, "#404040", ha="right")
        s.text(x1 + 4, y1 + 21, f"3. Drittel: {_pz(st['d3'])}%", 4.4, "#404040", ha="right")


def _tacho(s, cx, cy, wert, st, x_links, x_rechts):
    import math
    ra, ri = 46, 46 * 0.62  # Loch 62 % wie der Excel-Tacho

    def bogen(v0, v1, farbe):
        a0, a1 = 180 - (v0 + 100) * 0.9, 180 - (v1 + 100) * 0.9
        n = 40
        aussen = [(cx + ra * math.cos(math.radians(a0 + (a1 - a0) * t / n)), cy - ra * math.sin(math.radians(a0 + (a1 - a0) * t / n)))
                  for t in range(n + 1)]
        innen = [(cx + ri * math.cos(math.radians(a1 + (a0 - a1) * t / n)), cy - ri * math.sin(math.radians(a1 + (a0 - a1) * t / n)))
                 for t in range(n + 1)]
        s.poly(aussen + innen, farbe, rand="white", lw=1.1)

    # Teilstücke mit weißem Rand: so entsteht wie im Excel ein weißer Strich bei 0 und am Ende des Werts
    w = max(-100, min(100, wert))
    for v0, v1, farbe in (((-100, 0, NAVY), (0, w, NAVY), (w, 100, REST)) if w >= 0 else
                          ((-100, w, NAVY), (w, 0, REST), (0, 100, REST))):
        if v1 > v0:
            bogen(v0, v1, farbe)
    # Zahl auf der Grundlinie im Loch, mit Abstand zum inneren Bogen (vorher mittig, zu nah am Bogen)
    s.text(cx, cy - 1, str(kz.runden(wert)), 12.5, TEXT, ha="center", va="baseline", fett=True)
    s.text(cx - ra - 6, cy - 3, "-100", 4.2, "#404040", ha="right")
    s.text(cx + ra + 6, cy - 3, "100", 4.2, "#404040", ha="left")
    s.text(cx, cy - ra - 6, "0", 4.2, "#404040", ha="center")
    if st:
        s.text(x_links, cy + 2, f"Min: {kz.runden(st['min'])}", 4.4, "#404040")
        s.text(x_links, cy + 12, f"1. Drittel: {kz.runden(st['d1'])}", 4.4, "#404040")
        s.text(x_rechts, cy + 2, f"Max: {kz.runden(st['max'])}", 4.4, "#404040", ha="right")
        s.text(x_rechts, cy + 12, f"3. Drittel: {kz.runden(st['d3'])}", 4.4, "#404040", ha="right")


def _karte(s, x0, y0, x1, y1, titel, sub, icon=None, gross=False):
    """Karte wie im Excel-Dashboard: Titel fett, Untertitel darunter, Icon rechts auf Höhe des Titels."""
    s.rect(x0, y0, x1, y1, CARD, radius=6)
    s.text(x0 + 16, y0 + 18, titel, 9 if gross else 8, TEXT, fett=True)
    s.text(x0 + 16, y0 + (37 if gross else 35), sub, 7.5 if gross else 6.5, "#202020")
    if icon:
        s.bild_hoch(icon, x1 - 14, y0 + 19, 14 if icon == "sterne.png" else 22, rechts=True)


def _kpi(s, ctx, x0, y0, x1, y1, titel, sub, feld, icon, nps=None, nps_titel=""):
    _karte(s, x0, y0, x1, y1, titel, sub, icon)
    bx0, bx1 = x0 + 32, x1 - 32
    _balken(s, bx0, bx1, y0 + 58, y0 + 98, ctx["k"][feld], _stat(ctx, feld))
    if nps:
        s.text((x0 + x1) / 2, y0 + 142, nps_titel, 6.5, "#202020", ha="center")  # mittig über dem Tacho wie im Excel
        _tacho(s, (x0 + x1) / 2, y0 + 205, ctx["k"][nps]["nps"], _stat(ctx, nps), bx0 + 3, bx1 + 4)


def _gesamt(s, ctx, x0, y0, x1, y1):
    rows = ctx["rows"]
    _karte(s, x0, y0, x1, y1, "GESAMTSCORE", "Top Box Ø aller Kategorien", gross=True)
    bx0, bx1 = x0 + 32, x1 - 32
    _balken(s, bx0, bx1, y0 + 58, y0 + 102, ctx["k"]["GesamtZF"], _stat(ctx, "GesamtZF"), wert_gross=12)

    # Trend je Kontaktmonat
    s.text((x0 + x1) / 2, y0 + 140, "Gesamtscore - Trend", 7.5, "#202020", ha="center", fett=True)
    monate = _monate(rows)
    werte = [kz.kennzahlen(rs)["GesamtZF"] * 100 for _, rs in monate]
    px0, px1, py0, py1 = bx0 + 20, bx1, y0 + 172, y0 + 224
    lo = min([75.0] + [int(v // 10) * 10 - 5 for v in werte])
    hi = max([95.0] + [v + 3 for v in werte])
    for t in (lo, (lo + 95) / 2 if hi <= 95 else (lo + hi) / 2, 95 if hi <= 95 else hi):
        yy = py1 - (py1 - py0) * (t - lo) / (hi - lo)
        s.linie([px0, px1], [yy, yy], "#C8CED4", lw=0.3, z=2)
        s.text(px0 - 6, yy, f"{kz.runden(t)}%", 4.2, "#404040", ha="right")
    if werte:
        xs = [px0 + (px1 - px0) * (i + 0.5) / len(werte) for i in range(len(werte))]
        ys = [py1 - (py1 - py0) * (v - lo) / (hi - lo) for v in werte]
        s.linie(xs, ys, NAVY, lw=1.0, z=4, marker="o", ms=1.6)
        klein = 4.6 if len(werte) <= 18 else 3.6
        for x, y, v, ((j, m), _) in zip(xs, ys, werte, monate):
            s.text(x, py0 - 10, f"{kz.runden(v)}%", klein, "#202020", ha="center")
            s.text(x, py1 + 10, MONAT_KURZ[m - 1], 3.8, "#404040", ha="center")

    # Gesamtscore je Altersgruppe und Kundentyp
    # Prozentwert direkt hinter dem Balken wie in den Struktur-Kacheln (seit 05.12.2026; vorher stand er am Ende der
    # 100-%-Breite, weit weg vom Balken)
    # Zwei gleich breite Spalten, gleiche Schrift und Balkenhöhe; Balken ab der gemessenen längsten Beschriftung
    xm, gr = (x0 + x1) / 2, 5.2
    for titel, feld, namen, c0, c1 in (("Altersgruppen", "Altersgruppe", _alter(), x0 + 16, xm - 8),
                                       ("Kundentyp", "KundenTyp", _typen(), xm + 8, x1 - 16)):
        s.text((c0 + c1) / 2, y0 + 260, titel, 7, "#202020", ha="center", fett=True)
        zeilen = [(n, a, g) for n, a, g in kz.nach_gruppe(rows, feld, namen)]
        lx = c0 + max([s.breite(n, gr) for n in namen] or [0]) + 6
        breite = c1 - lx - 24
        oben, unten = y0 + 275, y1 - 8
        dz = (unten - oben) / max(len(zeilen), 1)  # beide Spalten über dieselbe Höhe wie im bisherigen Bericht
        hb = 19 if feld == "Altersgruppe" else 10  # Altersgruppen fast doppelt so dick (seit 06.12.2026, Wunsch Dennis)
        for i, (n, _, g) in enumerate(zeilen):
            yy = oben + dz * (i + 0.5)
            s.text(lx - 6, yy, n, gr, "#202020", ha="right", va="ziffern")
            s.rect(lx, yy - hb / 2, lx + breite * g, yy + hb / 2, NAVY, z=3)
            s.text(lx + breite * g + 5, yy, f"{_pz(g)}%", gr, "#202020", va="ziffern")


def _eckdaten(s, ctx, gruppe, links, rechts):
    rows = ctx["rows"]
    x0, y0 = RAHMEN[0] + 22, 822
    loi = [r["LoI"] for r in rows if r["LoI"] is not None and 0 <= r["LoI"] <= 600]
    d0, d1 = min(r["Befragungsdatum"] for r in rows), max(r["Befragungsdatum"] for r in rows)
    s.text(x0, y0, "Eckdaten zur Studie / Vergleichsdaten:", 8, "white", fett=True)
    s.text(x0, y0 + 24, f"n={_deutsch(len(rows))} {kt.KUNDEN_GRUPPE} nach einem persönlichen Beratungsgespräch", 7.5, "white")
    s.text(x0, y0 + 40, f"Befragungszeitraum: {d0:%d.%m.%Y} - {d1:%d.%m.%Y}", 7.5, "white")
    s.text(x0, y0 + 56, f"Dauer des Interviews: Ø {kz.runden(sum(loi) / len(loi)) if loi else 0} Sekunden | Online-Befragung", 7.5, "white")
    # Legende bündig mit der Gesamtscore-Karte darüber, Zeichen senkrecht mittig zur jeweiligen Zeile (seit 05.12.2026)
    bx0, by0, bx1, by1 = links, 820, rechts, 878
    s.rect(bx0, by0, bx1, by1, NAVY, rand="white", lw=0.9, z=2)
    m1, m2 = (by0 + by1) / 2 - 11, (by0 + by1) / 2 + 11
    s.dreieck(bx0 + 22, m1 + 5.5, ROT, 11)
    s.text(bx0 + 42, m1, f"... niedrigster Wert einer auswertbaren BLZ in der {gruppe}", 7, "white", fett=True)
    s.poly([(bx0 + 15.4, m2 + 5.5), (bx0 + 28.6, m2 + 5.5), (bx0 + 22, m2 - 5.5)], GRUEN, z=6)
    s.text(bx0 + 42, m2, f"... höchster Wert einer auswertbaren BLZ in der {gruppe}", 7, "white", fett=True)


def seite_dashboard(ctx, cfg):
    s = Seite()
    gruppe = cfg.gruppe
    wer = gruppe if ctx.get("modus") == "oe" else ctx["name"]
    _kopf(s, "BERATUNGSQUALITÄT", f"ERGEBNISSE {wer}", "Ergebnisdashboard")
    _struktur(s, ctx)
    x0, x1 = RAHMEN[0] + 7, RAHMEN[2] - 7
    sp = 6
    b = 378  # Breite Bank- und Beratungskarte
    ya, yb, yc = 418, 653, 810
    _kpi(s, ctx, x0, ya, x0 + b, yb - sp, "BANK", "Top Box Zufriedenheit", "BankZufriedenheit", "bank.png",
         nps="NPS_Bank", nps_titel="NPS Weiterempfehlung Bank nach Beratungsgespräch")
    _kpi(s, ctx, x0 + b + sp, ya, x0 + 2 * b + sp, yb - sp, "BERATUNG", "Top Box Zufriedenheit", "BeratungZufriedenheit",
         "handschlag.png", nps="NPS_Beratung", nps_titel="NPS Weiterempfehlung Beratung")
    _kpi(s, ctx, x0, yb, x0 + b, yc - 4, "SERVICEQUALITÄT", "Top Box Ø der Einzelfragen", "ServiceQ", "werkzeug.png")
    _kpi(s, ctx, x0 + b + sp, yb, x0 + 2 * b + sp, yc - 4, "BERATUNGSQUALITÄT", "Top Box Ø der Einzelfragen", "BeratungsQ",
         "sterne.png")
    _gesamt(s, ctx, x0 + 2 * b + 2 * sp, ya, x1, yc - 4)
    _eckdaten(s, ctx, gruppe, x0 + 2 * b + 2 * sp, x1)
    _fuss(s, f"Dashboard {kt.GRUPPE_KURZ}", "1 / 2")
    return s


# ---- Seite 2 -------------------------------------------------------------------------------------
def _zeilen_details(ctx):
    rows, k = ctx["rows"], ctx["k"]

    def tb(feld):
        return _stat(ctx, feld)

    zf = [dict(label=kt.LABELS[f], v=kz.verteilung(rows, f), st=tb(f)) for f in ("BankZufriedenheit", "BeratungZufriedenheit")]
    ber = [dict(label="GESAMTBEURTEILUNG", v=kz.gemittelte_verteilung(rows, kz.BERATUNG_ITEMS), st=tb("BeratungsQ"), gross=True)]
    for i, f in enumerate(kz.BERATUNG_ITEMS):
        ber.append(dict(label=kt.LABELS[f], v=kz.verteilung(rows, f), st=tb(f), gruppe="im" if i < 4 else "berater",
                        linie=i in (0, 4)))
    svc = [dict(label="GESAMTBEURTEILUNG", v=kz.gemittelte_verteilung(rows, kz.SERVICE_ITEMS), st=tb("ServiceQ"), gross=True)]
    for i, f in enumerate(kz.SERVICE_ITEMS):
        svc.append(dict(label=kt.LABELS[f], v=kz.verteilung(rows, f), st=tb(f), linie=i == 0))
    nps = []
    for name, feld, nfeld in (("Weiterempfehlung Bank", "BankWeiterempfehlung", "NPS_Bank"),
                              ("Weiterempfehlung Beratung", "BeratungWeiterempfehlung", "NPS_Beratung")):
        a = k[nfeld]
        nps.append(dict(label=name, v=[a["pro"], a["pas"], a["det"], max(0.0, a["ka"])], st=tb(nfeld), nps=a["nps"]))
    return zf, ber, svc, nps


def seite_details(ctx, cfg):
    s = Seite()
    x0, y0, x1, _ = RAHMEN
    _kopf(s, "BERATUNGSQUALITÄT", "ERGEBNISSE IM DETAIL*", logo=False, unten=False)
    zf, ber, svc, nps = _zeilen_details(ctx)
    bl0, bl1 = x0 + 20, x1 - 22        # Block
    lab = x0 + 498                     # rechter Rand der Beschriftung
    bar0, bar1 = x0 + 506, x0 + 1205   # Balken 0..100 %
    cmin, cmax = x0 + 1242, x0 + 1290  # Spalten Top Box Min./Max.
    R = 25

    def block(y, kopf, kat, farben, zeilen, links=None, nps_block=False):
        n = len(zeilen)
        KZ = 30  # Kopfzeile unter dem Band (vorher 22: "Top Box"/"NPS" klebte am hellblauen Band)
        hoehe = 26 + KZ + n * R + 8
        s.rect(bl0, y, bl1, y + hoehe, "white", radius=5, z=1)
        s.rect(bl0, y, bl1, y + 26, CYAN, radius=5, z=1)
        s.rect(bl0, y + 13, bl1, y + 26, CYAN, z=1)
        s.text(bl0 + 12, y + 13.5, kopf, 8.2, TEXT, fett=True)
        yl = y + 26 + KZ / 2 + 1
        if links:
            s.text(bl0 + 12, yl, links, 6.8, "#404040", kursiv=True)
        # Legende über dem Balken
        # gemessene Textbreiten: gleiche Lücken zwischen den Einträgen, rechtsbündig mit dem Balkenende
        breiten = [10 + s.breite(t, 5.6) for t in kat]
        luecke = 16
        xl = bar1 - sum(breiten) - luecke * (len(kat) - 1)
        for t, f, bw in zip(kat, farben, breiten):
            s.rect(xl, yl - 3.5, xl + 7, yl + 3.5, f, z=3)
            s.text(xl + 10, yl, t, 5.6, "#404040")
            xl += bw + luecke
        bez = "NPS" if nps_block else "Top Box"
        for cx, t in ((cmin, "Min."), (cmax, "Max.")):
            s.text(cx, yl - 6, bez, 5, "#404040", ha="center")
            s.text(cx, yl + 3, t, 5, "#404040", ha="center")
        if nps_block:
            s.text(lab - 6, yl, "NPS", 8, TEXT, ha="right", fett=True)
        ya = y + 26 + KZ
        gruppen = defaultdict(list)
        for i, z in enumerate(zeilen):
            yy = ya + i * R + R / 2
            if z.get("linie"):
                s.linie([bl0 + 30, bar0], [ya + i * R, ya + i * R], NAVY, lw=0.6, z=2)
                # rechts unter Top Box Min./Max. fortgeführt wie im bisherigen PDF, damit die Werte rechts den Gruppen
                # zuzuordnen sind (seit 06.12.2026, Wunsch Dennis)
                s.linie([bar1 + 12, bl1 - 8], [ya + i * R, ya + i * R], NAVY, lw=0.6, z=2)
            gross = z.get("gross")
            if nps_block:
                s.text(lab - 40, yy, z["label"], 7, "#202020", ha="right")
                s.text(lab - 6, yy, str(kz.runden(z["nps"])), 8, "#202020", ha="right")
            else:
                s.text(lab, yy, z["label"], 9 if gross else 6.8, TEXT if gross else "#202020", ha="right")
            hb = R * 0.72  # wie die Excel-Detailseite: Balken etwas flacher, mehr Luft zwischen den Zeilen
            xa = bar0
            for wert, farbe in zip(z["v"], farben):
                b = (bar1 - bar0) * max(wert, 0)
                if b <= 0:
                    continue
                s.rect(xa, yy - hb / 2, xa + b, yy + hb / 2, farbe, z=3)
                p = _pz(wert)
                if p >= 1:
                    groesse = 6.5 if b > 28 else 5
                    s.text(xa + b / 2, yy, str(p), groesse, "white", ha="center", va="ziffern")  # dünn, optisch mittig
                xa += b
            st = z["st"]
            if st:
                if nps_block:
                    lo, hi = kz.runden(st["min"]), kz.runden(st["max"])
                else:
                    lo, hi = f"{_pz(st['min'])}%", f"{_pz(st['max'])}%"
                s.text(cmin, yy, str(lo), 6, "#404040", ha="center")
                s.text(cmax, yy, str(hi), 6, "#404040", ha="center")
            if z.get("gruppe"):
                gruppen[z["gruppe"]].append(yy)
        for g, ys in gruppen.items():
            text = "im Gespräch" if g == "im" else "der Berater /\ndie Beraterin"
            s.text(bl0 + 22, (ys[0] + ys[-1]) / 2, text, 6, "#404040", ha="center", kursiv=True, rot=90)
        return y + hoehe + 9

    y = y0 + 76
    y = block(y, kt.BLOCK_ZUFRIEDENHEIT, KAT_ZF, STAPEL, zf)
    y = block(y, kt.BLOCK_BERATUNG, KAT_ZU, STAPEL, ber, links="Im Beratungsgespräch - / Der Berater / Die Beraterin -")
    y = block(y, kt.BLOCK_SERVICE, KAT_ZU, STAPEL, svc)
    y = block(y, kt.BLOCK_WEITEREMPFEHLUNG, KAT_NPS, NPSF, nps, nps_block=True)
    s.text(x0 + 30, y + 8, "* Ergebnisse in Prozent | Ergebnisse auf ganze Zahlen gerundet, daher Rundungsdifferenzen möglich",
           7, "white", fett=True)
    s.rect(x0, y0, x1, y + 26, NAVY, z=0)
    _fuss(s, f"Dashboard {kt.GRUPPE_KURZ}", "2 / 2", y + 26)
    return s


def schreibe_pdf(ctx, cfg, ziel: Path):
    """Schreibt den zweiseitigen PDF-Bericht und gibt den Pfad zurück."""
    ziel = Path(ziel)
    ziel.parent.mkdir(parents=True, exist_ok=True)
    teil = ziel.with_suffix(".part.pdf")
    with matplotlib.rc_context({"pdf.fonttype": 42}), PdfPages(teil, metadata={"Title": f"Beratungsqualität {cfg.gruppe} {cfg.monat}", "Creator": "QC-Pipeline"}) as pdf:
        for seite in (seite_dashboard(ctx, cfg), seite_details(ctx, cfg)):
            pdf.savefig(seite.fig)
    teil.replace(ziel)
    return ziel
