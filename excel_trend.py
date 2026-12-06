"""Reiter 'Trends' und 'Trends KST': Kennzahlen im Zeitverlauf.

'Trends' (Satz K) folgt der Filterleiste des Dashboard KST. 'Trends KST' (Satz T) hat eine eigene Filterleiste rechts
(Zeitraum und KST): angehakte KST werden zusammengezählt, kein Häkchen = ganze Bank. Beide rechnen gleich.

Regel: Jeder Datenpunkt braucht mindestens `Mind` Befragte (Mindestanzahl, Standard 15).
Die Stufe gilt für alle Grafiken gemeinsam und ist die feinste, bei der JEDER Punkt reicht:
Monat > 2 Monate > Quartal > Halbjahr > Jahr (Kalenderabschnitte: Jän-Feb, Q1, H1, Kalenderjahr).
Reicht auch das Jahr nicht, zeigt der Reiter "kann nicht angezeigt werden".

Betrachtet werden die Abschnitte zwischen dem ersten und dem letzten Kontaktmonat der aktuellen Auswahl
(Zeitraum-Filter eingeschlossen). Ein Monat ohne Befragte innerhalb dieser Spanne zählt als Punkt mit 0.

Alles per Formel (Excel 365) im versteckten Blatt 'Trend Rechnung' bzw. 'Trend KST Rechnung' aus dem Datenwürfel
(qc/excel_filter.py, Spalte F1 bzw. F3).
Die Grafiken lesen über benannte Bereiche mit BEREICH.VERSCHIEBEN (OFFSET) nur die belegten Punkte.
"""
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import kennzahlen as kz
from .excel_dashboard import LETZTE, MID, NAVY, ORANGE, SPALTEN, X, _kopf, _runde_karte, diagramm, flaeche

STUFEN = [(1, "Monat"), (2, "2 Monate"), (3, "Quartal"), (6, "Halbjahr"), (12, "Jahr")]
MONATE = ["Jän", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]

# (Schlüssel, Titel, Art) - Art "tb" = Top-Box-Anteil 0..1, "nps" = -100..100
GRAFIKEN = [
    ("GesamtZF", "Gesamtscore - Top Box Ø aller Kategorien", "tb"),
    ("BankZufriedenheit", "Bank - Top Box Zufriedenheit", "tb"),
    ("BeratungZufriedenheit", "Beratung - Top Box Zufriedenheit", "tb"),
    ("ServiceQ", "Servicequalität - Top Box Ø der Einzelfragen", "tb"),
    ("BeratungsQ", "Beratungsqualität - Top Box Ø der Einzelfragen", "tb"),
    ("NPS_Bank", "NPS Weiterempfehlung Bank", "nps"),
    ("NPS_Beratung", "NPS Weiterempfehlung Beratung", "nps"),
]
NPS_FELD = {"NPS_Bank": "BankWeiterempfehlung", "NPS_Beratung": "BeratungWeiterempfehlung"}


def abschnitt(ymz, k):
    """Kalenderabschnitt der Stufe k für den Monat JJJJMM: (Beginn JJJJMM, Ende JJJJMM, Beschriftung)."""
    j, m = divmod(ymz, 100)
    i = (m - 1) // k
    von, bis = i * k + 1, i * k + k
    if k == 1:
        txt = f"{MONATE[m - 1]} {j}"
    elif k == 2:
        txt = f"{MONATE[von - 1]}-{MONATE[bis - 1]} {j}"
    elif k == 3:
        txt = f"Q{i + 1} {j}"
    elif k == 6:
        txt = f"H{i + 1} {j}"
    else:
        txt = str(j)
    return j * 100 + von, j * 100 + bis, txt


def abschnitte(monate_ymz, k):
    """Alle Abschnitte der Stufe k über die Zeitachse (sortiert, ohne Doppelte)."""
    out = []
    for z in monate_ymz:
        a = abschnitt(z, k)
        if a not in out:
            out.append(a)
    return out


def trend_python(rows, monate_ymz, mind):
    """Referenz in Python (Startwerte und Prüfung): (Stufe k oder 0, [(Beschriftung, n, Kennzahlen)])."""
    if not rows:
        return 0, []
    zahl = lambda r: r["Kontaktdatum"].year * 100 + r["Kontaktdatum"].month
    erst, letzt = min(map(zahl, rows)), max(map(zahl, rows))
    for k, _ in STUFEN:
        punkte = []
        for von, bis, txt in abschnitte(monate_ymz, k):
            if bis < erst or von > letzt:
                continue
            rs = [r for r in rows if von <= zahl(r) <= bis]
            punkte.append((txt, len(rs), rs))
        if punkte and all(n >= mind for _, n, _ in punkte):
            return k, [(txt, n, _werte(rs)) for txt, n, rs in punkte]
    return 0, []


def _werte(rs):
    k = kz.kennzahlen(rs)
    out = {name: k[name] for name in ("GesamtZF", "BankZufriedenheit", "BeratungZufriedenheit", "ServiceQ", "BeratungsQ")}
    out["NPS_Bank"] = k["NPS_Bank"]["nps"]
    out["NPS_Beratung"] = k["NPS_Beratung"]["nps"]
    return out


class Trend:
    """Rechenblatt + Reiter 'Trends' (satz K) bzw. 'Trends KST' (satz T). `b` ist der Bericht (b.F, b.rc, b.wf, b.name, b.rows, b.cfg)."""

    def __init__(self, b, ws, ws_rech, satz="K"):
        self.b, self.ws, self.wr = b, ws, ws_rech
        self.wf = b.wf
        self.satz = satz
        self.flag = self.wf.S[satz]["flag"]
        self.rn = f"'{ws_rech.get_name()}'"   # Rechenblatt in Formeln
        self.bn = f"'{ws.get_name()}'"        # Gültigkeit der benannten Bereiche
        self.monate = [num for _, num in self.wf.zeit]
        self.start = trend_python(b.rows, self.monate, b.cfg.mind_anzahl)  # Startwerte ohne Filter
        self._rechnung()
        self._reiter()

    # ---- Rechenblatt -----------------------------------------------------------------------------
    def _rechnung(self):
        wr, wf = self.wr, self.wf
        A = lambda r, c: xl_rowcol_to_cell(r, c, row_abs=True, col_abs=True)
        fl = self.flag
        n_alle = wf.summe("n", fl)
        ymz = wf.bereich("ymz")
        k0, punkte0 = self.start
        n0 = len(self.b.rows)
        zahl = lambda r: r["Kontaktdatum"].year * 100 + r["Kontaktdatum"].month
        erst0 = min(map(zahl, self.b.rows)) if self.b.rows else 0
        letzt0 = max(map(zahl, self.b.rows)) if self.b.rows else 0

        wr.write_string(0, 0, f"Trend: Stufenwahl (jeder Punkt >= Mind Befragte, Auswahl = Spalte {fl} des Würfels)")
        wr.write_string(1, 0, "Befragte Auswahl")
        wr.write_formula(1, 1, "=" + n_alle, None, n0)
        wr.write_string(2, 0, "erster Kontaktmonat")
        wr.write_formula(2, 1, f"=IF({A(1, 1)}=0,0,MINIFS({ymz},{wf.bereich(fl)},1))", None, erst0)
        wr.write_string(3, 0, "letzter Kontaktmonat")
        wr.write_formula(3, 1, f"=IF({A(1, 1)}=0,0,MAXIFS({ymz},{wf.bereich(fl)},1))", None, letzt0)
        self.n_ref, erst, letzt = A(1, 1), A(2, 1), A(3, 1)
        self.n_ref_extern = f"{self.rn}!{self.n_ref}"

        # Abschnittstabelle aller Stufen ab Zeile 30: Stufe | Text | von | bis | n | aktiv | lfd | Schlüssel
        r0 = 30
        kopf = ["Stufe", "Abschnitt", "von", "bis", "n", "aktiv", "lfd", "Schlüssel"]
        wr.write_row(r0 - 1, 0, kopf)
        zeilen = []
        for k, _ in STUFEN:
            for von, bis, txt in abschnitte(self.monate, k):
                zeilen.append((k, von, bis, txt))
        erste, letzte = r0, r0 + len(zeilen) - 1
        spalte = lambda c: f"${xl_col_to_name(c)}${erste + 1}:${xl_col_to_name(c)}${letzte + 1}"
        T = {"stufe": spalte(0), "text": spalte(1), "von": spalte(2), "bis": spalte(3), "n": spalte(4), "aktiv": spalte(5),
             "schluessel": spalte(7)}
        lfd0 = {}
        for i, (k, von, bis, txt) in enumerate(zeilen):
            r = r0 + i
            c = lambda cc: xl_rowcol_to_cell(r, cc)
            n_py = sum(1 for x in self.b.rows if von <= zahl(x) <= bis)
            aktiv_py = n0 > 0 and bis >= erst0 and von <= letzt0
            lfd0[k] = lfd0.get(k, 0) + (1 if aktiv_py else 0)
            wr.write_number(r, 0, k)
            wr.write_string(r, 1, txt)
            wr.write_number(r, 2, von)
            wr.write_number(r, 3, bis)
            wr.write_formula(r, 4, "=" + wf.summe("n", fl, ("ymz", f'">="&{c(2)}'), ("ymz", f'"<="&{c(3)}')), None, n_py)
            wr.write_formula(r, 5, f"=AND({self.n_ref}>0,{c(3)}>={erst},{c(2)}<={letzt})", None, aktiv_py)
            wr.write_formula(r, 6, f"=COUNTIFS($A${erste + 1}:{c(0)},{c(0)},$F${erste + 1}:{c(5)},TRUE)", None, lfd0[k])
            wr.write_formula(r, 7, f'=IF({c(5)},{c(0)}&"|"&{c(6)},"")', None, f"{k}|{lfd0[k]}" if aktiv_py else "")

        # Stufen: aktive Abschnitte, davon unter Mindestanzahl, passt?
        wr.write_row(5, 0, ["Stufe", "Name", "aktive Punkte", "unter Mind", "passt"])
        for i, (k, name) in enumerate(STUFEN):
            r = 6 + i
            wr.write_number(r, 0, k)
            wr.write_string(r, 1, name)
            wr.write_formula(r, 2, f"=COUNTIFS({T['stufe']},{k},{T['aktiv']},TRUE)")
            wr.write_formula(r, 3, f'=COUNTIFS({T["stufe"]},{k},{T["aktiv"]},TRUE,{T["n"]},"<"&Mind)')
            wr.write_formula(r, 4, f"=AND({xl_rowcol_to_cell(r, 2)}>0,{xl_rowcol_to_cell(r, 3)}=0)")
        st = f"$A$7:$A${6 + len(STUFEN)}"
        wr.write_string(12, 0, "gewählte Stufe (0 = keine)")
        wr.write_formula(12, 1, f"=IFERROR(INDEX({st},MATCH(TRUE,$E$7:$E${6 + len(STUFEN)},0)),0)", None, k0)
        wr.write_string(13, 0, "Anzahl Punkte")
        wr.write_formula(13, 1, f"=IF($B$13=0,0,COUNTIFS({T['stufe']},$B$13,{T['aktiv']},TRUE))", None, len(punkte0))
        wr.write_string(14, 0, "Stufenname")
        name0 = dict(STUFEN).get(k0, "")
        wr.write_formula(14, 1, f'=IF($B$13=0,"",INDEX($B$7:$B${6 + len(STUFEN)},MATCH($B$13,{st},0)))', None, name0)
        self.stufe, self.punkte, self.stufenname = f"{self.rn}!$B$13", f"{self.rn}!$B$14", f"{self.rn}!$B$15"

        # Anzeige-Tabelle ab Spalte K: Punkt i der gewählten Stufe
        c0 = 10
        felder = list(kz.TB_FELDER)
        namen = ["i", "Abschnitt", "Achse", "von", "bis", "n"] + [f"tb_{f}" for f in felder] + [g for g, _, _ in GRAFIKEN]
        sp = {nm: c0 + j for j, nm in enumerate(namen)}
        wr.write_row(r0 - 1, c0, namen)
        self.zeilen_max = len(self.monate)
        self.sp, self.r0, self.T = sp, r0, T  # für TrendKST
        for i in range(1, self.zeilen_max + 1):
            r = r0 + i - 1
            c = lambda nm: xl_rowcol_to_cell(r, sp[nm])
            p0 = punkte0[i - 1] if i <= len(punkte0) else None
            wr.write_number(r, sp["i"], i)
            pos = f'MATCH($B$13&"|"&{c("i")},{T["schluessel"]},0)'
            wr.write_formula(r, sp["Abschnitt"], f"=IF({c('i')}>$B$14,NA(),INDEX({T['text']},{pos}))", None, p0[0] if p0 else "#N/A")
            wr.write_formula(r, sp["von"], f"=IF({c('i')}>$B$14,NA(),INDEX({T['von']},{pos}))", None, 0)
            wr.write_formula(r, sp["bis"], f"=IF({c('i')}>$B$14,NA(),INDEX({T['bis']},{pos}))", None, 0)
            krit = (("ymz", f'">="&{c("von")}'), ("ymz", f'"<="&{c("bis")}'))
            wr.write_formula(r, sp["n"], f"=IF({c('i')}>$B$14,NA(),{wf.summe('n', fl, *krit)})", None, p0[1] if p0 else "#N/A")
            # Abschnitt, Jahr und n immer in eigenen Zeilen ("Mai", "2026", "n=82"): sonst bricht Excel nur die langen Monate
            # um, kurze wie "Jän 2026" stehen in einer Zeile, und die Achse ist uneinheitlich
            wr.write_formula(r, sp["Achse"], f'=IF({c("i")}>$B$14,"",SUBSTITUTE({c("Abschnitt")}," ",CHAR(10))&CHAR(10)&"n="&{c("n")})', None,
                             f"{p0[0].replace(' ', chr(10))}\nn={p0[1]}" if p0 else "")
            for f in felder:
                wr.write_formula(r, sp[f"tb_{f}"], f"=IF({c('i')}>$B$14,NA(),{wf.summe(f + '_4', fl, *krit)}/{c('n')})", None, 0)
            tb = lambda f: c(f"tb_{f}")
            formel = {
                "BankZufriedenheit": tb("BankZufriedenheit"),
                "BeratungZufriedenheit": tb("BeratungZufriedenheit"),
                "ServiceQ": f"AVERAGE({','.join(tb(f) for f in kz.SERVICE_ITEMS)})",
                "BeratungsQ": f"AVERAGE({','.join(tb(f) for f in kz.BERATUNG_ITEMS)})",
            }
            formel["GesamtZF"] = f"({tb('BankZufriedenheit')}+{tb('BeratungZufriedenheit')}+{c('BeratungsQ')}+{c('ServiceQ')})/4"
            for g, feld in NPS_FELD.items():
                formel[g] = f"({wf.summe(feld + '_pro', fl, *krit)}-{wf.summe(feld + '_det', fl, *krit)})/{c('n')}*100"
            for g, _, _ in GRAFIKEN:
                wr.write_formula(r, sp[g], f"=IF({c('i')}>$B$14,NA(),{formel[g]})", None, p0[2][g] if p0 else "#N/A")

        # Benannte Bereiche (nur die belegten Punkte) für die Grafiken, Gültigkeit: das Blatt des Reiters
        def name(nm, spalte_name):
            zelle = f"{self.rn}!${xl_col_to_name(sp[spalte_name])}${r0 + 1}"
            self.b.wb.define_name(f"{self.bn}!{nm}", f"=OFFSET({zelle},0,0,MAX(1,{self.rn}!$B$14),1)")
            return f"={self.bn}!{nm}"
        self.achse = name("TrAchse", "Achse")
        self.reihe = {g: name("Tr" + g.replace("_", ""), g) for g, _, _ in GRAFIKEN}

    # ---- Reiter 'Trends' -------------------------------------------------------------------------
    def _reiter(self):
        b, ws, F = self.b, self.ws, self.b.F
        ws.hide_gridlines(2)
        ws.set_default_row(15)
        navy = F(bg_color=NAVY)
        for c, w in enumerate(SPALTEN):
            ws.set_column_pixels(c, c, w, navy)
        S = self.wf.S[self.satz]
        _kopf(b, ws, "K", 0, "TRENDS KOSTENSTELLEN" if self.satz == "T" else "TRENDS", "Entwicklung im Zeitverlauf",
              kst_formel=True, satz=self.satz)
        k0, punkte0 = self.start
        ws.set_row(3, 6)
        ws.set_row(4, 22)
        hinweis = (f'=IF({self.stufe}=0,"Trend kann nicht angezeigt werden: zu wenige Befragte. Jeder Datenpunkt braucht mindestens "&Mind&'
                   f'" Befragte, auch je Jahr.","Darstellung je "&{self.stufenname}&": jeder Punkt mit mindestens "&Mind&" Befragten ("&{self.punkte}&IF({self.punkte}=1," Punkt)"," Punkte)"))')
        start_txt = (f"Darstellung je {dict(STUFEN)[k0]}: jeder Punkt mit mindestens {b.cfg.mind_anzahl} Befragten ({len(punkte0)} {'Punkt' if len(punkte0) == 1 else 'Punkte'})"
                     if k0 else "Trend kann nicht angezeigt werden: zu wenige Befragte.")
        ws.write_formula(4, 1, hinweis, F(bg_color=NAVY, font_color="white", bold=True, font_size=11, valign="vcenter"), start_txt)
        ws.write_formula(4, 19, f'=IF({self.stufe}=0,"KANN NICHT ANGEZEIGT WERDEN","")',
                         F(bg_color=NAVY, font_color=ORANGE, bold=True, font_size=12, valign="vcenter"), "" if k0 else "KANN NICHT ANGEZEIGT WERDEN")
        ws.set_row(5, 16)
        ws.write_formula(5, 1, f'=IF({S["auswahl_text"]}="","Auswahl: alle Befragten der Bank","Auswahl: "&{S["auswahl_text"]})',
                         F(bg_color=NAVY, font_color="white", font_size=9, valign="vcenter"), "Auswahl: alle Befragten der Bank")
        ws.set_row(6, 6)
        self._legende(ws, F)

        breite = X[LETZTE] - X[1]
        pad = 10
        r = 7
        zeilen_je_karte = 15  # 15 x 20 px
        hoehe = zeilen_je_karte * 20 - 2 * pad
        reihen = [[GRAFIKEN[0]], GRAFIKEN[1:3], GRAFIKEN[3:5], GRAFIKEN[5:7]]
        for reihe in reihen:
            r1 = r + zeilen_je_karte - 1
            flaeche(ws, r, 1, r1, LETZTE - 1, F(bg_color="#FFFFFF"))
            _runde_karte(ws, X[1], X[LETZTE], r, r1, "#FFFFFF", NAVY)
            w = (breite - pad * (len(reihe) + 1)) // len(reihe)
            for j, (g, titel, art) in enumerate(reihe):
                diagramm(ws, r, X[1] + pad + j * (w + pad), self._grafik(g, titel, art, w, hoehe), dy=pad)
            ws.set_row(r1 + 1, 6)
            r = r1 + 2
        ws.set_landscape()
        ws.set_paper(9)
        ws.set_margins(left=0.2, right=0.2, top=0.2, bottom=0.2)
        ws.center_horizontally()
        ws.fit_to_pages(1, 1)
        ws.print_area(0, 0, r - 1, LETZTE)
        if self.satz == "T":  # eigene Filterleiste rechts neben dem Druckbereich
            self.wf.filterleiste(ws, F, LETZTE + 1, 3, self.n_ref_extern, "Mind", satz="T")

    def _legende(self, ws, F):
        """Platz für eine Legende über den Grafiken (nur Trends KST)."""

    def _grafik(self, g, titel, art, w, h):
        ch = self.b.wb.add_chart({"type": "line"})
        self._reihe(ch, g, titel, art)  # Warnung "Invalid cell reference" für die benannten Bereiche fängt Bericht.schreibe ab
        return self._achsen(ch, titel, art, w, h)

    def _reihe(self, ch, g, titel, art):
        ch.add_series({
            "name": titel, "categories": self.achse, "values": self.reihe[g],
            "line": {"color": NAVY, "width": 2.25},
            "marker": {"type": "circle", "size": 6, "fill": {"color": NAVY}, "border": {"color": NAVY}},
            "data_labels": {"value": True, "position": "above", "num_format": "0%" if art == "tb" else "0",
                            "font": {"name": "Arial", "size": 8, "color": NAVY, "bold": True}},
        })

    def _achsen(self, ch, titel, art, w, h):
        ch.set_title({"name": titel, "name_font": {"name": "Arial", "size": 11, "bold": True, "color": NAVY}, "overlay": False})
        ch.set_legend({"none": True})
        ch.set_x_axis({"num_font": {"name": "Arial", "size": 8}, "line": {"color": "#999999"}, "major_tick_mark": "none"})
        y = {"num_font": {"name": "Arial", "size": 8}, "line": {"none": True},
             "major_gridlines": {"visible": True, "line": {"color": "#DDDDDD", "width": 0.5}}}
        if art == "tb":
            y.update({"min": 0, "max": 1, "major_unit": 0.25, "num_format": "0%"})
        else:
            y.update({"min": -100, "max": 100, "major_unit": 50, "num_format": "0"})
        ch.set_y_axis(y)
        if art == "nps":  # Achsenbeschriftung unten statt bei 0
            ch.set_x_axis({"num_font": {"name": "Arial", "size": 8}, "line": {"color": "#999999"}, "major_tick_mark": "none", "label_position": "low"})
        ch.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"none": True}})
        ch.set_plotarea({"fill": {"none": True}})
        ch.show_na_as_empty_cell()
        ch.set_size({"width": w, "height": h})
        return ch


# ---- Reiter 'Trends KST': je angehakter KST eine Linie -------------------------------------------------------------
MAX_KST = 6  # mehr Linien sind in den kleinen Grafiken nicht mehr lesbar
KST_FARBEN = ["#F5A21B", "#5B9BD5", "#70AD47", "#E05A47", "#4FC3D9", "#B48EAD"]  # gut lesbar auf Weiß und auf Navy
BANK_GRAU = "#A5A5A5"


class TrendKST(Trend):
    """Reiter 'Trends KST' (Satz T) mit einer Linie je angehakter KST.

    - Kein Häkchen: eine Linie für die ganze Bank (wie 'Trends', nur mit eigenem Zeitraum).
    - 1 bis MAX_KST Häkchen: je KST eine farbige Linie, dazu grau gestrichelt die ganze Bank im selben Zeitraum als Vergleich.
      Die Stufe (Monat, 2 Monate, Quartal, Halbjahr, Jahr) gilt für alle Linien gemeinsam: die feinste, bei der jede gezeigte
      KST in jedem ihrer Punkte mindestens Mind Befragte hat. Eine KST, die nicht einmal je Jahr Mind erreicht, wird nicht
      vollständig gezeigt, damit sie die übrigen nicht auf Jahre zwingt: sie zeigt nur ihre Punkte mit mindestens Mind
      Befragten (Lücken, in der Legende vermerkt). Ist keine KST vollständig, gilt die Stufe Jahr. Abschnitte vor dem ersten
      oder nach dem letzten Kontaktmonat einer KST bleiben bei ihr leer, ebenso graue Bank-Punkte unter Mind.
    - Mehr als MAX_KST Häkchen: eine Linie mit der Summe der angehakten KST (wie bisher), mit Hinweis.
    """

    def __init__(self, b, ws, ws_rech):
        super().__init__(b, ws, ws_rech, satz="T")

    # ---- Rechenblatt -----------------------------------------------------------------------------
    def _rechnung(self):
        super()._rechnung()
        wr, wf, sp, r0, T = self.wr, self.wf, self.sp, self.r0, self.T
        A = lambda r, c: xl_rowcol_to_cell(r, c, row_abs=True, col_abs=True)
        hk = wf.S["T"]["h"]["kst"]
        chk = "Daten!" + hk["chk"]
        werte_sp = xl_col_to_name(wf.S["T"]["c0"])
        werte = f"Daten!${werte_sp}${hk['zeilen'][0] + 1}:${werte_sp}${hk['zeilen'][-1] + 1}"
        ymz, kst_i, flag = wf.bereich("ymz"), wf.bereich("kst_i"), wf.bereich(self.flag)
        z = wf.S["T"]["z"]
        zeit_von, zeit_bis = f"Daten!{z['von_num']}", f"Daten!{z['bis_num']}"

        # Modus: B17 Zahl der Häkchen, B18 einzeln (1..MAX_KST)
        wr.write_string(16, 0, "KST angehakt")
        wr.write_formula(16, 1, f"=COUNTIF({chk},TRUE)", None, 0)
        wr.write_string(17, 0, f"je KST eine Linie (1 bis {MAX_KST})")
        wr.write_formula(17, 1, f"=AND($B$17>=1,$B$17<={MAX_KST})", None, False)
        self.anzahl, self.einzeln = f"{self.rn}!$B$17", f"{self.rn}!$B$18"

        # KST-Tabelle ab Spalte KB: j | Index | KST | n | erster | letzter Monat | unter Mind je Jahr | gezeigt
        KB = 40
        wr.write_row(0, KB, ["j", "Index", "KST", "n", "erster", "letzter", "unter Mind (Jahr)", "gezeigt"])
        self.slot = []
        for j in range(1, MAX_KST + 1):
            r = j
            c = lambda cc: A(r, KB + cc)
            idx, n_tot = c(1), c(3)
            wr.write_number(r, KB, j)
            wr.write_formula(r, KB + 1, f"=IFERROR(AGGREGATE(15,6,(ROW({chk})-MIN(ROW({chk}))+1)/{chk},{j}),0)", None, 0)
            wr.write_formula(r, KB + 2, f'=IF({idx}=0,"",INDEX({werte},{idx}))', None, "")
            wr.write_formula(r, KB + 3, f"=IF({idx}=0,0,SUMIFS({wf.bereich('n')},{flag},1,{kst_i},{idx}))", None, 0)
            wr.write_formula(r, KB + 4, f"=IF({n_tot}=0,0,MINIFS({ymz},{flag},1,{kst_i},{idx}))", None, 0)
            wr.write_formula(r, KB + 5, f"=IF({n_tot}=0,0,MAXIFS({ymz},{flag},1,{kst_i},{idx}))", None, 0)
            self.slot.append({"zeile": r, "idx": idx, "kst": c(2), "n": n_tot, "erst": c(4), "letzt": c(5), "zeigbar": c(7),
                              "n_sp": KB + 10 + 2 * (j - 1), "aktiv_sp": KB + 11 + 2 * (j - 1)})

        # je Abschnitt (alle Stufen) und KST: n und aktiv (innerhalb der Spanne dieser KST)
        erste, letzte = r0, r0 + sum(len(abschnitte(self.monate, k)) for k, _ in STUFEN) - 1
        rng = lambda cc: f"${xl_col_to_name(cc)}${erste + 1}:${xl_col_to_name(cc)}${letzte + 1}"
        for s in self.slot:
            wr.write_string(r0 - 1, s["n_sp"], f"n {s['idx']}")
            wr.write_string(r0 - 1, s["aktiv_sp"], "aktiv")
            for r in range(erste, letzte + 1):
                von, bis = xl_rowcol_to_cell(r, 2), xl_rowcol_to_cell(r, 3)
                wr.write_formula(r, s["n_sp"], f'=IF({s["idx"]}=0,0,SUMIFS({wf.bereich("n")},{flag},1,{kst_i},{s["idx"]},'
                                               f'{ymz},">="&{von},{ymz},"<="&{bis}))', None, 0)
                wr.write_formula(r, s["aktiv_sp"], f"=AND({s['n']}>0,{bis}>={s['erst']},{von}<={s['letzt']})", None, False)
            s["n_rng"], s["aktiv_rng"] = rng(s["n_sp"]), rng(s["aktiv_sp"])
            r = s["zeile"]
            wr.write_formula(r, KB + 6, f'=COUNTIFS({T["stufe"]},12,{s["aktiv_rng"]},TRUE,{s["n_rng"]},"<"&Mind)', None, 0)
            wr.write_formula(r, KB + 7, f"=AND({s['idx']}>0,{s['n']}>0,{A(r, KB + 6)}=0)", None, False)

        # Stufen im Modus einzeln: F = passt (jede gezeigte KST ohne Punkt unter Mind), M.. = unter Mind je KST
        wr.write_string(5, 5, "passt (je KST)")
        for i, (k, _) in enumerate(STUFEN):
            r = 6 + i
            teile = []
            for j, s in enumerate(self.slot):
                cu = 12 + j
                wr.write_formula(r, cu, f'=COUNTIFS({T["stufe"]},{k},{s["aktiv_rng"]},TRUE,{s["n_rng"]},"<"&Mind)', None, 0)
                teile.append(f"OR(NOT({s['zeigbar']}),{xl_rowcol_to_cell(r, cu)}=0)")
            irgendeine = "OR(" + ",".join(s["zeigbar"] for s in self.slot) + ")"
            wr.write_formula(r, 5, f"=AND({xl_rowcol_to_cell(r, 2)}>0,{irgendeine},{','.join(teile)})", None, False)
        st = f"$A$7:$A${6 + len(STUFEN)}"
        k0 = self.start[0]
        jahr_punkt = "+".join(f'COUNTIFS({T["stufe"]},12,{s["aktiv_rng"]},TRUE,{s["n_rng"]},">="&Mind)' for s in self.slot)
        wr.write_string(18, 0, "Punkte je Jahr mit mind. Mind (alle KST)")
        wr.write_formula(18, 1, "=" + jahr_punkt, None, 0)
        wr.write_formula(12, 1, f"=IF($B$18,IFERROR(INDEX({st},MATCH(TRUE,$F$7:$F${6 + len(STUFEN)},0)),IF($B$19>0,12,0)),"
                                f"IFERROR(INDEX({st},MATCH(TRUE,$E$7:$E${6 + len(STUFEN)},0)),0))", None, k0)

        # Anzeige je Punkt: Achse ohne n im Modus einzeln; je KST und für die Bank n, aktiv, Top-Box, Kennzahlen
        felder = list(kz.TB_FELDER)
        namen = ["n", "aktiv"] + [f"tb_{f}" for f in felder] + [g for g, _, _ in GRAFIKEN]
        D0 = KB + 10 + 2 * MAX_KST + 2
        bloecke = [("bank", None)] + [(f"k{j + 1}", s) for j, s in enumerate(self.slot)]
        self.block = {}
        for bi, (bn, s) in enumerate(bloecke):
            c0 = D0 + bi * len(namen)
            bsp = {nm: c0 + q for q, nm in enumerate(namen)}
            self.block[bn] = bsp
            wr.write_row(r0 - 1, c0, [f"{bn} {nm}" for nm in namen])
        for i in range(1, self.zeilen_max + 1):
            r = r0 + i - 1
            c = lambda nm: xl_rowcol_to_cell(r, sp[nm])
            leer = f"{c('i')}>$B$14"
            wr.write_formula(r, sp["Achse"], f'=IF({leer},"",SUBSTITUTE({c("Abschnitt")}," ",CHAR(10))&IF($B$18,"",CHAR(10)&"n="&{c("n")}))', None, "")
            krit_p = f'{ymz},">="&{c("von")},{ymz},"<="&{c("bis")}'
            for bn, s in bloecke:
                bsp = self.block[bn]
                d = lambda nm: xl_rowcol_to_cell(r, bsp[nm])
                if s is None:  # ganze Bank im Zeitraum der Filterleiste, ohne KST-Filter
                    krit = f'{ymz},">="&{zeit_von},{ymz},"<="&{zeit_bis},{krit_p}'
                    summe = lambda feld: f"SUMIFS({wf.bereich(feld)},{krit})"
                    wr.write_formula(r, bsp["n"], f"=IF(OR({leer},NOT($B$18)),NA(),{summe('n')})", None, "#N/A")
                    wr.write_formula(r, bsp["aktiv"], f"=IF(ISNA({d('n')}),FALSE,{d('n')}>=Mind)", None, False)
                else:
                    krit = f"{flag},1,{kst_i},{s['idx']},{krit_p}"
                    summe = lambda feld: f"SUMIFS({wf.bereich(feld)},{krit})"
                    wr.write_formula(r, bsp["n"], f"=IF(OR({leer},NOT($B$18),{s['idx']}=0),NA(),{summe('n')})", None, "#N/A")
                    wr.write_formula(r, bsp["aktiv"], f"=IF(ISNA({d('n')}),FALSE,AND({d('n')}>=Mind,{c('bis')}>={s['erst']},"
                                                      f"{c('von')}<={s['letzt']}))", None, False)
                for f in felder:
                    wr.write_formula(r, bsp[f"tb_{f}"], f"=IF({d('aktiv')},{summe(f + '_4')}/{d('n')},NA())", None, "#N/A")
                tb = lambda f: d(f"tb_{f}")
                formel = {
                    "BankZufriedenheit": tb("BankZufriedenheit"),
                    "BeratungZufriedenheit": tb("BeratungZufriedenheit"),
                    "ServiceQ": f"AVERAGE({','.join(tb(f) for f in kz.SERVICE_ITEMS)})",
                    "BeratungsQ": f"AVERAGE({','.join(tb(f) for f in kz.BERATUNG_ITEMS)})",
                }
                formel["GesamtZF"] = f"({tb('BankZufriedenheit')}+{tb('BeratungZufriedenheit')}+{d('BeratungsQ')}+{d('ServiceQ')})/4"
                for g, feld in NPS_FELD.items():
                    formel[g] = f"({summe(feld + '_pro')}-{summe(feld + '_det')})/{d('n')}*100"
                for g, _, _ in GRAFIKEN:
                    wr.write_formula(r, bsp[g], f"=IF({d('aktiv')},{formel[g]},NA())", None, "#N/A")

        # Benannte Bereiche je Block und Kennzahl
        def name(nm, spalte):
            zelle = f"{self.rn}!${xl_col_to_name(spalte)}${r0 + 1}"
            self.b.wb.define_name(f"{self.bn}!{nm}", f"=OFFSET({zelle},0,0,MAX(1,{self.rn}!$B$14),1)")
            return f"={self.bn}!{nm}"
        self.reihe_block = {bn: {g: name(f"TrK{bn}{g.replace('_', '')}", bsp[g]) for g, _, _ in GRAFIKEN}
                            for bn, bsp in self.block.items()}
        # Linie im Modus Summe/ganze Bank: die bisherige Spalte, im Modus einzeln leer
        nav0 = max(c for bsp in self.block.values() for c in bsp.values()) + 2
        wr.write_row(r0 - 1, nav0, [f"summe {g}" for g, _, _ in GRAFIKEN])
        for i in range(1, self.zeilen_max + 1):
            r = r0 + i - 1
            for q, (g, _, _) in enumerate(GRAFIKEN):
                wr.write_formula(r, nav0 + q, f"=IF($B$18,NA(),{xl_rowcol_to_cell(r, sp[g])})", None,
                                 self.start[1][i - 1][2][g] if i <= len(self.start[1]) else "#N/A")
        self.reihe = {g: name(f"TrKsumme{g.replace('_', '')}", nav0 + q) for q, (g, _, _) in enumerate(GRAFIKEN)}

    # ---- Reiter ----------------------------------------------------------------------------------
    def _legende(self, ws, F):
        """Zeile 6 ergänzt den Hinweis, wie man je KST eine Linie bekommt; Zeile 7 ist die Legende der Linien."""
        S = self.wf.S[self.satz]
        auswahl = f'IF({S["auswahl_text"]}="","Auswahl: alle Befragten der Bank","Auswahl: "&{S["auswahl_text"]})'
        ws.write_formula(5, 1, f'={auswahl}&IF({self.anzahl}=0,"   |   Je KST eine eigene Linie: rechts bis zu {MAX_KST} KST anhaken",'
                               f'IF({self.einzeln},"","   |   Mehr als {MAX_KST} KST angehakt: die Linie zeigt die Summe der angehakten KST"))',
                         F(bg_color=NAVY, font_color="white", font_size=9, valign="vcenter"),
                         f"Auswahl: alle Befragten der Bank   |   Je KST eine eigene Linie: rechts bis zu {MAX_KST} KST anhaken")
        ws.set_row(6, 20)
        basis = dict(bg_color=NAVY, font_size=9, bold=True, valign="vcenter")
        # Felder nach Pixeln verteilen: Bank-Feld 2 Teile, jede KST 1 Teil, Grenzen auf der nächsten Spaltengrenze
        teil = (X[LETZTE] - X[1]) / (MAX_KST + 2)
        def grenze(px):
            return min(range(1, LETZTE + 1), key=lambda c: abs(X[c] - px))
        ende = [grenze(X[1] + k * teil) for k in [2] + [2 + j + 1 for j in range(MAX_KST)]]
        luecke = "OR(" + ",".join(f'AND({j + 1}<={self.anzahl},NOT({self.rn}!{s["zeigbar"]}))' for j, s in enumerate(self.slot)) + ")"
        fmt = F(**basis, font_color=BANK_GRAU)
        ws.merge_range(6, 1, 6, ende[0] - 1, "", fmt)
        ws.write_formula(6, 1, f'=IF({self.einzeln},"- - Bank gesamt"&IF({luecke},"    * Lücken: unter "&Mind&" Befragte",""),"")',
                         fmt, "")
        for j, s in enumerate(self.slot):
            c1, c2 = ende[j], ende[j + 1] - 1
            fmt = F(**basis, font_color=KST_FARBEN[j])
            ws.merge_range(6, c1, 6, c2, "", fmt)
            ws.write_formula(6, c1, f'=IF(AND({self.einzeln},{j + 1}<={self.anzahl}),"━ KST "&{self.rn}!{s["kst"]}&'
                                    f'" (n="&{self.rn}!{s["n"]}&IF({self.rn}!{s["zeigbar"]},")",")*"),"")',
                             fmt, "")

    def _reihe(self, ch, g, titel, art):
        super()._reihe(ch, g, titel, art)  # ganze Bank bzw. Summe (Navy, mit Werten)
        ch.add_series({"name": "Bank gesamt", "categories": self.achse, "values": self.reihe_block["bank"][g],
                       "line": {"color": BANK_GRAU, "width": 1.5, "dash_type": "dash"}, "marker": {"type": "none"}})
        for j in range(MAX_KST):
            farbe = KST_FARBEN[j]
            ch.add_series({"name": f"KST {j + 1}", "categories": self.achse, "values": self.reihe_block[f"k{j + 1}"][g],
                           "line": {"color": farbe, "width": 2.25},
                           "marker": {"type": "circle", "size": 5, "fill": {"color": farbe}, "border": {"color": farbe}}})
