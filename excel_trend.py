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
            wr.write_formula(r, sp["Achse"], f'=IF({c("i")}>$B$14,"",{c("Abschnitt")}&CHAR(10)&"n="&{c("n")})', None,
                             f"{p0[0]}\nn={p0[1]}" if p0 else "")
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
                            "font": {"size": 8, "color": NAVY, "bold": True}},
        })

    def _achsen(self, ch, titel, art, w, h):
        ch.set_title({"name": titel, "name_font": {"size": 11, "bold": True, "color": NAVY}, "overlay": False})
        ch.set_legend({"none": True})
        ch.set_x_axis({"num_font": {"size": 8}, "line": {"color": "#999999"}, "major_tick_mark": "none"})
        y = {"num_font": {"size": 8}, "line": {"none": True},
             "major_gridlines": {"visible": True, "line": {"color": "#DDDDDD", "width": 0.5}}}
        if art == "tb":
            y.update({"min": 0, "max": 1, "major_unit": 0.25, "num_format": "0%"})
        else:
            y.update({"min": -100, "max": 100, "major_unit": 50, "num_format": "0"})
        ch.set_y_axis(y)
        if art == "nps":  # Achsenbeschriftung unten statt bei 0
            ch.set_x_axis({"num_font": {"size": 8}, "line": {"color": "#999999"}, "major_tick_mark": "none", "label_position": "low"})
        ch.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"none": True}})
        ch.set_plotarea({"fill": {"none": True}})
        ch.show_na_as_empty_cell()
        ch.set_size({"width": w, "height": h})
        return ch
