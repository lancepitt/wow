"""Excel-Bericht je BLZ, komplett in Python (ohne Excel): <BLZ>_Bericht_QC_Beratungsqualität_<Monat>.xlsm.

Die Datei ist eine Arbeitsmappe mit Makro (.xlsm). Einziges Makro: „Filter zurücksetzen“ (qc/vba.py) für die Knöpfe im
Dashboard KST und in Trends KST. Alle Werte rechnet Excel per Formel; ohne aktivierte Makros funktioniert alles außer dem Knopf.

Dashboard BLZ: feste Werte der Bank (Spalte B im Blatt 'Rechnung').
Dashboard KST: filterbar über die Filterleiste rechts (Zeitraum von/bis, Geschlecht, Altersgruppe, Kundentyp, KST).
Trends: Kennzahlen im Zeitverlauf für dieselbe Auswahl, je Punkt mindestens Mind Befragte (siehe qc/excel_trend.py).
Trends KST: wie Trends, aber mit eigener Filterleiste (Zeitraum, KST); angehakte KST zusammen, kein Häkchen = ganze Bank.
  Die Werte (Spalten C und D im Blatt 'Rechnung', KST-Tabelle, Monatsreihe) rechnet Excel per SUMIFS aus dem
  verdichteten Datenwürfel im versteckten Blatt 'Daten' (siehe qc/excel_filter.py). Keine Rohdaten im Bericht.
"""
import os
import tempfile
import warnings
from datetime import date, datetime
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import kennzahlen as kz
from . import kundentexte as kt
from . import steuerung

# Registerfarben wie im bisherigen Bericht: Dashboard BLZ orange, Dashboard KST dunkelblau, Textblätter hellblau
TAB_BLZ, TAB_KST, TAB_TEXTE = "#F5A21B", "#21527A", "#5B9BD5"
from . import vba
from .excel_dashboard import CODES, CYAN, LETZTE, MONAT_KURZ, NAVY, TEXT, Formate, textbreite, zeichne
from .excel_filter import Wuerfel
from .excel_trend import Trend, TrendKST

EXCEL_NULL = date(1899, 12, 30)


def _serial(d):
    return (d - EXCEL_NULL).days


def _text(x, leer):
    return str(x) if x not in (None, "") else leer


def _eintraege(rows, feld, bedingung, ab):
    """Freitexte (neueste zuerst) ohne doppelte Antworten, ab dem Datum `ab`."""
    gesehen, out = set(), []
    for r in sorted(rows, key=lambda x: x["Befragungsdatum"], reverse=True):
        schluessel = (r["Quelle"], r["LfdNr"])
        if schluessel in gesehen or not r.get(feld) or r["Befragungsdatum"] < ab or not bedingung(r):
            continue
        gesehen.add(schluessel)
        out.append((r["Befragungsdatum"], r[feld]))
    return out


class Rechnung:
    """Blatt 'Rechnung': Kennzahlen (B = BLZ fest, C = Auswahl der Filterleiste, D = Auswahl ohne KST-Filter) und KST-Tabelle."""

    SPALTE = {"B": 1, "C": 2, "D": 3}
    ALS_SPALTE = {"B": 1, "C": 2, "K": 2, "D": 3}
    FLAG = {2: "F1", 3: "F2"}  # Spalte C: ganze Auswahl, Spalte D: ohne KST-Filter

    def __init__(self, wb, ws, rows, ksts, cfg, stats, wuerfel):
        self.wb, self.ws, self.rows, self.ksts, self.cfg = wb, ws, rows, ksts, cfg
        self.wf = wuerfel
        self.zeile = {}
        self.k = kz.kennzahlen(rows)
        self.typen = stats["typen"]
        self.alter = stats["alter"]
        self.geschlechter = stats["geschlechter"]
        self.monate = stats["monate"]
        self.vals = self._werte_standard()
        self._schreibe_filter()
        self._schreibe_kennzahlen()
        self._schreibe_kst_tabelle()
        self._schreibe_monate()

    # ---- Kriterien -------------------------------------------------------------------------------
    def _schreibe_filter(self):
        ws, wb = self.ws, self.wb
        ws.write(8, 0, "Mindestanzahl")
        ws.write(8, 1, self.cfg.mind_anzahl)
        wb.define_name("Mind", "=Rechnung!$B$9")
        ws.write(9, 0, "Abweichung")
        ws.write(9, 1, self.cfg.abweichung_pp / 100)
        wb.define_name("Abw", "=Rechnung!$B$10")

    # ---- Kennzahlen ------------------------------------------------------------------------------
    def _werte_standard(self):
        """Werte ohne Filter (Standardansicht, Basis-FilterKombination)."""
        rows, k = self.rows, self.k
        v = {"n": k["n"]}
        for f in kz.TB_FELDER:
            for c, a in zip(CODES, kz.verteilung(rows, f)):
                v[f"{f}_{c}"] = a
        for f in ("BankWeiterempfehlung", "BeratungWeiterempfehlung"):
            a = kz.nps_anteile(rows, f)
            v[f"{f}_pro"], v[f"{f}_pas"], v[f"{f}_det"], v[f"{f}_nps"] = a["pro"], a["pas"], a["det"], a["nps"]
        v["BeratungsQ"], v["ServiceQ"], v["GesamtZF"] = k["BeratungsQ"], k["ServiceQ"], k["GesamtZF"]
        for liste, name in ((kz.BERATUNG_ITEMS, "mBER"), (kz.SERVICE_ITEMS, "mSVC")):
            for c, a in zip(CODES, kz.gemittelte_verteilung(rows, liste)):
                v[f"{name}_{c}"] = a
        n = len(rows)
        for g in self.geschlechter:
            v[f"ges_{g}"] = sum(1 for r in rows if r["Geschlecht"] == g) / n
        for a in self.alter:
            v[f"alt_{a}"] = sum(1 for r in rows if r["Altersgruppe"] == a) / n
        for t in self.typen:
            v[f"typ_{t}"] = sum(1 for r in rows if r["KundenTyp"] == t) / n
        v["datum_min"] = _serial(min(r["Befragungsdatum"] for r in rows))
        v["datum_max"] = _serial(max(r["Befragungsdatum"] for r in rows))
        loi = [r["LoI"] for r in rows if r["LoI"] is not None and 0 <= r["LoI"] <= 600]
        v["loi"] = sum(loi) / len(loi) if loi else 0
        return v

    def _schreibe_kennzahlen(self):
        """Schreibt alle Kennzahlen als STATISCHE Werte (keine Formeln mehr)."""
        ws = self.ws
        ws.write(11, 0, "Kennzahl")
        for p, c in self.SPALTE.items():
            ws.write(11, c, {"B": "Dashboard BLZ", "C": "Dashboard KST", "D": "Bank (KST-Blatt, ohne KST-Filter)"}[p])

        namen = ["n"]
        for f in kz.TB_FELDER:
            for c in CODES:
                namen.append(f"{f}_{c}")
        for f in ("BankWeiterempfehlung", "BeratungWeiterempfehlung"):
            namen.extend([f"{f}_pro", f"{f}_pas", f"{f}_det", f"{f}_nps"])
        namen.extend(["BeratungsQ", "ServiceQ", "GesamtZF"])
        for liste, name in ((kz.BERATUNG_ITEMS, "mBER"), (kz.SERVICE_ITEMS, "mSVC")):
            for c in CODES:
                namen.append(f"{name}_{c}")
        for g in self.geschlechter:
            namen.append(f"ges_{g}")
        for a in self.alter:
            namen.append(f"alt_{a}")
        for t in self.typen:
            namen.append(f"typ_{t}")
        namen.extend(["datum_min", "datum_max", "loi"])

        for i, name in enumerate(namen):
            self.zeile[name] = 12 + i
            ws.write(12 + i, 0, name)
            if name.startswith(("ges_", "alt_", "typ_")):
                ws.write(12 + i, 4, name[4:])

        # Spalte B = BLZ (feste Werte); Spalten C und D = Formeln auf den Datenwürfel (Startwert = ganze Bank)
        # Spalte C (Auswahl der Filterleiste): unter der Mindestanzahl #NV, dann zeigen die Grafiken im Dashboard KST keine
        # Werte (Excel zeichnet #NV nicht) und der Hinweis "Zu wenig Befragungen" erscheint (seit 05.12.2026, wie bisher).
        # n, Zeitraum und Interviewdauer bleiben sichtbar
        n_c = f"$C${self.zeile['n'] + 1}"
        for name in namen:
            r = self.zeile[name]
            if name in self.vals:
                ws.write_number(r, 1, self.vals[name])
                for c in (2, 3):
                    formel = self._formel(name, c)
                    if c == 2 and name not in ("n", "datum_min", "datum_max", "loi"):
                        # Altersgruppen und Kundentyp leer statt #NV: Excel schreibt sonst "#NV" an die Balken; die 0 blendet
                        # das Zahlenformat der Beschriftung im Dashboard KST aus
                        leer = '""' if name.startswith(("alt_", "typ_")) else "NA()"
                        formel = f"IF({n_c}<Mind,{leer},{formel})"
                    ws.write_formula(r, c, "=" + formel, None, self.vals[name])

    def _formel(self, name, c):
        """Formel (ohne '=') für Kennzahl `name` in Spalte c (2 = C, 3 = D) aus dem Datenwürfel."""
        wf, flag, L = self.wf, self.FLAG[c], xl_col_to_name(c)
        zelle = lambda nm: f"${L}${self.zeile[nm] + 1}"
        n = zelle("n")
        anteil = lambda s, *k: f"IF({n}=0,0,{wf.summe(s, flag, *k)}/{n})"
        if name == "n":
            return wf.summe("n", flag)
        if name.endswith("_nps"):
            f = name[:-4]
            return f"({zelle(f + '_pro')}-{zelle(f + '_det')})*100"
        if name in ("BeratungsQ", "ServiceQ"):
            items = kz.BERATUNG_ITEMS if name == "BeratungsQ" else kz.SERVICE_ITEMS
            return f"AVERAGE({','.join(zelle(f + '_4') for f in items)})"
        if name == "GesamtZF":
            return f"({zelle('BankZufriedenheit_4')}+{zelle('BeratungZufriedenheit_4')}+{zelle('BeratungsQ')}+{zelle('ServiceQ')})/4"
        if name.startswith(("mBER_", "mSVC_")):
            items = kz.BERATUNG_ITEMS if name.startswith("mBER") else kz.SERVICE_ITEMS
            code = name[5:]
            return f"AVERAGE({','.join(zelle(f'{f}_{code}') for f in items)})"
        for praefix, dim in (("ges_", "geschlecht"), ("alt_", "alter"), ("typ_", "typ")):
            if name.startswith(praefix):
                return anteil("n", (dim, f'"{name[4:]}"'))
        if name in ("datum_min", "datum_max"):
            fn = "MINIFS" if name == "datum_min" else "MAXIFS"
            return f'IF({n}=0,"",{wf.extrem(fn, "dmin" if fn == "MINIFS" else "dmax", flag)})'
        if name == "loi":
            ln = wf.summe("loi_n", flag)
            return f"IF({ln}=0,0,{wf.summe('loi_sum', flag)}/{ln})"
        return anteil(name)  # Antwortcodes (Feld_4 ... Feld_1) und NPS-Anteile (_pro/_pas/_det)

    def ref(self, name, p="B"):
        return f"Rechnung!${xl_col_to_name(self.ALS_SPALTE[p])}${self.zeile[name] + 1}"

    def wert(self, name):
        return self.vals.get(name, 0)

    # ---- Kostenstellen ---------------------------------------------------------------------------
    KST_KENNZAHLEN = ["BankZufriedenheit", "BeratungZufriedenheit", "ServiceQ", "BeratungsQ", "GesamtZF",
                      "BankWeiterempfehlung", "BeratungWeiterempfehlung"]

    def _schreibe_kst_tabelle(self):
        """KST-Tabelle: je KST per SUMIFS aus dem Würfel, mit der Auswahl der Filterleiste ohne KST-Filter (F2).
        Unter der Mindestanzahl bleiben die Zellen leer und zählen nicht für Min/Max/Ranking."""
        ws, wf = self.ws, self.wf
        r0 = self.zeile["n"] + len(self.zeile) + 4  # direkt nach den Kennzahlen
        self.kst_kopf = r0
        ws.write(r0, 0, "KST")
        ws.write(r0, 1, "n")
        for i, name in enumerate(self.KST_KENNZAHLEN):
            ws.write(r0, 2 + i, name)
        ws.write(r0, 9, "Rang-Schlüssel")

        for i, kst in enumerate(self.ksts):
            r = r0 + 1 + i
            kst_rows = [x for x in self.rows if x["KST"] == kst]
            kk = kz.kennzahlen(kst_rows) if kst_rows else None
            gueltig = len(kst_rows) >= self.cfg.mind_anzahl
            ws.write_string(r, 0, str(kst))
            a = xl_rowcol_to_cell(r, 0, col_abs=True)
            n = xl_rowcol_to_cell(r, 1, col_abs=True)
            tb = lambda f: f"{wf.summe(f'{f}_4', 'F2', ('kst', a))}/{n}"
            ws.write_formula(r, 1, "=" + wf.summe("n", "F2", ("kst", a)), None, len(kst_rows))
            zellen = {name: xl_rowcol_to_cell(r, 2 + j) for j, name in enumerate(self.KST_KENNZAHLEN)}
            formeln = {
                "BankZufriedenheit": tb("BankZufriedenheit"),
                "BeratungZufriedenheit": tb("BeratungZufriedenheit"),
                "ServiceQ": f"({'+'.join(tb(f) for f in kz.SERVICE_ITEMS)})/{len(kz.SERVICE_ITEMS)}",
                "BeratungsQ": f"({'+'.join(tb(f) for f in kz.BERATUNG_ITEMS)})/{len(kz.BERATUNG_ITEMS)}",
                "GesamtZF": "({})/4".format("+".join(zellen[x] for x in ("BankZufriedenheit", "BeratungZufriedenheit", "BeratungsQ", "ServiceQ"))),
            }
            for f in ("BankWeiterempfehlung", "BeratungWeiterempfehlung"):
                formeln[f] = f"({wf.summe(f + '_pro', 'F2', ('kst', a))}-{wf.summe(f + '_det', 'F2', ('kst', a))})/{n}*100"
            for j, name in enumerate(self.KST_KENNZAHLEN):
                if kk is None or not gueltig:
                    wert = ""
                elif name in ("BankWeiterempfehlung", "BeratungWeiterempfehlung"):
                    wert = kk["NPS_Bank" if name == "BankWeiterempfehlung" else "NPS_Beratung"]["nps"]
                else:
                    wert = kk[name]
                ws.write_formula(r, 2 + j, f'=IF({n}<Mind,"",{formeln[name]})', None, wert)
            g = xl_rowcol_to_cell(r, 6)
            ws.write_formula(r, 9, f'=IF({g}="","",{g}+ROW()*0.000000001)', None, "")

        letzte = r0 + len(self.ksts)
        self.kst_bereich = lambda j: f"Rechnung!${xl_col_to_name(2 + j)}${r0 + 2}:${xl_col_to_name(2 + j)}${letzte + 1}"
        self.kst_namen = f"Rechnung!$A${r0 + 2}:$A${letzte + 1}"
        self.kst_rang = f"Rechnung!$J${r0 + 2}:$J${letzte + 1}"

        self.kst_stat_zeile = letzte + 3
        ws.write(self.kst_stat_zeile, 0, "Min KST")
        ws.write(self.kst_stat_zeile + 1, 0, "Max KST")
        gueltige = [x for x in self.ksts if sum(1 for r in self.rows if r["KST"] == x) >= self.cfg.mind_anzahl]
        stat = {}
        if gueltige:
            _, stat = kz.statistik(kz.gruppiere([r for r in self.rows if r["KST"] in gueltige], "KST"), self.cfg.mind_anzahl)
        for j, name in enumerate(self.KST_KENNZAHLEN):
            rng = self.kst_bereich(j).replace("Rechnung!", "")
            st = stat.get({"BankWeiterempfehlung": "NPS_Bank", "BeratungWeiterempfehlung": "NPS_Beratung"}.get(name, name)) if stat else None
            for off, fn, key in ((0, "MIN", "min"), (1, "MAX", "max")):
                ws.write_formula(self.kst_stat_zeile + off, 2 + j,
                                 f'=IF(COUNT({rng})=0,"",{fn}({rng}))',
                                 None, st[key] if st else "")

    def kst_stat(self, name, art):
        j = self.KST_KENNZAHLEN.index(name)
        return f"Rechnung!${xl_col_to_name(2 + j)}${self.kst_stat_zeile + 1 + (0 if art == 'min' else 1)}"

    # ---- Monate ----------------------------------------------------------------------------------
    def _schreibe_monate(self):
        ws = self.ws
        r0 = self.kst_stat_zeile + 5
        self.monat_start = r0
        ws.write(r0, 0, "Monat")
        ws.write(r0, 1, "Befragte BLZ-Blatt")
        ws.write(r0, 2, "Befragte KST-Blatt")
        ws.write(r0, 3, "Jahr")
        ws.write(r0, 4, "Monat")
        ws.write(r0, 5, "Achse KST-Blatt Jahr")  # zweistufige Achse (Jahr | Monat), folgt der Auswahl im Filter
        ws.write(r0, 6, "Achse KST-Blatt Monat")
        ws.write(r0, 7, "JJJJMM")
        von = self.wf.zeit_ref("K", "von_num")
        erste_ym = f"${xl_col_to_name(7)}${r0 + 2}:${xl_col_to_name(7)}${r0 + 1 + len(self.monate)}"
        self.monat_anf = xl_rowcol_to_cell(r0, 9, row_abs=True, col_abs=True)  # Anzahl Monate vor dem Zeitraum
        self.monat_anz = xl_rowcol_to_cell(r0, 10, row_abs=True, col_abs=True)  # Anzahl Monate im Zeitraum (mind. 1)
        ws.write(r0, 8, "vor Zeitraum | im Zeitraum")
        ws.write_formula(r0, 9, f'=IF({von}=0,0,COUNTIF({erste_ym},"<"&{von}))', None, 0)
        ws.write_formula(r0, 10, f'=MAX(1,COUNTIF({erste_ym},"<="&{self.wf.zeit_ref("K", "bis_num")})-{self.monat_anf})', None,
                         len(self.monate))
        for i, m_str in enumerate(self.monate):
            r = r0 + 1 + i
            j, mo = int(m_str[:4]), int(m_str[5:])
            blz_n = sum(1 for x in self.rows if x["Kontaktdatum"].year == j and x["Kontaktdatum"].month == mo)
            ws.write_string(r, 0, m_str)
            ws.write_number(r, 1, blz_n)
            # Verlauf der Befragten im Dashboard KST: unter der Mindestanzahl der Auswahl ebenfalls leer (#NV)
            ws.write_formula(r, 2, f"=IF($C${self.zeile['n'] + 1}<Mind,NA()," + self.wf.summe("n", "F1", ("ym", xl_rowcol_to_cell(r, 0, col_abs=True))) + ")",
                             None, blz_n)
            ws.write_string(r, 3, m_str[:4] if i == 0 or m_str.endswith("-01") else "")
            ws.write_string(r, 4, MONAT_KURZ[int(m_str[5:]) - 1])
            # Jahr beim ersten gezeigten Monat und im Jänner
            ws.write_formula(r, 5, f'=IF(OR({i}={self.monat_anf},{mo}=1),"{j}","")', None, str(j) if i == 0 or mo == 1 else "")
            ws.write_string(r, 6, MONAT_KURZ[mo - 1])
            ws.write_number(r, 7, j * 100 + mo)
        self.monat_ende = r0 + len(self.monate)
        self._tacho_nr = 0
        self._diag = self.monat_ende + 10

    def reserviere(self, n):
        r = self._diag
        self._diag += n + 1
        return r

    def tacho_zellen(self, ref_nps, wert_nps):
        zeile, spalte = self.monat_ende + 4, 6 + self._tacho_nr
        self._tacho_nr += 1
        # Vier Teile im sichtbaren Halbkreis, damit bei 0 immer eine Trennlinie sitzt (wie im bisherigen Bericht):
        # -100 bis min(Wert, 0) blau, bis 0 grau, 0 bis max(Wert, 0) blau, Rest bis 100 grau; dahinter der unsichtbare Halbkreis
        anteil = (wert_nps + 100) / 200
        a = f"(({ref_nps}+100)/200)"
        teile = [(f"=MIN({a},0.5)", min(anteil, 0.5)), (f"=0.5-MIN({a},0.5)", 0.5 - min(anteil, 0.5)),
                 (f"=MAX({a},0.5)-0.5", max(anteil, 0.5) - 0.5), (f"=1-MAX({a},0.5)", 1 - max(anteil, 0.5))]
        for i, (formel, wert) in enumerate(teile):
            self.ws.write_formula(zeile + i, spalte, formel, None, wert)
        self.ws.write_number(zeile + 4, spalte, 1)
        return zeile, spalte


class Bericht:
    def __init__(self, ctx, oe, cfg, ziel: Path):
        self.ctx, self.oe, self.cfg, self.ziel = ctx, oe, cfg, Path(ziel)
        self.rows = sorted(ctx["rows"], key=lambda r: r["Befragungsdatum"])
        self.name = ctx["name"]
        self.blz = ctx["id"]
        self.bank = self.name.split(" ", 1)[1]
        self.ksts = sorted({r["KST"] for r in self.rows if r["KST"] is not None})

    def schreibe(self):
        self.ziel.parent.mkdir(parents=True, exist_ok=True)
        wb = xlsxwriter.Workbook(str(self.ziel), {"use_future_functions": True, "default_date_format": "dd.mm.yyyy"})
        wb.set_properties({"title": f"Beratungsqualität {self.name}", "author": "QC-Pipeline", "created": datetime(2000, 1, 1)})
        self.wb, self.F = wb, Formate(wb)
        stats = {
            "typen": sorted(steuerung.kundentypen()), "alter": [g for _, g in sorted(steuerung.altersgruppen())],
            "geschlechter": sorted({r["Geschlecht"] for r in self.rows if r["Geschlecht"]}),
            "monate": self._monate(),
        }
        self.stats = stats

        ws_blz = wb.add_worksheet("Dashboard BLZ")
        ws_kst = wb.add_worksheet("Dashboard KST")
        ws_tr = wb.add_worksheet("Trends")
        ws_trk = wb.add_worksheet("Trends KST")
        ws_trk.set_zoom(90)  # Filterleiste rechts ganz sichtbar (seit 06.12.2026, Wunsch Dennis; vorher 100 %)
        ws_t1 = wb.add_worksheet("Texte Bank Detraktoren")
        ws_t2 = wb.add_worksheet("Texte Beratung Detraktoren")
        ws_t3 = wb.add_worksheet("Texte Anmerkungen")
        ws_rc = wb.add_worksheet("Rechnung")
        ws_dt = wb.add_worksheet("Daten")
        ws_trr = wb.add_worksheet("Trend Rechnung")
        ws_trkr = wb.add_worksheet("Trend KST Rechnung")
        for blatt, farbe in ((ws_blz, TAB_BLZ), (ws_tr, TAB_BLZ), (ws_kst, TAB_KST), (ws_trk, TAB_KST)):
            blatt.set_tab_color(farbe)

        self.wf = Wuerfel(wb, ws_dt, self.rows, self.ksts, stats)
        self.rc = Rechnung(wb, ws_rc, self.rows, self.ksts, self.cfg, stats, self.wf)
        zeichne(self, ws_blz, "B")
        zeichne(self, ws_kst, "K")
        Trend(self, ws_tr, ws_trr)
        TrendKST(self, ws_trk, ws_trkr)
        self._texte(ws_t1, kt.FRAGE_TEXT_BANK,
                    " (Antwort 0-6 bei Weiterempfehlung Bank)", "TextBank", "BankWeiterempfehlung", True)
        self._texte(ws_t2, kt.FRAGE_TEXT_BERATUNG,
                    " (Antwort 0-6 bei Weiterempfehlung Beratung)", "TextBeratung", "BeratungWeiterempfehlung", True)
        self._texte(ws_t3, kt.FRAGE_TEXT_VORSCHLAG,
                    "", "TextVorschlag", None, False)
        ws_rc.hide()
        ws_dt.hide()
        ws_trr.hide()
        ws_trkr.hide()
        # nur EIN Blatt aktivieren: jedes activate() markiert sein Blatt als ausgewählt; zwei ausgewählte Blätter
        # öffnet Excel als Gruppe, und in gruppierten Blättern lassen sich die Filter-Häkchen nicht anklicken
        ws_blz.activate()
        ws_blz.set_first_sheet()
        # Makro „Filter zurücksetzen“: je Blatt ein leeres Dokumentmodul mit dem Codenamen Sheet1, Sheet2, ...
        codenamen = []
        for i, blatt in enumerate(wb.worksheets(), start=1):
            blatt.set_vba_name(f"Sheet{i}")
            codenamen.append(f"Sheet{i}")
        fd, vba_datei = tempfile.mkstemp(suffix=".bin", prefix="qc_vba_")
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(vba.vba_projekt(codenamen))
            wb.add_vba_project(vba_datei)
            with warnings.catch_warnings():  # Grafiken nutzen benannte Bereiche; xlsxwriter meldet dafür "Invalid cell reference"
                warnings.filterwarnings("ignore", message="Invalid cell reference", category=UserWarning)
                wb.close()
        finally:
            os.unlink(vba_datei)
        return self.ziel

    def _monate(self):
        erste = min(self.rows, key=lambda r: r["Kontaktdatum"])["Kontaktdatum"]
        j, m = erste.year, erste.month
        ende = self.cfg.jahr_monat
        out = []
        while (j, m) <= ende:
            out.append(f"{j}-{m:02d}")
            j, m = (j + 1, 1) if m == 12 else (j, m + 1)
        return out

    # ---- Texte -----------------------------------------------------------------------------------
    def _texte(self, ws, frage, zusatz, feld, nps_feld, nur_detraktoren):
        F = self.F
        navy = dict(bg_color="#21527A", font_color="white")
        ws.hide_gridlines(2)
        ws.set_tab_color(TAB_TEXTE)
        # links eine schmale weiße Randspalte (seit 05.12.2026, vorher begann alles direkt am Fensterrand); Monat in B, Text in C
        ws.set_column_pixels(0, 0, 18)
        ws.set_column(1, 1, 14)
        ws.set_column(2, 2, 120)
        # Frage in Zeile 3 über B:C verbunden und umbrochen: eine lange Frage (Anmerkungen) lief sonst über das blaue Band
        # hinaus und stand als weiße Schrift auf weißem Grund
        zeichen = len(frage) + len(zusatz)
        # Titelzeile mit Abstand nach oben (38 statt 30 pt, Titel unten in der Zeile)
        for r, h in enumerate((38, 18, 20 if zeichen <= 130 else 32)):
            ws.set_row(r, h)
            if r < 2:
                ws.write_blank(r, 1, None, F(**navy))
                ws.write_blank(r, 2, None, F(**navy))
        # Titel im blauen Band über B:C (103 + 845 px); bei langem Banknamen kleinere Schrift, sonst liefe er als weiße
        # Schrift über das Band hinaus ins Weiße
        titel = f"BERATUNGSQUALITÄT {self.name}"
        groesse = next((g for g in (20, 19, 18, 17, 16, 15, 14, 13) if textbreite(titel, g) <= 103 + 845 - 6 - 12 - 9), 12)
        ws.write(0, 1, titel, F(**navy, font_size=groesse, valign="bottom", indent=1))
        alle = self.oe["rows"]
        # Zeitraum wie im bisherigen Bericht: ganzer Befragungszeitraum (wie in den Eckdaten), auch wenn Freitexte erst ab texte_ab stehen
        d0 = min(x["Befragungsdatum"] for x in alle)
        d1 = max(x["Befragungsdatum"] for x in alle)
        ws.write(1, 1, f"TEXTANTWORTEN {d0:%d.%m.%Y} - {d1:%d.%m.%Y} (OHNE DUPLIKATE)", F(**navy, font_size=11, valign="vcenter", indent=1))
        kopf3 = F(**navy, font_size=11, valign="vcenter", text_wrap=True, indent=1)
        ws.merge_range(2, 1, 2, 2, "", kopf3)
        if zusatz:
            ws.write_rich_string(2, 1, F(font_color="white", bold=True, font_size=11), frage,
                                 F(font_color="white", font_size=11), zusatz, kopf3)
        else:
            ws.write(2, 1, frage, F(**navy, bold=True, font_size=11, valign="vcenter", text_wrap=True, indent=1))
        bed = (lambda r: r[nps_feld] is not None and 0 <= r[nps_feld] <= 6) if nur_detraktoren else (lambda r: True)
        # Kommentare abwechselnd weiß und hellgrau hinterlegt (über B und C), damit bei vielen Kommentaren in einem Monat
        # sichtbar ist, wo einer endet und der nächste beginnt
        datum = [F(font_size=11, num_format="mmm. yyyy", valign="top", align="center", **g) for g in ({}, {"bg_color": "#EDEDED"})]
        text = [F(font_size=11, text_wrap=True, valign="top", **g) for g in ({}, {"bg_color": "#EDEDED"})]
        vorher = None
        for i, (d, t) in enumerate(_eintraege(self.rows, feld, bed, self.cfg.texte_ab), start=3):
            grau = (i - 3) % 2
            if (d.year, d.month) != vorher:  # Monat wie im bisherigen Bericht nur beim ersten Eintrag des Monats
                ws.write_number(i, 1, _serial(d), datum[grau])
                vorher = (d.year, d.month)
            elif grau:
                ws.write_blank(i, 1, None, datum[grau])
            ws.write_string(i, 2, t, text[grau])
        ws.set_landscape()
        ws.set_paper(9)
        ws.fit_to_pages(1, 0)
        ws.set_header('&C&"Arial"&8&F')  # Dateiname in der Kopfzeile wie bisher
        # Normalansicht beim Öffnen (seit 05.12.2026; vorher Seitenlayout wie im bisherigen Bericht). Druckeinstellungen
        # (quer, A4, eine Seite breit, Dateiname in der Kopfzeile) bleiben
        ws.repeat_rows(0, 2)


def schreibe_excel(ctx, oe, cfg, ziel: Path):
    """Schreibt den Excel-Bericht der Bank `ctx` (aus kz.berichtskontexte) nach `ziel`."""
    return Bericht(ctx, oe, cfg, ziel).schreibe()
