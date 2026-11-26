"""Filter für das Dashboard KST ohne Datenschnitte: verdichteter Datenwürfel und Häkchen-Leiste (nur xlsxwriter, keine Makros).

Datenschnitte (Slicer) kann xlsxwriter nicht schreiben. Stattdessen:

  - Blatt 'Daten' (versteckt): je Kombination aus Kontaktmonat, Geschlecht, Altersgruppe, Kundentyp und KST eine Zeile
    mit Zählwerten (Anzahl Befragte, Anzahl je Antwortcode, Promotoren/Passive/Detraktoren, Interviewdauer).
    Keine Einzelantworten, keine Texte. Alle Kennzahlen sind Anteile oder Mittelwerte und lassen sich deshalb für JEDE
    Auswahl exakt per SUMIFS aus diesen Zählwerten berechnen - es müssen keine Kombinationen vorberechnet werden.
  - Filterleiste rechts neben dem Dashboard KST (außerhalb des Druckbereichs):
      Zeitraum "von ... bis ..." als zwei Auswahllisten (Kontaktmonat, z. B. "Aug 2025"); leer = offen.
      Geschlecht, Altersgruppe, Kundentyp, KST: ein Häkchen je Wert (Excel 365), Mehrfachauswahl wie bei
      Datenschnitten; kein Häkchen in einer Gruppe = alle Werte dieser Gruppe.
  - Spalte F1 im Würfel: 1, wenn die Zeile zur ganzen Auswahl passt (Werte des Dashboard KST).
    Spalte F2: dieselbe Auswahl ohne KST-Filter (Vergleichswert der Bank, Min/Max KST und Top-3-Ranking).
"""
from collections import defaultdict
from datetime import date

from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import kennzahlen as kz

MONATE = ["Jän", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
KA = "k.A."
CODES = (4, 3, 2, 1)
NPS_FELDER = ("BankWeiterempfehlung", "BeratungWeiterempfehlung")
EXCEL_NULL = date(1899, 12, 30)

# Filterleiste: Spalten rechts neben dem Dashboard (Pixel). Rand | Häkchen | Wert | Häkchen | Wert | Rand
LEISTE_BREITEN = [22, 14, 26, 128, 26, 128, 14]
LEISTE_GRAU, LEISTE_KARTE, LEISTE_TEXT = "#E7EAEE", "#FFFFFF", "#0B2A45"
NAVY = "#21527A"


def _label(x):
    return KA if x in (None, "") else str(x)


def _serial(d):
    return (d - EXCEL_NULL).days


def _werteliste(vorgabe, beobachtet):
    """Vorgegebene Werte in ihrer Reihenfolge, danach zusätzlich beobachtete (z. B. k.A.)."""
    out = [str(v) for v in vorgabe]
    out += sorted(w for w in beobachtet if w not in out and w != KA)
    if KA in beobachtet and KA not in out:
        out.append(KA)
    return out


class Wuerfel:
    """Datenwürfel im Blatt 'Daten' plus Hilfstabelle für die Häkchen der Filterleiste."""

    def __init__(self, wb, ws, rows, ksts, stats):
        self.wb, self.ws, self.rows = wb, ws, rows
        beob = lambda feld: {_label(r[feld]) for r in rows}
        # Zeitraum: alle Kontaktmonate von der ersten Befragung bis zum Berichtsmonat (wie die Monatsgrafik)
        monate = sorted(set(stats.get("monate") or []) | {f"{r['Kontaktdatum'].year}-{r['Kontaktdatum'].month:02d}" for r in rows})
        self.zeit = [(f"{MONATE[int(m[5:]) - 1]} {m[:4]}", int(m[:4]) * 100 + int(m[5:])) for m in monate]
        # (Schlüssel, Titel, Werte, Wert je Zeile) - Dimensionen mit Häkchen
        self.dims = [
            ("geschlecht", "Geschlecht", _werteliste(stats["geschlechter"], beob("Geschlecht")), lambda r: _label(r["Geschlecht"])),
            ("alter", "Altersgruppe", _werteliste(stats["alter"], beob("Altersgruppe")), lambda r: _label(r["Altersgruppe"])),
            ("typ", "Kundentyp", _werteliste(stats["typen"], beob("KundenTyp")), lambda r: _label(r["KundenTyp"])),
            ("kst", "KST", _werteliste(ksts, beob("KST")), lambda r: _label(r["KST"])),
        ]
        self.titel = {k: t for k, t, _, _ in self.dims}
        self.werte = {k: w for k, _, w, _ in self.dims}
        self._spalten_festlegen()
        self._hilfstabelle_festlegen()
        self._schreibe_wuerfel()
        self._schreibe_hilfstabelle()

    # ---- Aufbau ----------------------------------------------------------------------------------
    def _spalten_festlegen(self):
        namen = ["ym", "ymz"]
        for k, *_ in self.dims:
            namen += [k, f"{k}_i"]
        namen += ["F2", "F1", "n"]
        for f in kz.TB_FELDER:
            namen += [f"{f}_{c}" for c in CODES]
        for f in NPS_FELDER:
            namen += [f"{f}_pro", f"{f}_pas", f"{f}_det"]
        namen += ["loi_sum", "loi_n", "dmin", "dmax"]
        self.spalte = {n: i for i, n in enumerate(namen)}

    def _gruppen(self):
        g = defaultdict(list)
        for r in self.rows:
            d = r["Kontaktdatum"]
            key = (f"{d.year}-{d.month:02d}",) + tuple(fn(r) for _, _, _, fn in self.dims)
            g[key].append(r)
        return sorted(g.items())

    def _hilfstabelle_festlegen(self):
        """Hilfstabelle rechts im Blatt 'Daten': je Dimension Wert | Häkchen (Spiegel der Filterleiste) | gewählt-Text."""
        c0 = len(self.spalte) + 2
        self.h_spalte = c0
        self.h = {}
        r = 1
        for k, _, werte, _ in self.dims:
            von, bis = r + 1, r + len(werte)
            self.h[k] = {
                "kopf": r,
                "zeilen": list(range(von, bis + 1)),
                "alle": xl_rowcol_to_cell(r, c0 + 1, row_abs=True, col_abs=True),
                "text": xl_rowcol_to_cell(r, c0 + 2, row_abs=True, col_abs=True),
                "chk": f"${xl_col_to_name(c0 + 1)}${von + 1}:${xl_col_to_name(c0 + 1)}${bis + 1}",
                "sel": f"${xl_col_to_name(c0 + 2)}${von + 1}:${xl_col_to_name(c0 + 2)}${bis + 1}",
            }
            r = bis + 2
        self.h_ende = r
        self.auswahl_text = f"Daten!{xl_rowcol_to_cell(r, c0 + 2, row_abs=True, col_abs=True)}"
        self.kst_text = f"Daten!{xl_rowcol_to_cell(r + 1, c0 + 2, row_abs=True, col_abs=True)}"
        # Zeitraum: Zeile "von" und "bis" (Text aus der Auswahlliste | Zahl JJJJMM), Monatsliste in Spalten c0+4/c0+5
        zr = r + 3
        a = lambda rr, cc: xl_rowcol_to_cell(rr, cc, row_abs=True, col_abs=True)
        n = len(self.zeit)
        self.z = {
            "kopf": zr, "von_zeile": zr + 1, "bis_zeile": zr + 2,
            "von_txt": a(zr + 1, c0 + 1), "bis_txt": a(zr + 2, c0 + 1),
            "von_num": a(zr + 1, c0 + 2), "bis_num": a(zr + 2, c0 + 2),
            "text": a(zr, c0 + 2), "alle": a(zr, c0 + 1),
            "liste": f"${xl_col_to_name(c0 + 4)}$2:${xl_col_to_name(c0 + 4)}${n + 1}",
            "nums": f"${xl_col_to_name(c0 + 5)}$2:${xl_col_to_name(c0 + 5)}${n + 1}",
        }

    def _schreibe_wuerfel(self):
        ws, sp = self.ws, self.spalte
        for n, c in sp.items():
            ws.write_string(0, c, n)
        idx = {k: {w: i + 1 for i, w in enumerate(werte)} for k, _, werte, _ in self.dims}
        gruppen = self._gruppen()
        self.letzte = len(gruppen)  # letzte Datenzeile (0-basiert)
        for i, (key, rs) in enumerate(gruppen, start=1):
            ws.write_string(i, sp["ym"], key[0])
            ws.write_number(i, sp["ymz"], int(key[0][:4]) * 100 + int(key[0][5:]))
            for (k, *_), wert in zip(self.dims, key[1:]):
                ws.write_string(i, sp[k], wert)
                ws.write_number(i, sp[f"{k}_i"], idx[k][wert])
            teile = []
            for k, *_ in self.dims:
                h = self.h[k]
                teil = f"OR({h['alle']},INDEX({h['chk']},{xl_rowcol_to_cell(i, sp[k + '_i'])}))"
                if k != "kst":
                    teile.append(teil)
                else:
                    kst_teil = teil
            ymz = xl_rowcol_to_cell(i, sp["ymz"])
            teile.insert(0, f"{ymz}>={self.z['von_num']},{ymz}<={self.z['bis_num']}")
            f2 = xl_rowcol_to_cell(i, sp["F2"])
            ws.write_formula(i, sp["F2"], f"=IF(AND({','.join(teile)}),1,0)", None, 1)
            ws.write_formula(i, sp["F1"], f"=IF(AND({f2}=1,{kst_teil}),1,0)", None, 1)
            ws.write_number(i, sp["n"], len(rs))
            for f in kz.TB_FELDER:
                for c in CODES:
                    ws.write_number(i, sp[f"{f}_{c}"], sum(1 for r in rs if r[f] == c))
            for f in NPS_FELDER:
                ws.write_number(i, sp[f"{f}_pro"], sum(1 for r in rs if r[f] is not None and 9 <= r[f] <= 10))
                ws.write_number(i, sp[f"{f}_pas"], sum(1 for r in rs if r[f] is not None and 7 <= r[f] <= 8))
                ws.write_number(i, sp[f"{f}_det"], sum(1 for r in rs if r[f] is not None and 0 <= r[f] <= 6))
            loi = [r["LoI"] for r in rs if r["LoI"] is not None and 0 <= r["LoI"] <= 600]
            ws.write_number(i, sp["loi_sum"], sum(loi))
            ws.write_number(i, sp["loi_n"], len(loi))
            ws.write_number(i, sp["dmin"], _serial(min(r["Befragungsdatum"] for r in rs)))
            ws.write_number(i, sp["dmax"], _serial(max(r["Befragungsdatum"] for r in rs)))

    def _schreibe_hilfstabelle(self):
        ws, c0 = self.ws, self.h_spalte
        ws.write_row(0, c0, ["Filter", "Häkchen / alle", "gewählt"])
        # Zeitraum
        z = self.z
        ws.write_row(0, c0 + 4, ["Monat (Liste)", "JJJJMM"])
        for i, (txt, num) in enumerate(self.zeit, start=1):
            ws.write_string(i, c0 + 4, txt)
            ws.write_number(i, c0 + 5, num)
        ws.write_string(z["kopf"], c0, "Zeitraum (offen?)")
        ws.write_formula(z["kopf"], c0 + 1, f'=AND({z["von_txt"]}="",{z["bis_txt"]}="")', None, True)
        ws.write_formula(z["kopf"], c0 + 2,
                         f'=IF({z["alle"]},"",IF({z["bis_txt"]}="","ZEITRAUM ab "&{z["von_txt"]},'
                         f'IF({z["von_txt"]}="","ZEITRAUM bis "&{z["bis_txt"]},"ZEITRAUM "&{z["von_txt"]}&" - "&{z["bis_txt"]})))',
                         None, "")
        for zeile, txt, num, leer in (("von_zeile", "von_txt", "von_num", 0), ("bis_zeile", "bis_txt", "bis_num", 999999)):
            ws.write_string(z[zeile], c0, zeile[:3])
            ws.write_string(z[zeile], c0 + 1, "")  # wird von filterleiste() durch den Verweis auf die Auswahlliste ersetzt
            ws.write_formula(z[zeile], c0 + 2,
                             f'=IF({z[txt]}="",{leer},IFERROR(INDEX({z["nums"]},MATCH({z[txt]},{z["liste"]},0)),{leer}))',
                             None, leer)
        teile = [z["text"]]
        for k, titel, werte, _ in self.dims:
            h = self.h[k]
            ws.write_string(h["kopf"], c0, f"{titel} (alle?)")
            ws.write_formula(h["kopf"], c0 + 1, f"=COUNTIF({h['chk']},TRUE)=0", None, True)
            ws.write_formula(h["kopf"], c0 + 2, f'=IF({h["alle"]},"",UPPER("{titel}")&" "&TEXTJOIN(", ",TRUE,{h["sel"]}))', None, "")
            for r, w in zip(h["zeilen"], werte):
                ws.write_string(r, c0, w)
                ws.write_boolean(r, c0 + 1, False)  # wird von filterleiste() durch den Verweis auf das Häkchen ersetzt
                chk = xl_rowcol_to_cell(r, c0 + 1)
                ws.write_formula(r, c0 + 2, f'=IF({chk},{xl_rowcol_to_cell(r, c0)},"")', None, "")
            teile.append(h["text"])
        r = self.h_ende
        ws.write_string(r, c0, "Auswahl")
        ws.write_formula(r, c0 + 2, f'=TEXTJOIN("  |  ",TRUE,{",".join(teile)})', None, "")
        hk = self.h["kst"]
        ws.write_string(r + 1, c0, "KST-Text")
        ws.write_formula(r + 1, c0 + 2, f'=IF({hk["alle"]},"ALLE KST","KST "&TEXTJOIN(", ",TRUE,{hk["sel"]}))', None, "ALLE KST")

    # ---- Formel-Bausteine ------------------------------------------------------------------------
    def bereich(self, name):
        c = xl_col_to_name(self.spalte[name])
        return f"Daten!${c}$2:${c}${self.letzte + 1}"

    def summe(self, name, flag, *kriterien):
        """SUMIFS über den Würfel für die Auswahl `flag` ('F1' oder 'F2'), optional mit weiteren (Spalte, Kriterium)."""
        extra = "".join(f",{self.bereich(s)},{k}" for s, k in kriterien)
        return f"SUMIFS({self.bereich(name)},{self.bereich(flag)},1{extra})"

    def extrem(self, fn, name, flag):
        return f"{fn}({self.bereich(name)},{self.bereich(flag)},1)"

    def kst_cached(self):
        return "ALLE KST"

    # ---- Filterleiste ----------------------------------------------------------------------------
    def filterleiste(self, ws, F, c0, r0, n_ref, mind_ref, vorwahl=()):
        """Zeichnet die Häkchen-Leiste ab Spalte c0 auf `ws` und verbindet sie mit der Hilfstabelle.

        Zeilen des Dashboards mit kleiner oder ausgeblendeter Höhe werden übersprungen.
        `vorwahl`: {(Dimension, Wert)}, die beim Öffnen schon angehakt sind (Standard: keine = alle).
        """
        for i, w in enumerate(LEISTE_BREITEN):
            ws.set_column_pixels(c0 + i, c0 + i, w, F(bg_color=LEISTE_GRAU))
        hoehe = lambda r: ws.row_sizes.get(r, [ws.default_row_height, False])
        frei = (r for r in range(r0, 10000) if hoehe(r)[0] >= 13 and not hoehe(r)[1])
        cc, cl = c0 + 2, c0 + 3  # erste Häkchen-/Wertspalte
        grau = dict(bg_color=LEISTE_GRAU)
        karte = dict(bg_color=LEISTE_KARTE)

        r = next(frei)
        ws.write(r, c0 + 1, "FILTER", F(**grau, bold=True, font_size=12, font_color=LEISTE_TEXT, valign="vcenter"))
        r = next(frei)
        ws.write(r, c0 + 1, "Zeitraum leer = alle Monate | kein Häkchen in einer Gruppe = alle",
                 F(**grau, font_size=8, italic=True, font_color="#555555", valign="vcenter"))
        r = next(frei)
        ws.write_formula(r, c0 + 1, f'="Auswahl: "&{n_ref}&" Befragte"&IF({n_ref}<{mind_ref},"  (unter Mindestanzahl)","")',
                         F(**grau, font_size=10, bold=True, font_color=NAVY, valign="vcenter"), "")
        next(frei)

        chk_fmt = F(**karte, align="center", valign="vcenter")
        wert_fmt = F(**karte, font_size=9, font_color=LEISTE_TEXT, valign="vcenter", indent=1)
        gewaehlt = self.wb.add_format({"bg_color": NAVY, "font_color": "#FFFFFF", "bold": True})
        rand = dict(top=1, top_color="#C9CED6")

        # ---- Zeitraum: zwei Auswahllisten "von" und "bis"
        z = self.z
        r = next(frei)
        start = r
        for c in range(c0 + 1, c0 + 6):
            ws.write_blank(r, c, None, F(**karte, **rand))
        ws.write(r, c0 + 2, "Zeitraum (Kontaktmonat)", F(**karte, **rand, bold=True, font_size=10, font_color=LEISTE_TEXT, valign="vcenter"))
        ws.write_formula(r, c0 + 5, f'=IF(Daten!{z["alle"]},"alle",IF(Daten!{z["von_num"]}>Daten!{z["bis_num"]},"von nach bis!","gefiltert"))',
                         F(**karte, **rand, font_size=8, italic=True, font_color="#777777", align="right", valign="vcenter"), "alle")
        r = next(frei)
        feld = F(bg_color="#FFFFFF", font_size=10, bold=True, font_color=NAVY, valign="vcenter", indent=1,
                 border=1, border_color="#8A96A8")
        vor = {d: w for d, w in vorwahl if d in ("von", "bis")}
        for name, (lc, fc), zeile in (("von", (cc, cl), "von_zeile"), ("bis", (cc + 2, cl + 2), "bis_zeile")):
            ws.write(r, lc, name, F(**karte, font_size=9, font_color=LEISTE_TEXT, valign="vcenter", align="right"))
            if name in vor:
                ws.write_string(r, fc, vor[name], feld)
            else:
                ws.write_blank(r, fc, None, feld)
            ws.data_validation(r, fc, r, fc, {
                "validate": "list", "source": f"=Daten!{z['liste']}", "ignore_blank": True,
                "input_title": f"Zeitraum {name}", "input_message": "Monat wählen; Feld leeren (Entf) = offen",
                "error_title": "Zeitraum", "error_message": "Bitte einen Monat aus der Liste wählen."})
            zelle = xl_rowcol_to_cell(r, fc, row_abs=True, col_abs=True)
            self.ws.write_formula(z[zeile], self.h_spalte + 1, f"='{ws.get_name()}'!{zelle}&\"\"", None, vor.get(name, ""))
        ws.write_blank(r, c0 + 1, None, F(**karte))
        belegt = {r}
        r = next(frei)
        for c in range(c0 + 1, c0 + 6):
            ws.write_blank(r, c, None, F(**karte, bottom=1, bottom_color="#C9CED6"))
        for rr in range(start + 1, r):
            if rr not in belegt:
                for c in range(c0 + 1, c0 + 6):
                    ws.write_blank(rr, c, None, F(**karte))
        next(frei)

        # ---- Häkchen-Gruppen
        for k, titel, werte, _ in self.dims:
            h = self.h[k]
            r = next(frei)
            belegt, start = set(), r
            for c in range(c0 + 1, c0 + 6):
                ws.write_blank(r, c, None, F(**karte, top=1, top_color="#C9CED6"))
            ws.write(r, c0 + 2, titel, F(**karte, bold=True, font_size=10, font_color=LEISTE_TEXT, valign="vcenter",
                                          top=1, top_color="#C9CED6"))
            ws.write_formula(r, c0 + 5, f'=IF(Daten!{h["alle"]},"alle","gefiltert")',
                             F(**karte, font_size=8, italic=True, font_color="#777777", align="right", valign="vcenter",
                               top=1, top_color="#C9CED6"), "alle")
            for i in range(0, len(werte), 2):
                r = next(frei)
                belegt.add(r)
                ws.write_blank(r, c0 + 1, None, F(**karte))
                for j, (dc, dl) in enumerate(((cc, cl), (cc + 2, cl + 2))):
                    if i + j >= len(werte):
                        ws.write_blank(r, dc, None, F(**karte))
                        ws.write_blank(r, dl, None, F(**karte))
                        continue
                    an = (k, werte[i + j]) in vorwahl
                    ws.insert_checkbox(r, dc, an, chk_fmt)
                    ws.write_string(r, dl, werte[i + j], wert_fmt)
                    zelle = xl_rowcol_to_cell(r, dc, row_abs=True, col_abs=True)
                    ws.conditional_format(r, dl, r, dl, {"type": "formula", "criteria": f"={zelle}=TRUE", "format": gewaehlt})
                    hz = h["zeilen"][i + j]
                    self.ws.write_formula(hz, self.h_spalte + 1, f"='{ws.get_name()}'!{zelle}", None, an)
            r = next(frei)
            for c in range(c0 + 1, c0 + 6):
                ws.write_blank(r, c, None, F(**karte, bottom=1, bottom_color="#C9CED6"))
            # übersprungene (sehr niedrige) Dashboard-Zeilen innerhalb der Karte weiß füllen, sonst entstehen graue Streifen
            for rr in range(start + 1, r):
                if rr not in belegt:
                    for c in range(c0 + 1, c0 + 6):
                        ws.write_blank(rr, c, None, F(**karte))
            next(frei)
