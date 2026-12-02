"""Filter für das Dashboard KST und den Reiter Trends KST ohne Datenschnitte: verdichteter Datenwürfel und Häkchen-Leisten.

Datenschnitte (Slicer) kann xlsxwriter nicht schreiben. Stattdessen:

  - Blatt 'Daten' (versteckt): je Kombination aus Kontaktmonat, Geschlecht, Altersgruppe, Kundentyp und KST eine Zeile
    mit Zählwerten (Anzahl Befragte, Anzahl je Antwortcode, Promotoren/Passive/Detraktoren, Interviewdauer).
    Keine Einzelantworten, keine Texte. Alle Kennzahlen sind Anteile oder Mittelwerte und lassen sich deshalb für JEDE
    Auswahl exakt per SUMIFS aus diesen Zählwerten berechnen - es müssen keine Kombinationen vorberechnet werden.
  - Zwei unabhängige Filterleisten (Auswahl-Sätze), jeweils rechts neben dem Blatt (außerhalb des Druckbereichs):
      Satz K (Dashboard KST, auch Reiter Trends): Zeitraum, Geschlecht, Altersgruppe, Kundentyp, KST.
      Satz T (Reiter Trends KST): Zeitraum und KST.
    Zeitraum "von ... bis ..." als zwei Auswahllisten (Kontaktmonat, z. B. "Aug 2025"); leer = offen.
    Je Wert ein Häkchen (Excel 365), Mehrfachauswahl wie bei Datenschnitten; kein Häkchen in einer Gruppe = alle Werte.
  - Knopf "Filter zurücksetzen" je Leiste: startet das Makro aus qc/vba.py, das die Zellen der blattbezogenen Namen
    FilterHaken (alle Häkchen) und FilterZeit (von/bis) leert.
  - Spalten im Würfel: F1 = 1, wenn die Zeile zur ganzen Auswahl K passt (Werte des Dashboard KST und der Trends);
    F2 = dieselbe Auswahl ohne KST-Filter (Vergleichswert der Bank, Min/Max KST und Top-3-Ranking);
    F3 = Auswahl T (Trends KST).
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


FUSS_TITEL = {"geschlecht": "GESCHLECHT", "alter": "ALTER", "typ": "KUNDENTYP"}  # wie im bisherigen Bericht
MAX_KST_TITEL = 15  # bis zu so vielen KST stehen ohne Häkchen alle im Titel, sonst "ALLE KST"


def _gross(w):
    """Erster Buchstabe groß ("männlich" -> "Männlich"), wie in der Fußzeile des bisherigen Berichts."""
    return w[:1].upper() + w[1:]


def _formeltext(w):
    """Text als Zeichenkette in einer Excel-Formel: Anführungszeichen verdoppeln."""
    return str(w).replace('"', '""')


def _werteliste(vorgabe, beobachtet):
    """Vorgegebene Werte in ihrer Reihenfolge, danach zusätzlich beobachtete (z. B. k.A.)."""
    out = [str(v) for v in vorgabe]
    out += sorted(w for w in beobachtet if w not in out and w != KA)
    if KA in beobachtet and KA not in out:
        out.append(KA)
    return out


class Wuerfel:
    """Datenwürfel im Blatt 'Daten' plus Hilfstabellen für die Häkchen der Filterleisten (Sätze K und T)."""

    # Satz: (Flag-Spalte im Würfel, Dimensionen mit Häkchen; None = alle)
    SAETZE = {"K": ("F1", None), "T": ("F3", ("kst",))}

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
        namen += ["F2", "F1", "F3", "n"]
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
        """Hilfstabellen rechts im Blatt 'Daten', je Satz 3 Spalten: Wert | Häkchen (Spiegel der Filterleiste) | gewählt-Text.

        Die Monatsliste für die Zeitraum-Auswahl steht einmal (Spalten c0+4/c0+5) und gilt für beide Sätze.
        """
        c0 = len(self.spalte) + 2
        n = len(self.zeit)
        self.liste = f"${xl_col_to_name(c0 + 4)}$2:${xl_col_to_name(c0 + 4)}${n + 1}"
        self.nums = f"${xl_col_to_name(c0 + 5)}$2:${xl_col_to_name(c0 + 5)}${n + 1}"
        self.S = {}
        for i, (satz, (flag, keys)) in enumerate(self.SAETZE.items()):
            self.S[satz] = self._satz_festlegen(c0 + i * 7, flag, keys)
        k = self.S["K"]  # bisherige Namen für Satz K
        self.h_spalte, self.h, self.z, self.h_ende = k["c0"], k["h"], k["z"], k["ende"]
        self.auswahl_text, self.kst_text, self.fuss_text = k["auswahl_text"], k["kst_text"], k["fuss_text"]

    def _satz_festlegen(self, c0, flag, keys):
        a = lambda rr, cc: xl_rowcol_to_cell(rr, cc, row_abs=True, col_abs=True)
        h = {}
        r = 1
        for k, _, werte, _ in self.dims:
            if keys is not None and k not in keys:
                continue
            von, bis = r + 1, r + len(werte)
            h[k] = {
                "kopf": r,
                "zeilen": list(range(von, bis + 1)),
                "alle": a(r, c0 + 1),
                "text": a(r, c0 + 2),
                "chk": f"${xl_col_to_name(c0 + 1)}${von + 1}:${xl_col_to_name(c0 + 1)}${bis + 1}",
                "sel": f"${xl_col_to_name(c0 + 2)}${von + 1}:${xl_col_to_name(c0 + 2)}${bis + 1}",
            }
            r = bis + 2
        # Zeitraum: Zeile "von" und "bis" (Text aus der Auswahlliste | Zahl JJJJMM)
        zr = r + 3
        z = {
            "kopf": zr, "von_zeile": zr + 1, "bis_zeile": zr + 2,
            "von_txt": a(zr + 1, c0 + 1), "bis_txt": a(zr + 2, c0 + 1),
            "von_num": a(zr + 1, c0 + 2), "bis_num": a(zr + 2, c0 + 2),
            "text": a(zr, c0 + 2), "alle": a(zr, c0 + 1),
            "liste": self.liste, "nums": self.nums,
        }
        return {"c0": c0, "flag": flag, "keys": [k for k in h], "h": h, "z": z, "ende": r,
                "auswahl_text": f"Daten!{a(r, c0 + 2)}", "kst_text": f"Daten!{a(r + 1, c0 + 2)}",
                "fuss_text": f"Daten!{a(r + 2, c0 + 2)}"}

    def _zeile_passt(self, i, satz, ohne=()):
        """AND-Bedingung, ob Würfelzeile i zur Auswahl des Satzes passt (Dimensionen in `ohne` nicht geprüft)."""
        sp, S = self.spalte, self.S[satz]
        ymz = xl_rowcol_to_cell(i, sp["ymz"])
        teile = [f"{ymz}>={S['z']['von_num']}", f"{ymz}<={S['z']['bis_num']}"]
        for k in S["keys"]:
            if k in ohne:
                continue
            hk = S["h"][k]
            teile.append(f"OR({hk['alle']},INDEX({hk['chk']},{xl_rowcol_to_cell(i, sp[k + '_i'])}))")
        return f"AND({','.join(teile)})"

    def _schreibe_wuerfel(self):
        ws, sp = self.ws, self.spalte
        for n, c in sp.items():
            ws.write_string(0, c, n)
        idx = {k: {w: i + 1 for i, w in enumerate(werte)} for k, _, werte, _ in self.dims}
        gruppen = self._gruppen()
        self.letzte = len(gruppen)  # letzte Datenzeile (0-basiert)
        kst_k = self.S["K"]["h"]["kst"]
        for i, (key, rs) in enumerate(gruppen, start=1):
            ws.write_string(i, sp["ym"], key[0])
            ws.write_number(i, sp["ymz"], int(key[0][:4]) * 100 + int(key[0][5:]))
            for (k, *_), wert in zip(self.dims, key[1:]):
                ws.write_string(i, sp[k], wert)
                ws.write_number(i, sp[f"{k}_i"], idx[k][wert])
            f2 = xl_rowcol_to_cell(i, sp["F2"])
            kst_teil = f"OR({kst_k['alle']},INDEX({kst_k['chk']},{xl_rowcol_to_cell(i, sp['kst_i'])}))"
            ws.write_formula(i, sp["F2"], f"=IF({self._zeile_passt(i, 'K', ohne=('kst',))},1,0)", None, 1)
            ws.write_formula(i, sp["F1"], f"=IF(AND({f2}=1,{kst_teil}),1,0)", None, 1)
            ws.write_formula(i, sp["F3"], f"=IF({self._zeile_passt(i, 'T')},1,0)", None, 1)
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
        ws = self.ws
        c_liste = self.S["K"]["c0"] + 4
        ws.write_row(0, c_liste, ["Monat (Liste)", "JJJJMM"])
        for i, (txt, num) in enumerate(self.zeit, start=1):
            ws.write_string(i, c_liste, txt)
            ws.write_number(i, c_liste + 1, num)
        for satz, S in self.S.items():
            self._schreibe_satz(satz, S)

    def _schreibe_satz(self, satz, S):
        ws, c0, z = self.ws, S["c0"], S["z"]
        ws.write_row(0, c0, [f"Filter {satz}", "Häkchen / alle", "gewählt"])
        ws.write_string(z["kopf"], c0, "Zeitraum (offen?)")
        ws.write_formula(z["kopf"], c0 + 1, f'=AND({z["von_txt"]}="",{z["bis_txt"]}="")', None, True)
        ws.write_formula(z["kopf"], c0 + 2,
                         f'=IF({z["alle"]},"",IF({z["bis_txt"]}="","ZEITRAUM ab "&{z["von_txt"]},'
                         f'IF({z["von_txt"]}="","ZEITRAUM bis "&{z["bis_txt"]},"ZEITRAUM "&{z["von_txt"]}&" - "&{z["bis_txt"]})))',
                         None, "")
        for zeile, txt, leer in (("von_zeile", "von_txt", 0), ("bis_zeile", "bis_txt", 999999)):
            ws.write_string(z[zeile], c0, zeile[:3])
            ws.write_string(z[zeile], c0 + 1, "")  # wird von filterleiste() durch den Verweis auf die Auswahlliste ersetzt
            ws.write_formula(z[zeile], c0 + 2,
                             f'=IF({z[txt]}="",{leer},IFERROR(INDEX({z["nums"]},MATCH({z[txt]},{z["liste"]},0)),{leer}))',
                             None, leer)
        teile = [z["text"]]
        for k in S["keys"]:
            h, titel, werte = S["h"][k], self.titel[k], self.werte[k]
            ws.write_string(h["kopf"], c0, f"{titel} (alle?)")
            ws.write_formula(h["kopf"], c0 + 1, f"=COUNTIF({h['chk']},TRUE)=0", None, True)
            ws.write_formula(h["kopf"], c0 + 2, f'=IF({h["alle"]},"",UPPER("{titel}")&" "&TEXTJOIN(", ",TRUE,{h["sel"]}))', None, "")
            for r, w in zip(h["zeilen"], werte):
                ws.write_string(r, c0, w)
                ws.write_boolean(r, c0 + 1, False)  # wird von filterleiste() durch den Verweis auf das Häkchen ersetzt
                chk = xl_rowcol_to_cell(r, c0 + 1)
                ws.write_formula(r, c0 + 2, f'=IF({chk},{xl_rowcol_to_cell(r, c0)},"")', None, "")
            teile.append(h["text"])
        r = S["ende"]
        ws.write_string(r, c0, "Auswahl")
        ws.write_formula(r, c0 + 2, f'=TEXTJOIN("  |  ",TRUE,{",".join(teile)})', None, "")
        hk = S["h"]["kst"]
        ws.write_string(r + 1, c0, "KST-Text")
        ws.write_formula(r + 1, c0 + 2, f'=IF({hk["alle"]},"{_formeltext(self._alle_kst())}","KST "&TEXTJOIN(", ",TRUE,{hk["sel"]}))', None,
                         self._alle_kst())
        # Fußzeile wie im bisherigen Bericht: "GESCHLECHT Männlich, Weiblich  |  ALTER ...  |  KUNDENTYP ..."
        # (Gruppe ohne Häkchen = alle Werte; KST steht im Titel, der Zeitraum in den Eckdaten)
        teile_fuss = []
        for k in S["keys"]:
            if k == "kst":
                continue
            h, werte = S["h"][k], self.werte[k]
            einzeln = ",".join(f'IF(OR({h["alle"]},{xl_rowcol_to_cell(zr, c0 + 1)}),"{_formeltext(_gross(w))}","")'
                               for zr, w in zip(h["zeilen"], werte) if w != KA)
            teile_fuss.append(f'"{FUSS_TITEL[k]} "&TEXTJOIN(", ",TRUE,{einzeln or chr(34) * 2})')
        if teile_fuss:
            ws.write_string(r + 2, c0, "Fußzeile")
            ws.write_formula(r + 2, c0 + 2, "=" + '&"  |  "&'.join(teile_fuss), None, self.fuss_cached())

    # ---- Formel-Bausteine ------------------------------------------------------------------------
    def bereich(self, name):
        c = xl_col_to_name(self.spalte[name])
        return f"Daten!${c}$2:${c}${self.letzte + 1}"

    def summe(self, name, flag, *kriterien):
        """SUMIFS über den Würfel für die Auswahl `flag` ('F1', 'F2' oder 'F3'), optional mit weiteren (Spalte, Kriterium)."""
        extra = "".join(f",{self.bereich(s)},{k}" for s, k in kriterien)
        return f"SUMIFS({self.bereich(name)},{self.bereich(flag)},1{extra})"

    def extrem(self, fn, name, flag):
        return f"{fn}({self.bereich(name)},{self.bereich(flag)},1)"

    def _alle_kst(self):
        """KST-Text ohne Häkchen: wie im bisherigen Bericht alle KST der Bank, bei sehr vielen KST kurz "ALLE KST"."""
        ksts = [w for w in self.werte["kst"] if w != KA]
        return "KST " + ", ".join(ksts) if 0 < len(ksts) <= MAX_KST_TITEL else "ALLE KST"

    def kst_cached(self, satz="K"):
        return self._alle_kst()

    def fuss_cached(self, satz="K"):
        """Fußzeile, wenn nichts angehakt ist (alle Werte jeder Gruppe)."""
        return "  |  ".join(f"{FUSS_TITEL[k]} " + ", ".join(_gross(w) for w in self.werte[k] if w != KA)
                            for k, _, _, _ in self.dims if k != "kst")

    def zeit_ref(self, satz, was):
        """Zelle im Blatt Daten mit dem gewählten Zeitraum des Satzes als JJJJMM: was = 'von_num' (0 = offen) oder 'bis_num'."""
        return f"Daten!{self.S[satz]['z'][was]}"

    # ---- Filterleiste ----------------------------------------------------------------------------
    def filterleiste(self, ws, F, c0, r0, n_ref, mind_ref, vorwahl=(), satz="K"):
        """Zeichnet die Häkchen-Leiste des Satzes ab Spalte c0 auf `ws` und verbindet sie mit der Hilfstabelle.

        Zeilen des Blatts mit kleiner oder ausgeblendeter Höhe werden übersprungen.
        `vorwahl`: {(Dimension, Wert)}, die beim Öffnen schon angehakt sind (Standard: keine = alle).
        Legt die blattbezogenen Namen FilterHaken und FilterZeit an und setzt den Knopf „Filter zurücksetzen“ (Makro).
        """
        from .vba import MAKRO

        S = self.S[satz]
        blatt = ws.get_name()
        haken, zeit = [], []
        for i, w in enumerate(LEISTE_BREITEN):
            ws.set_column_pixels(c0 + i, c0 + i, w, F(bg_color=LEISTE_GRAU))
        hoehe = lambda r: ws.row_sizes.get(r, [ws.default_row_height, False])
        frei = (r for r in range(r0, 10000) if hoehe(r)[0] >= 13 and not hoehe(r)[1])
        cc, cl = c0 + 2, c0 + 3  # erste Häkchen-/Wertspalte
        grau = dict(bg_color=LEISTE_GRAU)
        karte = dict(bg_color=LEISTE_KARTE)

        r = next(frei)
        ws.write(r, c0 + 1, "FILTER", F(**grau, bold=True, font_size=12, font_color=LEISTE_TEXT, valign="vcenter"))
        ws.insert_button(r, c0 + 5, {"macro": MAKRO, "caption": "Filter zurücksetzen", "width": 124, "height": 22,
                                     "x_offset": 2, "y_offset": -2,
                                     "description": "Setzt alle Häkchen und den Zeitraum dieser Filterleiste zurück"})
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
        z = S["z"]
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
            zeit.append(zelle)
            self.ws.write_formula(z[zeile], S["c0"] + 1, f"='{blatt}'!{zelle}&\"\"", None, vor.get(name, ""))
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
        for k in S["keys"]:
            h, titel, werte = S["h"][k], self.titel[k], self.werte[k]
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
                    haken.append(zelle)
                    ws.conditional_format(r, dl, r, dl, {"type": "formula", "criteria": f"={zelle}=TRUE", "format": gewaehlt})
                    hz = h["zeilen"][i + j]
                    self.ws.write_formula(hz, S["c0"] + 1, f"='{blatt}'!{zelle}", None, an)
            r = next(frei)
            for c in range(c0 + 1, c0 + 6):
                ws.write_blank(r, c, None, F(**karte, bottom=1, bottom_color="#C9CED6"))
            # übersprungene (sehr niedrige) Zeilen innerhalb der Karte weiß füllen, sonst entstehen graue Streifen
            for rr in range(start + 1, r):
                if rr not in belegt:
                    for c in range(c0 + 1, c0 + 6):
                        ws.write_blank(rr, c, None, F(**karte))
            next(frei)

        # Namen für das Makro „Filter zurücksetzen“ (gelten nur auf diesem Blatt)
        q = f"'{blatt}'"
        if haken:
            self.wb.define_name(f"{q}!FilterHaken", "=" + ",".join(f"{q}!{c}" for c in haken))
        self.wb.define_name(f"{q}!FilterZeit", "=" + ",".join(f"{q}!{c}" for c in zeit))
