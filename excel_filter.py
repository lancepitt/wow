"""Filter für das Dashboard KST und den Reiter Trends KST ohne Datenschnitte: verdichteter Datenwürfel und Häkchen-Leisten.

Datenschnitte (Slicer) kann xlsxwriter nicht schreiben. Stattdessen:

  - Blatt 'Daten' (versteckt): je Kombination aus Kontaktmonat, Geschlecht, Altersgruppe, Kundentyp und KST eine Zeile
    mit Zählwerten (Anzahl Befragte, Anzahl je Antwortcode, Promotoren/Passive/Detraktoren, Interviewdauer).
    Keine Einzelantworten, keine Texte. Alle Kennzahlen sind Anteile oder Mittelwerte und lassen sich deshalb für JEDE
    Auswahl exakt per SUMIFS aus diesen Zählwerten berechnen - es müssen keine Kombinationen vorberechnet werden.
  - Zwei unabhängige Filterleisten (Auswahl-Sätze), jeweils rechts neben dem Blatt (außerhalb des Druckbereichs):
      Satz K (Dashboard KST, auch Reiter Trends): Zeitraum, Geschlecht, Altersgruppe, Kundentyp, KST.
      Satz T (Reiter Trends KST): Zeitraum und KST.
    Zeitraum "von ... bis ..." als zwei Auswahllisten (Kontaktmonat, z. B. "Aug 2025"); leer = offen. Freier als Jahr- und
    Monat-Datenschnitte (z. B. Nov 2025 bis Feb 2026 in einem Schritt). Klick auf die Überschrift leert beide Felder.
    Je Wert eine Kachel im Design der Datenschnitte mit einem Häkchen (Excel 365) vorne: Klick auf das Häkchen wählt den
    Wert oder wählt ihn ab, auch ohne Makros. Gewählte Kacheln sind dunkel, die übrigen grau; kein Häkchen in einer Gruppe =
    alle Werte. Mit Makros (qc/vba.py) schaltet auch ein Klick auf den Text der Kachel das Häkchen um, und ein Klick auf die
    Überschrift einer Gruppe hebt deren Auswahl auf.
  - Knopf "Filter zurücksetzen" je Leiste: startet das Makro aus qc/vba.py, das die Zellen der blattbezogenen Namen
    FilterHaken (alle Kacheln) und FilterZeit (von/bis) leert.
  - Spalten im Würfel: F1 = 1, wenn die Zeile zur ganzen Auswahl K passt (Werte des Dashboard KST und der Trends);
    F2 = dieselbe Auswahl ohne KST-Filter (Vergleichswert der Bank, Min/Max KST und Top-3-Ranking);
    F3 = Auswahl T (Trends KST).
"""
from collections import defaultdict
from io import BytesIO
from datetime import date

from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import kennzahlen as kz

MONATE = ["Jän", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
KA = "k.A."
CODES = (4, 3, 2, 1)
NPS_FELDER = ("BankWeiterempfehlung", "BeratungWeiterempfehlung")
EXCEL_NULL = date(1899, 12, 30)

# Filterleiste: Spalten rechts neben dem Dashboard (Pixel): Rand | 6 x (Häkchen, Text, Lücke) | Rand, dahinter ausgeblendet
# je Gruppe die Zeilen für den Klick auf die Überschrift (ZUSTAND Spalten weiter rechts als die Überschrift)
HAKEN, EINHEIT, LUECKE, EINHEITEN = 24, 60, 9, 6  # eine Einheit = Häkchen-Spalte + Textspalte = EINHEIT px
# Rand außen, Innenrand der Karte, Einheiten mit Lücken, Innenrand rechts, Rand außen
LEISTE_BREITEN = [10, 12] + [HAKEN, EINHEIT - HAKEN, LUECKE] * EINHEITEN + [6, 10]
ZUSTAND = len(LEISTE_BREITEN)
LEISTE_GRAU, LEISTE_KARTE, LEISTE_TEXT = "#E7EAEE", "#F7F7F7", "#0B2A45"
KARTE_RAND, KARTE_RADIUS = "#C9CDD3", 8  # Felder als Karten mit runden Ecken (wie die Datenschnitt-Felder)
KACHEL_AN, KACHEL_AUS, KACHEL_RAND = "#1F2733", "#DCDFE4", "#BFBFBF"  # wie die Datenschnitte im bisherigen Bericht
EINGABE = "#FFFFFF"  # Felder von und bis
TIPP_KACHEL = "Klick: Häkchen setzen oder entfernen"
TIPP_KOPF = "Klick: Auswahl dieser Gruppe aufheben"
NAVY = "#21527A"
# Kacheln je Zeile und Breite in Einheiten, wie im bisherigen Bericht
RASTER = {"geschlecht": 2, "alter": 2, "typ": 3, "kst": 1}
# Felder der Leiste je Satz; der Zeitraum steht immer im ersten Feld (bei K allein, bei T mit den KST)
PANELE = {"K": [(), ("geschlecht", "alter", "typ", "kst")], "T": [("kst",)]}
ZEIT_KLICK = "ZEIT|"  # Kennung im Zellwert neben der Überschrift Zeitraum: Klick leert die Felder (statt FALSCH zu setzen)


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

    # Satz: (Flag-Spalte im Würfel, Dimensionen mit Kacheln; None = alle). Beide Sätze haben den Zeitraum von/bis.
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
            if k not in FUSS_TITEL:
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
                            for k, _, _, _ in self.dims if k in FUSS_TITEL)

    def zeit_ref(self, satz, was):
        """Zelle im Blatt Daten mit dem gewählten Zeitraum des Satzes als JJJJMM: was = 'von_num' (0 = offen) oder 'bis_num'."""
        return f"Daten!{self.S[satz]['z'][was]}"

    # ---- Filterleiste ----------------------------------------------------------------------------
    def filterleiste(self, ws, F, c0, r0, n_ref, mind_ref, vorwahl=(), satz="K"):
        """Zeichnet die Kachel-Leiste des Satzes ab Spalte c0 auf `ws` und verbindet sie mit der Hilfstabelle.

        Optik wie die Datenschnitte im bisherigen Bericht: Gruppen in hellen Feldern, je Wert eine Kachel mit Häkchen vorne
        (angehakt dunkel, sonst grau).
        Zeilen des Blatts mit kleiner oder ausgeblendeter Höhe werden übersprungen.
        `vorwahl`: {(Dimension, Wert)}, die beim Öffnen schon gewählt sind (Standard: keine = alle).
        Legt die blattbezogenen Namen FilterHaken (Häkchen), FilterKacheln (Text der Kacheln), FilterKoepfe, FilterRand und
        FilterZeit an
        und setzt den Knopf „Filter zurücksetzen“ (Makro).
        """
        from .vba import MAKRO

        S = self.S[satz]
        blatt = ws.get_name()
        q = f"'{blatt}'"
        haken, zeit, kacheln, koepfe = [], [], [], []
        als_text = []  # Kacheln mit Zahlen als Text (2025, KST 81): ohne grünes Fehlerdreieck
        belegt = set()  # Zellen mit Kachel, Überschrift oder Eingabefeld: feld() lässt sie aus
        for i, w in enumerate(LEISTE_BREITEN):
            ws.set_column_pixels(c0 + i, c0 + i, w, F(bg_color=LEISTE_GRAU))
        ws.set_column(c0 + ZUSTAND, c0 + 2 * ZUSTAND, 4, None, {"hidden": True})
        # Zeilenhöhe in Punkt und ausgeblendet ja/nein. Ab xlsxwriter 3.3 stehen in row_sizes Pixel statt Punkt (erkennbar an
        # row_info): umrechnen, sonst gelten 17-pt-Zeilen (23 px) als zu hoch und der Filter lässt sie leer
        px = 0.75 if hasattr(ws, "row_info") else 1

        def hoehe(r):
            h, versteckt = ws.row_sizes.get(r, [ws.default_row_height, False])
            return h * px, versteckt
        zeiger = [r0]  # nächste noch nicht vergebene Blattzeile

        def naechste():
            """Nächste Blattzeile mit mindestens 13 pt (flachere und ausgeblendete Zeilen werden übersprungen)."""
            r = zeiger[0]
            while hoehe(r)[0] < 13 or hoehe(r)[1]:
                r += 1
            zeiger[0] = r + 1
            return r

        def luecke():
            """Abstand (Innenrand oder Lücke zwischen Feldern): folgen gerade mehrere flache Zeilen (zusammen mindestens 13 pt,
            z. B. der untere Rand der Kacheln links), dienen sie als Abstand, sonst eine Zeile. Gibt (erste, letzte) zurück."""
            r, summe = zeiger[0], 0
            while not hoehe(r)[1] and hoehe(r)[0] < 13:
                summe += hoehe(r)[0]
                r += 1
            if summe >= 13:
                erste, zeiger[0] = zeiger[0], r
                return erste, r - 1
            r = naechste()
            return r, r
        einheit = lambda u: c0 + 2 + 3 * u  # erste Spalte (Häkchen) der Einheit u (0..5); Text eine Spalte rechts davon
        letzte = c0 + len(LEISTE_BREITEN) - 2  # letzte Spalte innerhalb der Felder
        grau = dict(bg_color=LEISTE_GRAU)
        karte = dict(bg_color=LEISTE_KARTE)
        A = lambda r, c: xl_rowcol_to_cell(r, c, row_abs=True, col_abs=True)

        r = naechste()
        ws.write(r, c0 + 1, "FILTER", F(**grau, bold=True, font_size=12, font_color=LEISTE_TEXT, valign="vcenter"))
        ws.insert_button(r, einheit(3), {"macro": MAKRO, "caption": "Filter zurücksetzen", "width": 2 * (EINHEIT + LUECKE) + EINHEIT,
                                         "height": 22, "x_offset": 0, "y_offset": -2,
                                         "description": "Hebt die ganze Auswahl dieser Filterleiste auf"})
        r = naechste()
        for hinweis in ("Häkchen setzen = wählen, kein Häkchen in einer Gruppe = alle",
                        "Klick auf die Überschrift = Auswahl der Gruppe aufheben"):
            ws.write(r, c0 + 1, hinweis, F(**grau, font_size=8, italic=True, font_color="#555555", valign="vcenter"))
            r = naechste()
        ws.write_formula(r, c0 + 1, f'="Auswahl: "&{n_ref}&" Befragte"&IF({n_ref}<{mind_ref},"  (unter Mindestanzahl)","")',
                         F(**grau, font_size=10, bold=True, font_color=NAVY, valign="vcenter"), "")
        rand_zelle = A(r, c0)
        naechste()

        uebersprungen = []  # hohe Blattzeilen, die kachel_zeile() ausgelassen hat (für platz_fuer_gruppe)

        def kachel_zeile():
            """Zeile(n) für eine Kachelreihe: eine Blattzeile unter 15 pt wird mit der folgenden zusammengelegt,
            damit die Kachel nicht flacher als eine Datenschnitt-Schaltfläche wird."""
            r = naechste()
            while hoehe(r)[0] > 21:  # hohe Blattzeilen (z. B. Titelzeile der Karten) bleiben frei, sonst wird die Kachel zu hoch
                uebersprungen.append(r)
                r = naechste()
            if hoehe(r)[0] < 15 and hoehe(r + 1)[0] >= 13 and not hoehe(r + 1)[1]:
                return r, naechste()
            return r, r

        def platz_fuer_gruppe(reihen):
            """Überschrift und alle Kachelreihen einer Gruppe sollen ohne Lücke untereinander stehen. Läge dazwischen eine hohe
            Blattzeile (z. B. die Titelzeile einer Karte links), beginnt die Gruppe erst nach ihr; die übersprungenen
            Zeilen werden Abstand im Feld. Probelauf ohne zu schreiben, nur der Zeiger wandert."""
            start = zeiger[0]
            while True:
                zeiger[0] = start
                uebersprungen.clear()
                kopfzeile = naechste()
                if hoehe(kopfzeile)[0] > 21:
                    start = kopfzeile + 1
                    continue
                for _ in range(reihen):
                    kachel_zeile()
                if not uebersprungen:
                    break
                start = uebersprungen[-1] + 1
            zeiger[0] = start
            uebersprungen.clear()

        from .excel_dashboard import _card_corner
        x_spalte = [sum(LEISTE_BREITEN[:i]) for i in range(len(LEISTE_BREITEN) + 1)]

        def ecke(row, x, dy, art):
            i = max(j for j in range(len(LEISTE_BREITEN)) if x_spalte[j] <= x)
            ws.insert_image(row, c0 + i, f"filter_{art}.png", {
                "image_data": BytesIO(_card_corner(LEISTE_KARTE, LEISTE_GRAU, art, KARTE_RAND, 1, KARTE_RADIUS)),
                "x_offset": x - x_spalte[i], "y_offset": dy, "object_position": 2})

        def feld(zeilen):
            """Karte (hell, schmaler Rand, runde Ecken) über die Zeilen eines Felds, wie die Datenschnitt-Felder."""
            z0, z1 = zeilen[0], zeilen[-1]
            for rr in range(z0, z1 + 1):
                for c in range(c0 + 1, letzte + 1):
                    if (rr, c) in belegt:
                        continue
                    rand = {}
                    if c == c0 + 1:
                        rand.update(left=1, left_color=KARTE_RAND)
                    if c == letzte:
                        rand.update(right=1, right_color=KARTE_RAND)
                    if rr == z0:
                        rand.update(top=1, top_color=KARTE_RAND)
                    if rr == z1:
                        rand.update(bottom=1, bottom_color=KARTE_RAND)
                    ws.write_blank(rr, c, None, F(**karte, **rand))
            unten = round(hoehe(z1)[0] * 4 / 3) - KARTE_RADIUS
            links, rechts = x_spalte[1], x_spalte[letzte - c0 + 1] - KARTE_RADIUS
            for art, row, x, dy in (("TL", z0, links, 0), ("TR", z0, rechts, 0), ("BL", z1, links, unten), ("BR", z1, rechts, unten)):
                ecke(row, x, dy, art)

        def kopf(r, titel, rechts=None, rechts_cache="", klick=None):
            ende = einheit(EINHEITEN - 1) + 1
            belegt.update((r, c) for c in range(einheit(0), ende + 1))
            ws.merge_range(r, einheit(0), r, einheit(2) + 2, "", F(**karte, font_size=11, font_color="#595959", valign="bottom",
                                                                   bottom=1, bottom_color="#A6A6A6"))
            kf = F(**karte, font_size=11, font_color="#595959", valign="bottom", bottom=1, bottom_color="#A6A6A6")
            if klick:  # als Link auf die eigene Zelle: Excel zeigt die Hand wie bei einer Schaltfläche
                ws.write_url(r, einheit(0), f"internal:{q}!{A(r, einheit(0))}", kf, titel,
                             TIPP_KOPF if not klick.startswith(ZEIT_KLICK) else "Klick: Zeitraum leeren")
            else:
                ws.write(r, einheit(0), titel, kf)
            fm = F(**karte, font_size=9, font_color="#7F7F7F", align="right", valign="bottom", bottom=1, bottom_color="#A6A6A6")
            ws.merge_range(r, einheit(3), r, ende, "", fm)
            if rechts:
                ws.write_formula(r, einheit(3), rechts, fm, rechts_cache)
            if klick:  # Klick auf die Überschrift hebt die Gruppe auf: Bereich der Zustandszellen steht ausgeblendet daneben
                ws.write_string(r, einheit(0) + ZUSTAND, klick)
                koepfe.append(A(r, einheit(0)))

        an_fmt = self.wb.add_format({"bg_color": KACHEL_AN, "font_color": "#FFFFFF"})
        for panel in PANELE[satz]:
            zeilen = [luecke()[0]]  # Innenrand oben
            if panel == PANELE[satz][0]:
                # Zeitraum: zwei Auswahllisten "von" und "bis" im Kachel-Design (weiß wie eine Kachel, schmaler Rahmen)
                z = S["z"]
                r = naechste()
                zeilen.append(r)
                kopf_zeile = r
                r = naechste()
                zeilen.append(r)
                # Zahlenformat Text: sonst macht Excel aus "Nov 2025" ein Datum und der Monat wird nicht erkannt
                eingabe = F(bg_color=EINGABE, font_size=10, font_color="#1F2733", valign="vcenter", align="center",
                            border=1, border_color=KACHEL_RAND, num_format="@")
                vor = {d: w for d, w in vorwahl if d in ("von", "bis")}
                for name, u, zeile in (("von", 0, "von_zeile"), ("bis", 3, "bis_zeile")):
                    ws.merge_range(r, einheit(u), r, einheit(u) + 1, name,
                                   F(**karte, font_size=9, font_color=LEISTE_TEXT, valign="bottom", align="right"))
                    ws.merge_range(r, einheit(u + 1), r, einheit(u + 2) + 1, "", eingabe)
                    belegt.update((r, c) for c in (einheit(u), einheit(u) + 1, *range(einheit(u + 1), einheit(u + 2) + 2)))
                    if name in vor:
                        ws.write_string(r, einheit(u + 1), vor[name], eingabe)
                    ws.data_validation(r, einheit(u + 1), r, einheit(u + 1), {
                        "validate": "list", "source": f"=Daten!{z['liste']}", "ignore_blank": True,
                        "input_title": f"Zeitraum {name}", "input_message": "Monat wählen; Feld leeren (Entf) = offen",
                        "error_title": "Zeitraum", "error_message": "Bitte einen Monat aus der Liste wählen."})
                    zelle = A(r, einheit(u + 1))
                    zeit.append(zelle)
                    self.ws.write_formula(z[zeile], S["c0"] + 1, f"={q}!{zelle}&\"\"", None, vor.get(name, ""))
                kopf(kopf_zeile, "Zeitraum (Kontaktmonat)",
                     f'=IF(Daten!{z["alle"]},"",IF(Daten!{z["von_num"]}>Daten!{z["bis_num"]},"von nach bis! ","✕ Auswahl aufheben "))', "",
                     klick=ZEIT_KLICK + ",".join(zeit[-2:]))
                zeilen.append(luecke()[1])  # Innenrand unten
            for k in panel:
                if k not in S["keys"]:
                    continue
                h, titel, werte = S["h"][k], self.titel[k], self.werte[k]
                breite = RASTER[k]
                je_zeile = EINHEITEN // breite
                platz_fuer_gruppe(-(-len(werte) // je_zeile))
                r = naechste()
                zeilen.append(r)
                kz = [r]  # Zeilen der Kacheln dieser Gruppe (für den Bereich der Zustandszellen)
                positionen = []
                for i, w in enumerate(werte):
                    if i % je_zeile == 0:
                        r, r_unten = kachel_zeile()
                        zeilen += [r, r_unten]
                        kz.append(r)
                    positionen.append((r, r_unten, einheit((i % je_zeile) * breite), w))
                # Häkchen und Texte der Gruppe (COUNTIF zählt nur die Wahrheitswerte); Klick auf die Überschrift: Zeilen der Gruppe
                bereich_abs = f"{A(kz[1], einheit(0))}:{A(positionen[-1][1], einheit(EINHEITEN - 1) + 1)}"
                kopf(kz[0], titel, f'=IF(COUNTIF({bereich_abs},TRUE)=0,"alle ","✕ Auswahl aufheben ")', "alle ",
                     klick=f"{kz[1] + 1}:{positionen[-1][1] + 1}")
                for (rr, rr_unten, c, w) in positionen:
                    t, c_end = c + 1, c + 3 * breite - 2  # Text ab der Spalte nach dem Häkchen bis zum Ende der letzten Einheit
                    an = (k, w) in vorwahl
                    # Rand unten in der Feldfarbe = Lücke zur Kachelreihe darunter; Spalten LUECKE = Lücke daneben
                    fm = F(bg_color=KACHEL_AUS, font_color="#333333", font_size=10, valign="vcenter",
                           bottom=1, bottom_color=LEISTE_KARTE)
                    # eigenes Format: insert_checkbox setzt darin die Häkchen-Eigenschaft
                    # Excel (Mac) zeichnet das Häkchen immer oben in der Zelle (Ausrichtung wirkt nicht): Schrift 12 macht das
                    # Kästchen so groß, dass es die Kachel fast ausfüllt. Damit Excel Standardzeilen dafür nicht auf 16 pt erhöht
                    # (das Dashboard links liegt in denselben Zeilen), bekommen sie eine feste Höhe von 15 pt. Die Standardhöhe
                    # + 0.01 erzwingt, dass xlsxwriter die feste Höhe schreibt; bis 3.2 in Punkt (set_row), ab 3.3 in Pixel
                    # (set_row_pixels, 20.01 px), sonst würde aus 15 pt eine 20-pt-Zeile
                    for z in range(rr, rr_unten + 1):
                        if z not in ws.row_sizes:
                            fest = ws.set_row_pixels if px != 1 else ws.set_row
                            fest(z, ws.default_row_height + 0.01)
                    hf = self.wb.add_format({"font_name": "Arial", "font_size": 12, "bg_color": KACHEL_AUS, "font_color": "#333333",
                                             "align": "center", "valign": "vcenter", "bottom": 1, "bottom_color": LEISTE_KARTE})
                    belegt.update((z, cc) for z in range(rr, rr_unten + 1) for cc in range(c, c_end + 1))
                    if rr_unten > rr:
                        ws.merge_range(rr, c, rr_unten, c, "", hf)
                    ws.insert_checkbox(rr, c, an, hf)
                    if c_end > t or rr_unten > rr:
                        ws.merge_range(rr, t, rr_unten, c_end, "", fm)
                    # Text als Link auf die eigene Zelle: Excel zeigt die Hand; mit Makros schaltet der Klick das Häkchen um
                    ws.write_url(rr, t, f"internal:{q}!{A(rr, t)}", fm, w, TIPP_KACHEL)
                    als_text.append(xl_rowcol_to_cell(rr, t))
                    zustand = A(rr, c)
                    ws.conditional_format(rr, c, rr_unten, c_end, {
                        "type": "formula", "criteria": f"={zustand}=TRUE", "format": an_fmt})
                    haken.append(zustand)
                    kacheln.append(A(rr, t) if (c_end, rr_unten) == (t, rr) else f"{A(rr, t)}:{A(rr_unten, c_end)}")
                    hz = h["zeilen"][werte.index(w)]
                    self.ws.write_formula(hz, S["c0"] + 1, f"={q}!{zustand}", None, an)
            if any(k in S["keys"] for k in panel):
                zeilen.append(luecke()[1])  # Innenrand unten (zwischen den Gruppen eines Felds keine Leerzeile)
            feld(zeilen)
            luecke()  # Abstand zwischen den Feldern

        if als_text:
            ws.ignore_errors({"number_stored_as_text": " ".join(als_text)})
        # Namen für die Makros (gelten nur auf diesem Blatt)
        if haken:
            self.wb.define_name(f"{q}!FilterHaken", "=" + ",".join(f"{q}!{c}" for c in haken))
            self.wb.define_name(f"{q}!FilterKacheln", "=" + ",".join(f"{q}!{c}" for c in kacheln))
        if koepfe:
            self.wb.define_name(f"{q}!FilterKoepfe", "=" + ",".join(f"{q}!{c}" for c in koepfe))
        self.wb.define_name(f"{q}!FilterRand", f"={q}!{rand_zelle}")
        if zeit:
            self.wb.define_name(f"{q}!FilterZeit", "=" + ",".join(f"{q}!{c}" for c in zeit))
