"""Teilberichte: der Excel-Bericht einer Bank mit vorab gesetztem KST-Filter (config/teilberichte.csv).

Wie bisher von Hand: Bericht 34000 öffnen, im Dashboard KST die RLB-Bankstellen (KST bis 350) bzw. die HYPO-Bankstellen
(KST über 350) anhaken, unter eigenem Namen speichern. Die Datei ist der vollständige Bericht der Bank (alle Daten und Texte
der Bank, Dashboard BLZ unverändert); nur im Dashboard KST, in den Trends und in Trends KST sind die Kostenstellen des
Teils angehakt.
Das Häkchen lässt sich in Excel ändern (auch mit „Filter zurücksetzen“), die Datei enthält also alle Kostenstellen der Bank.
Dateiname: <BLZ>_<Name>_Bericht_QC_Beratungsqualität_<Monat>.xlsm in output/<Monat>/Excel/.
"""
import re
from contextlib import contextmanager

from . import excel_bericht, steuerung
from .config import Config
from .excel_filter import Wuerfel

DATEI = "teilberichte.csv"


def definitionen():
    """[{blz, name, von, bis}] aus config/teilberichte.csv; fehlt die Datei, gibt es keine Teilberichte."""
    if not (steuerung.CONFIG_DIR / DATEI).exists():
        return []
    out = []
    for z in steuerung.lese(DATEI, ("blz", "name", "kst_von", "kst_bis")):
        try:
            von, bis = int(z["kst_von"]), int(z["kst_bis"])
        except ValueError:
            raise steuerung.SteuerungsFehler(f"{DATEI}: kst_von und kst_bis müssen ganze Zahlen sein ({z})") from None
        if not z["blz"] or not z["name"] or von > bis:
            raise steuerung.SteuerungsFehler(f"{DATEI}: BLZ, Name und kst_von <= kst_bis nötig ({z})")
        out.append({"blz": z["blz"], "name": z["name"], "von": von, "bis": bis})
    return out


def dateiname(cfg: Config, d):
    teil = re.sub(r"[^\w-]+", "_", d["name"]).strip("_")
    return f"{d['blz']}_{teil}_Bericht_QC_Beratungsqualität_{cfg.monat}.xlsm"


def auftraege(cfg: Config, blz_ctx, log=print):
    """[(Bank-Kontext, Liste der anzuhakenden KST, Dateiname)] für alle Teilberichte, deren Bank einen Bericht hat."""
    nach_id = {c["id"]: c for c in blz_ctx}
    out = []
    for d in definitionen():
        ctx = nach_id.get(d["blz"])
        if ctx is None:
            log(f"Teilbericht {d['blz']} {d['name']}: Bank nicht auswertbar, kein Bericht")
            continue
        ksts = sorted({r["KST"] for r in ctx["rows"] if r["KST"] is not None and d["von"] <= r["KST"] <= d["bis"]})
        if not ksts:
            log(f"Teilbericht {d['blz']} {d['name']}: keine Befragten mit KST {d['von']} bis {d['bis']}, kein Bericht")
            continue
        n = sum(1 for r in ctx["rows"] if r["KST"] in ksts)
        hinweis = f" (unter Mindestanzahl {cfg.mind_anzahl})" if n < cfg.mind_anzahl else ""
        log(f"Teilbericht {d['blz']} {d['name']}: KST {', '.join(map(str, ksts))} angehakt, {n} Befragte{hinweis}")
        out.append((ctx, ksts, dateiname(cfg, d)))
    return out


@contextmanager
def _kst_vorwahl(ksts):
    """Lässt excel_bericht für die Dauer eines Berichts einen Würfel verwenden, dessen Filterleiste diese KST anhakt."""
    vorwahl = {("kst", str(k)) for k in ksts}

    class WuerfelMitVorwahl(Wuerfel):
        def filterleiste(self, ws, F, c0, r0, n_ref, mind_ref, vorwahl_=(), satz="K"):
            return super().filterleiste(ws, F, c0, r0, n_ref, mind_ref, set(vorwahl_) | vorwahl, satz=satz)

        def kst_cached(self, satz="K"):
            return "KST " + ", ".join(str(k) for k in ksts)

    alt = excel_bericht.Wuerfel
    excel_bericht.Wuerfel = WuerfelMitVorwahl
    try:
        yield
    finally:
        excel_bericht.Wuerfel = alt


def schreibe(ctx, ksts, oe, cfg: Config, ziel):
    with _kst_vorwahl(ksts):
        return excel_bericht.schreibe_excel(ctx, oe, cfg, ziel)
