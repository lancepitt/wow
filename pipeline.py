"""Berichtserzeugung für einen Monat: Excel-Bericht je BLZ (Dashboard BLZ, Dashboard KST und Textblätter), PDF für ausgewählte Banken."""
import time

from . import fehler
from . import kennzahlen as kz
from .config import Config
from .sperre import gesperrt
from .manifest import schreibe_manifest

# python: Excel-Bericht je BLZ, komplett in Python erzeugt (qc/excel_bericht.py), ohne Excel und Makros
# pdf: Ergebnisdashboard der RBG OÖ als PDF im Layout der bisherigen Vorlage (qc/pdf_bericht.py),
#      nur für die Banken in cfg.banken_mit_pdf (z. B. 34000)
# Teilberichte (config/teilberichte.csv, qc/teilberichte.py): Excel-Bericht einer Bank mit vorab angehakten Kostenstellen,
#      z. B. 34000 RLB-Bankstellen und HYPO-Bankstellen; entstehen mit dem Format xlsx
FORMATE = ("xlsx", "pdf")


@gesperrt("Berichte")
def erstelle_berichte(cfg: Config, rows, protokoll=None, nur_blz=None, formate=FORMATE, log=print):
    """Gibt ein Protokoll mit erzeugten Dateien und übersprungenen Einheiten zurück. `formate`: Auswahl aus FORMATE.

    Banken in cfg.banken_mit_pdf bekommen ein PDF statt der Excel-Datei, Banken in cfg.banken_ohne_bericht gar keinen Bericht,
    alle anderen auswertbaren BLZ die Excel-Datei.
    """
    unbekannt = set(formate) - set(FORMATE)
    if unbekannt:
        raise ValueError(f"Unbekannte Formate {sorted(unbekannt)}; erlaubt: {FORMATE}")
    oe, blz_ctx, kst_ctx, uebersprungen = kz.berichtskontexte(cfg, rows)
    ordner = cfg.output_dir
    start = time.time()
    erzeugt = {}
    pdf_banken = {str(b) for b in cfg.banken_mit_pdf}
    ohne = {str(b) for b in cfg.banken_ohne_bericht}

    if "xlsx" in formate:
        from .excel_bericht import schreibe_excel

        erzeugt["xlsx"] = []
        xlsx_blz = [c for c in blz_ctx if not ((nur_blz and c["id"] not in nur_blz) or c["id"] in ohne or c["id"] in pdf_banken)]
        gesamt = len(xlsx_blz)
        for i, ctx in enumerate(xlsx_blz):
            ziel = ordner / "Excel" / f"{ctx['id']}_Bericht_QC_Beratungsqualität_{cfg.monat}.xlsx"
            with fehler.datei(ziel, f"Der Bericht {ziel.name}"):
                xlsx_path = schreibe_excel(ctx, oe, cfg, ziel)
            erzeugt["xlsx"].append(xlsx_path)
            fertig = i + 1
            if gesamt > 1 and fertig % max(1, gesamt // 4) == 0:
                log(f"  Excel-Berichte: {fertig}/{gesamt} ({round(fertig / gesamt * 100)}%)")
        log(f"Python-Excel-Berichte: {len(erzeugt['xlsx'])}")

    if "pdf" in formate:
        from .pdf_bericht import schreibe_pdf

        erzeugt["pdf"] = []
        for ctx in blz_ctx:
            if (nur_blz and ctx["id"] not in nur_blz) or ctx["id"] in ohne or ctx["id"] not in pdf_banken:
                continue
            # Inhalt wie das bisherige PDF aus QC_Beratung_final.xlsm: Ergebnisse der gesamten RBG OÖ (Kontext oe)
            ziel = ordner / "PDF" / f"{ctx['id']}_Bericht_QC_Beratungsqualität_{cfg.monat}.pdf"
            with fehler.datei(ziel, f"Der Bericht {ziel.name}"):
                erzeugt["pdf"].append(schreibe_pdf(oe, cfg, ziel))
        log(f"PDF-Berichte: {len(erzeugt['pdf'])}")

    if "xlsx" in formate:
        from . import teilberichte

        erzeugt["teil"] = []
        for ctx, ksts, datei in teilberichte.auftraege(cfg, blz_ctx, log=log):
            if (nur_blz and ctx["id"] not in nur_blz) or ctx["id"] in ohne:
                continue
            with fehler.datei(ordner / "Excel" / datei, f"Der Teilbericht {datei}"):
                erzeugt["teil"].append(teilberichte.schreibe(ctx, ksts, oe, cfg, ordner / "Excel" / datei))
        if erzeugt["teil"]:
            log(f"Teilberichte (Excel): {len(erzeugt['teil'])}")

    log(f"Nicht auswertbare BLZ (< {cfg.mind_anzahl} Befragte): {len(uebersprungen)}")
    ergebnis = {"dateien": erzeugt, "uebersprungen": uebersprungen, "sekunden": round(time.time() - start, 1),
                "formate": list(formate), "modus": "python"}
    ergebnis["manifest"] = schreibe_manifest(cfg, protokoll or {}, ergebnis)
    log(f"Manifest: {ergebnis['manifest']}")
    return ergebnis
