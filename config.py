"""Zentrale Konfiguration der Quick-Checks-Pipeline.

Banken-Einstellungen (ausgeschlossene Banken, Banken ohne Bericht, Banken mit PDF) stehen in der Einstellungszelle am Anfang des
Notebooks. Schwellenwerte und Schalter stehen in config/einstellungen.csv (siehe qc/steuerung.py), nicht im Code.
"""
import ast
import json
import os
from dataclasses import dataclass, field, replace
from datetime import date, timedelta
from pathlib import Path

from . import fehler, steuerung

BASE = Path(__file__).resolve().parent.parent
NOTEBOOK = BASE / "QuickChecks_Pipeline.ipynb"


def notebook_einstellungen():
    """Liest die Zuweisungen der Einstellungszelle (erste Zelle mit '# EINSTELLUNGEN') aus dem Notebook.

    So nutzen auch Hilfsprogramme außerhalb des Notebooks dieselben Werte. Es werden nur Zuweisungen mit Literalen gelesen.
    """
    try:
        zellen = json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]
    except (OSError, ValueError, KeyError):
        return {}
    for z in zellen:
        quelle = "".join(z.get("source", ""))
        if z.get("cell_type") == "code" and quelle.lstrip().startswith("# EINSTELLUNGEN"):
            werte = {}
            for knoten in ast.parse(quelle).body:
                if isinstance(knoten, ast.Assign) and len(knoten.targets) == 1 and isinstance(knoten.targets[0], ast.Name):
                    try:
                        werte[knoten.targets[0].id] = ast.literal_eval(knoten.value)
                    except ValueError:
                        pass
            return werte
    return {}

# Die Umfragen der Studie stehen in config/umfragen.csv, Vergleichsgruppe und Kontaktmuster in config/einstellungen.csv.
# Alle Pfade hängen an BASE (dem Ordner 04_Pipeline): Der ganze Studienordner lässt sich verschieben oder kopieren.
# HYPO-Kunden stehen unter dem BLZ 34000 und sind über die Kostenstelle (> 350) von den RLB-Stellen getrennt.

# Zugangsdaten liegen nicht im Studienordner (auf dem Share für alle lesbar), sondern im Benutzerprofil.
ZUGANG_PROFIL = Path.home() / "QuickChecks" / ".env"
_gewarnt = False


def zugang_laden():
    """Lädt die Zugangsdaten und gibt die verwendete Datei zurück (None, wenn keine gefunden).

    Reihenfolge: Datei aus der Umgebungsvariable QC_ZUGANG, dann %USERPROFILE%\\QuickChecks\\.env, zuletzt .env im
    Pipeline-Ordner (nur noch als Übergang, mit Warnung). Bereits gesetzte Umgebungsvariablen werden nicht überschrieben.
    """
    from dotenv import load_dotenv

    global _gewarnt
    kandidaten = [Path(os.environ["QC_ZUGANG"])] if os.environ.get("QC_ZUGANG") else []
    kandidaten += [ZUGANG_PROFIL, BASE / ".env"]
    for pfad in kandidaten:
        if pfad.is_file():
            if pfad == BASE / ".env" and not _gewarnt:
                _gewarnt = True
                print(f"WARNUNG: Zugangsdaten liegen im Studienordner ({pfad}). Auf dem Share kann sie jeder lesen; "
                      f"bitte nach {ZUGANG_PROFIL} verschieben.")
            with fehler.datei(pfad, "Die Datei mit den Zugangsdaten"):
                load_dotenv(pfad, override=False)
            return pfad
    return None


def text_spalten():
    """Spalten der Freitexte im LimeSurvey-Export (config/felder_limesurvey.csv, art = text)."""
    return list(steuerung.felder("felder_limesurvey.csv", ("text",)).values())


def vormonat(heute=None):
    heute = heute or date.today()
    erster = heute.replace(day=1)
    letzter = erster - timedelta(days=1)
    return f"{letzter.year}-{letzter.month:02d}"


def _einstellung(name):
    return field(default_factory=lambda: steuerung.werte()[name])


def _aus_notebook(name, standard):
    return field(default_factory=lambda: type(standard)(notebook_einstellungen().get(name, standard)))


@dataclass
class Config:
    """Läuft ein Monat durch die Pipeline. `monat` ist der Berichtsmonat (Kontaktmonat), z. B. '2026-10'.

    Die Werte mit Vorgabe aus config/einstellungen.csv lassen sich hier überschreiben, z. B. Config(monat="2026-10", mind_anzahl=20).
    """

    monat: str = ""
    mind_anzahl: int = _einstellung("mind_anzahl")          # Mindestanzahl Befragte für eine auswertbare Einheit
    abweichung_pp: int = _einstellung("abweichung_pp")      # rot markierte Items: Abweichung zum Vergleichswert in %-Punkten
    texte_ab: date = _einstellung("texte_ab")               # Freitexte ab diesem Datum (1900-01-01 = alle)
    trend_seite: bool = _einstellung("trend_seite")         # dritte Seite mit Trend je Kontaktmonat
    trend_ab: str = _einstellung("trend_ab")                # 'JJJJ-MM'; leer = ab dem ersten Kontaktmonat
    max_tage_abstand: int = _einstellung("max_tage_abstand")
    gespraechsgrund_ausschluss: int = _einstellung("gespraechsgrund_ausschluss")
    kontakte_ab: str = _einstellung("kontakte_ab")          # erster Kontaktmonat des kumulativen Berichts
    gruppe: str = _einstellung("gruppe")                    # Name der Vergleichsgruppe, z. B. 'RBG OÖ'
    kontakte_muster: str = _einstellung("kontakte_muster")  # Dateimuster der Tibco-Kontakte in data/kundendaten/
    berichts_modus: str = "python"  # nur noch python (makro entfernt)
    # Banken (Vorgabe aus der Einstellungszelle des Notebooks)
    ausgeschlossene_blz: list = _aus_notebook("AUSGESCHLOSSENE_BLZ", [])   # komplett raus: Berichte, OÖ-Werte, Ranking
    banken_ohne_bericht: list = _aus_notebook("BANKEN_OHNE_BERICHT", [])   # zählen im Vergleich mit, bekommen aber keinen Bericht
    banken_mit_pdf: list = _aus_notebook("BANKEN_MIT_PDF", [])             # bekommen zusätzlich zur Excel-Datei den PDF-Bericht
    banken_ohne_standardmail: list = _aus_notebook("BANKEN_OHNE_STANDARDMAIL", [])  # keine Mail aus der Pipeline (eigene Mail von Hand)
    # Ziel der Ablage (Berichte, Mails, Exporte): Ordner 02_Ergebnisse der Studie, neben dem Pipeline-Ordner; änderbar per QC_ABLAGE_DIR
    ablage_dir: Path = Path(os.environ.get("QC_ABLAGE_DIR", BASE.parent / "02_Ergebnisse"))
    survey_id: int = 0                  # 0 = erste Umfrage des Projekts; für einzelne Umfragen siehe surveys()
    projekt: str = "rlb_rb"             # alter Projektname, wird noch von qc/manifest.py gelesen

    def __post_init__(self):
        self.monat = str(self.monat or vormonat()).strip()
        try:
            j, m = self.monat.split("-")
            if not (len(j) == 4 and len(m) == 2 and 1 <= int(m) <= 12 and 2000 <= int(j) <= 2100):
                raise ValueError
        except ValueError:
            raise steuerung.SteuerungsFehler(f"BERICHTSMONAT muss im Format JJJJ-MM stehen, z. B. \"2026-10\", steht aber "
                                             f"\"{self.monat}\" (leer = Vormonat)") from None
        steuerung.pruefe_dateien()
        if self.berichts_modus != "python":
            self.berichts_modus = "python"
        if not self.survey_id:
            self.survey_id = next(iter(steuerung.umfragen()))

    @property
    def zusammenlegung(self):
        """Immer leer: Das Zusammenlegen von BLZ ist seit 01.12.2026 entfernt; Banken werden nur noch ausgeschlossen
        (AUSGESCHLOSSENE_BLZ). qc/daten.py und qc/kundendaten.py fragen den Wert weiterhin ab und ändern dann nichts."""
        return {}

    @property
    def blz_zusammenlegung(self):
        """Früherer Name der Einstellung, immer leer (für Programme, die ihn noch lesen)."""
        return {}

    @property
    def survey_ids(self):
        return list(steuerung.umfragen())

    def surveys(self):
        """Je Umfrage des Projekts eine Kopie dieser Konfiguration."""
        return [replace(self, survey_id=s) for s in self.survey_ids]

    @property
    def survey_name(self):
        return steuerung.umfragen()[self.survey_id]["name"]

    @property
    def banken_csv(self):
        return BASE / "config" / "banken.csv"

    @property
    def jahr_monat(self):
        j, m = self.monat.split("-")
        return int(j), int(m)

    @property
    def ende(self):
        """Letzter Tag des Berichtsmonats."""
        j, m = self.jahr_monat
        erster_folgemonat = date(j + (m == 12), m % 12 + 1, 1)
        return erster_folgemonat - timedelta(days=1)

    @property
    def data_dir(self):
        return BASE / "data"

    @property
    def survey_roh_dir(self):
        return self.data_dir / "surveys" / "roh"

    @property
    def survey_anonym_dir(self):
        return self.data_dir / "surveys" / "anonymisiert"

    @property
    def anonymisierung_dir(self):
        return self.data_dir / "anonymisierung"

    @property
    def anonymisierung_pruefung_dir(self):
        return self.anonymisierung_dir / "pruefung"

    @property
    def versand_dir(self):
        return self.data_dir / "versand"

    @property
    def kundendaten_dir(self):
        return self.data_dir / "kundendaten"

    @property
    def survey_csv(self):
        return self.survey_roh_dir / f"survey_{self.survey_id}.csv"

    @property
    def survey_anonym_csv(self):
        return self.survey_anonym_dir / f"survey_{self.survey_id}_anonymisiert.csv"

    @property
    def survey_anonym_status(self):
        return self.survey_anonym_dir / f"survey_{self.survey_id}_anonymisiert.status.json"

    @property
    def namensliste(self):
        return BASE / "config" / "namensliste.txt"

    @property
    def namensliste_ausnahmen(self):
        return BASE / "config" / "namensliste_ausnahmen.txt"

    @property
    def anonym_bestand(self):
        """Bereits anonymisierte Freitexte je Antwort-ID; neue Monate ergänzen nur noch fehlende Einträge."""
        return self.anonymisierung_dir / "bestand" / f"anonymisierung_bestand_{self.survey_id}.csv"

    @property
    def namensliste_treffer_csv(self):
        return self.anonymisierung_pruefung_dir / "namensliste_treffer.csv"

    @property
    def anonym_excel(self):
        """Bisherige anonymisierte Befragungsdaten der Fachabteilung (nur Lesezugriff, SharePoint-Sync)."""
        return (Path.home() / "grz.at" / "MST RLB VPK Marktforschung - General" / "01_Eigenstudien" / "02_Quick Checks"
                / "02_After Sales" / "Auswertung" / "Befragungsdaten"
                / steuerung.umfragen()[self.survey_id]["altdaten_excel"])

    @property
    def cache_datei(self):
        return self.anonymisierung_dir / "cache.json"

    @property
    def output_dir(self):
        return BASE / "output" / self.monat

    @property
    def sql_datei(self):
        return BASE / "sql" / "Quick_Checks_MAFO.sql"

