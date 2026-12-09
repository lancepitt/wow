"""Steuerung durch den Fachbereich: Einstellungen, Feldnamen und Listen liegen als CSV in config/.

Fusionierte Banken, ausgeschlossene Banken und Banken ohne Bericht stehen am Anfang des Notebooks (siehe qc/config.py).

Alle Dateien sind Semikolon-CSV (in Excel bearbeitbar, UTF-8). Zeilen, die mit # beginnen, und leere Zeilen werden ignoriert.
Änderungen wirken beim nächsten Lauf, am Programmcode ändert sich nichts. Fehler in den Dateien werden mit Dateiname und
Zeile gemeldet. Die Dateien gehören zu den Eingaben des Laufs und stehen mit Prüfsumme im Manifest.

  umfragen.csv            Umfragen dieser Studie (LimeSurvey-ID, Name), werden gemeinsam ausgewertet
  einstellungen.csv       Schwellenwerte, Schalter, Name der Vergleichsgruppe, Dateimuster der Tibco-Kontakte
  felder_limesurvey.csv   Spalten des LimeSurvey-Exports je Frage (bei geänderten Fragecodes)
  felder_tibco.csv        Spalten der Tibco-Abfrage (bei geänderten Feldnamen)
  altersgruppen.csv       Altersgruppen
  kundentypen.csv         Zulässige Kundentypen
  banken.csv              Bankenliste (BLZ, Pegasus-Kategorie, Bezeichnung)
  anonymisierung.csv      Was wie anonymisiert wird (siehe qc/anonymisierung.py)
"""
import csv
import re
from datetime import date
from pathlib import Path

from . import fehler

CONFIG_DIR = Path(__file__).resolve().parent.parent / "config"


class SteuerungsFehler(ValueError):
    """Fehler in einer Steuerungsdatei des Fachbereichs (mit Dateiname und Zeile)."""


def lese(datei, pflicht=(), dir_=None):
    """Liest eine Steuerungs-CSV als Liste von Dicts (Zeilen mit # und leere Zeilen entfallen)."""
    pfad = Path(dir_ or CONFIG_DIR) / datei
    if not pfad.exists():
        raise SteuerungsFehler(f"{datei}: Datei fehlt in {pfad.parent}")
    try:
        text = fehler.text_lesen(pfad, f"Die Steuerdatei {datei}")
    except fehler.KlarerFehler as e:
        raise SteuerungsFehler(str(e)) from None
    zeilen = [z for z in text.splitlines() if z.strip() and not z.lstrip().startswith("#")]
    leser = csv.DictReader(zeilen, delimiter=";")
    fehlend = [p for p in pflicht if p not in (leser.fieldnames or [])]
    if fehlend:
        raise SteuerungsFehler(f"{datei}: Spalte(n) {', '.join(fehlend)} fehlen (Kopfzeile: {';'.join(leser.fieldnames or [])})")
    return [{k: (v or "").strip() for k, v in z.items() if k} for z in leser]


def einstellungen():
    return {z["parameter"]: z["wert"] for z in lese("einstellungen.csv", ("parameter", "wert"))}


def _zahl(e, name, standard):
    wert = e.get(name, "")
    if wert == "":
        return standard
    try:
        return int(wert)
    except ValueError:
        raise SteuerungsFehler(f"einstellungen.csv: '{name}' muss eine ganze Zahl sein, steht aber '{wert}'") from None


def _ja(e, name, standard):
    wert = e.get(name, "").lower()
    if wert == "":
        return standard
    if wert in ("ja", "true", "1", "an"):
        return True
    if wert in ("nein", "false", "0", "aus"):
        return False
    raise SteuerungsFehler(f"einstellungen.csv: '{name}' muss ja oder nein sein, steht aber '{wert}'")


# Monat und Datum dürfen deutsch (07.2025, 01.08.2025) oder wie bisher (2025-07, 2025-08-01) in der Datei stehen.
# Speichert Excel einen Monat als Datum oder als "Jul 25", wird auch das gelesen. Intern gilt immer JJJJ-MM bzw. date.
_MONATSNAMEN = {"jän": 1, "jan": 1, "feb": 2, "mär": 3, "mrz": 3, "apr": 4, "mai": 5, "jun": 6, "jul": 7, "aug": 8,
                "sep": 9, "okt": 10, "nov": 11, "dez": 12}


def _jahr(text):
    j = int(text)
    if len(text) == 2:
        j += 2000
    elif len(text) != 4:
        raise ValueError
    return j


def _datum_lesen(wert):
    """'01.08.2025', '1.8.25', '01/08/2025' oder '2025-08-01' -> date; sonst ValueError."""
    if re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", wert):
        j, m, t = wert.split("-")
        return date(int(j), int(m), int(t))
    teile = re.fullmatch(r"(\d{1,2})[./](\d{1,2})[./](\d{2}|\d{4})", wert)
    if not teile:
        raise ValueError
    return date(_jahr(teile.group(3)), int(teile.group(2)), int(teile.group(1)))


def _monat_lesen(wert):
    """'07.2025', '7.2025', '2025-07', 'Jul 25', 'Juli 2025' oder ein Datum dieses Monats -> 'JJJJ-MM'; sonst ValueError."""
    w = wert.strip()
    teile = re.fullmatch(r"(\d{4})-(\d{1,2})", w) or re.fullmatch(r"(\d{1,2})[./](\d{4})", w)
    if teile:
        a, b = teile.groups()
        j, m = (int(a), int(b)) if len(a) == 4 else (int(b), int(a))
    else:
        teile = re.fullmatch(r"([A-Za-zÄÖÜäöü]{3})[A-Za-zÄÖÜäöü]*\.?[ -]?(\d{2}|\d{4})", w)
        if teile and teile.group(1).lower() in _MONATSNAMEN:
            j, m = _jahr(teile.group(2)), _MONATSNAMEN[teile.group(1).lower()]
        else:
            d = _datum_lesen(w)
            j, m = d.year, d.month
    if not (1 <= m <= 12 and 2000 <= j <= 2099):
        raise ValueError
    return f"{j}-{m:02d}"


def _monat(e, name, standard):
    wert = e.get(name, "")
    if wert == "":
        return standard
    try:
        return _monat_lesen(wert)
    except ValueError:
        raise SteuerungsFehler(f"einstellungen.csv: '{name}' muss ein Monat wie 07.2025 sein (oder 2025-07), "
                               f"steht aber '{wert}'") from None


def _datum(e, name, standard):
    wert = e.get(name, "").strip()
    if wert == "":
        return standard
    try:
        return _datum_lesen(wert)
    except ValueError:
        raise SteuerungsFehler(f"einstellungen.csv: '{name}' muss ein Datum wie 01.08.2025 sein (oder 2025-08-01), "
                               f"steht aber '{wert}'") from None


def werte():
    """Alle Einstellungen mit Standardwerten, falls ein Parameter fehlt oder leer ist."""
    e = einstellungen()
    return {
        "mind_anzahl": _zahl(e, "mind_anzahl", 15),
        "abweichung_pp": _zahl(e, "abweichung_pp", 5),
        "max_tage_abstand": _zahl(e, "max_tage_abstand", 60),
        "kontakte_ab": _monat(e, "kontakte_ab", "2025-07"),
        "texte_ab": _datum(e, "texte_ab", date(1900, 1, 1)),  # leer = alle Freitexte
        "trend_seite": _ja(e, "trend_seite", True),
        "trend_ab": _monat(e, "trend_ab", ""),
        "gespraechsgrund_ausschluss": _zahl(e, "gespraechsgrund_ausschluss", 3),
        "gruppe": _text(e, "gruppe"),
        "kontakte_muster": _text(e, "kontakte_muster"),
    }


def _text(e, name):
    wert = e.get(name, "")
    if not wert:
        raise SteuerungsFehler(f"einstellungen.csv: '{name}' fehlt oder ist leer")
    return wert


def umfragen():
    """{LimeSurvey-ID: {name, altdaten_excel}} aus umfragen.csv, in der Reihenfolge der Datei."""
    out = {}
    for z in lese("umfragen.csv", ("survey_id", "name")):
        try:
            sid = int(z["survey_id"])
        except ValueError:
            raise SteuerungsFehler(f"umfragen.csv: survey_id muss eine Zahl sein, steht aber '{z['survey_id']}'") from None
        if sid in out:
            raise SteuerungsFehler(f"umfragen.csv: survey_id {sid} steht doppelt")
        if not z["name"]:
            raise SteuerungsFehler(f"umfragen.csv: Für {sid} fehlt der Name")
        out[sid] = {"name": z["name"], "altdaten_excel": z.get("altdaten_excel", "")}
    if not out:
        raise SteuerungsFehler("umfragen.csv: keine Umfrage eingetragen")
    return out


def zusammenlegung_aufloesen(karte):
    """{alte BLZ: neue BLZ} aus dem Notebook. Ketten (A -> B, B -> C) werden aufgelöst, Kreise und Selbstverweise sind Fehler."""
    karte = {str(k).strip(): str(v).strip() for k, v in (karte or {}).items()}
    for von, nach in karte.items():
        if not von or not nach:
            raise SteuerungsFehler("ZUSAMMENGELEGTE_BLZ: alte und neue BLZ müssen gefüllt sein")
        if von == nach:
            raise SteuerungsFehler(f"ZUSAMMENGELEGTE_BLZ: {von} verweist auf sich selbst")
    aufgeloest = {}
    for von in karte:
        ziel, gesehen = karte[von], {von}
        while ziel in karte:
            if ziel in gesehen:
                raise SteuerungsFehler(f"ZUSAMMENGELEGTE_BLZ: Kreis bei {von} -> ... -> {ziel}")
            gesehen.add(ziel)
            ziel = karte[ziel]
        aufgeloest[von] = ziel
    return aufgeloest


def felder(datei, arten):
    """{intern: Spaltenname} aus felder_limesurvey.csv bzw. felder_tibco.csv, gefiltert nach Art (system, frage, text)."""
    out = {}
    for z in lese(datei, ("intern", "spalte", "art")):
        if z["art"] in arten:
            if not z["spalte"]:
                raise SteuerungsFehler(f"{datei}: Für '{z['intern']}' ist keine Spalte eingetragen")
            out[z["intern"]] = z["spalte"]
    return out


def pruefe_spalten(datei_quelle, vorhanden, erwartet, steuerdatei):
    """Meldet fehlende Spalten verständlich, statt mit einem KeyError abzubrechen."""
    fehlt = {intern: spalte for intern, spalte in erwartet.items() if spalte not in vorhanden}
    if fehlt:
        liste = "; ".join(f"{spalte} (intern {intern})" for intern, spalte in fehlt.items())
        raise SteuerungsFehler(f"In {datei_quelle} fehlen Spalten: {liste}. Spaltennamen in config/{steuerdatei} anpassen.")


def altersgruppen():
    """[(Alter ab, Name)] absteigend sortiert."""
    out = []
    for z in lese("altersgruppen.csv", ("alter_ab", "gruppe")):
        try:
            out.append((int(z["alter_ab"]), z["gruppe"]))
        except ValueError:
            raise SteuerungsFehler(f"altersgruppen.csv: alter_ab muss eine ganze Zahl sein, steht aber '{z['alter_ab']}'") from None
    return sorted(out, reverse=True)


def kundentypen():
    return {z["kundentyp"] for z in lese("kundentypen.csv", ("kundentyp",)) if z["kundentyp"]}


def anonymisierung_regeln():
    """{regel: (aktiv, einstellung)} aus anonymisierung.csv."""
    regeln = {}
    for z in lese("anonymisierung.csv", ("regel", "aktiv", "einstellung")):
        aktiv = z["aktiv"].lower()
        if aktiv not in ("ja", "nein"):
            raise SteuerungsFehler(f"anonymisierung.csv, Regel '{z['regel']}': aktiv muss ja oder nein sein, steht aber '{z['aktiv']}'")
        regeln[z["regel"]] = (aktiv == "ja", z["einstellung"])
    for pflicht in ("muster", "anrede", "namensliste", "llm", "triage"):
        if pflicht not in regeln:
            raise SteuerungsFehler(f"anonymisierung.csv: Regel '{pflicht}' fehlt")
    modus = regeln["anrede"][1] or "mit_name"
    if modus not in ("mit_name", "nur_name"):
        raise SteuerungsFehler(f"anonymisierung.csv, Regel 'anrede': einstellung muss mit_name oder nur_name sein, steht aber '{modus}'")
    regeln["anrede"] = (regeln["anrede"][0], modus)
    return regeln


def anonymisierung_muster():
    """[(name, kompiliertes Muster, Ersetzung)] der aktiven Muster aus anonymisierung_muster.csv."""
    import re

    out = []
    for z in lese("anonymisierung_muster.csv", ("name", "aktiv", "muster", "ersetzung")):
        if z["aktiv"].lower() != "ja":
            continue
        try:
            out.append((z["name"], re.compile(z["muster"]), z["ersetzung"] or None))
        except re.error as e:
            raise SteuerungsFehler(f"anonymisierung_muster.csv, Muster '{z['name']}': ungültiger regulärer Ausdruck ({e})") from None
    return out


# Kopfzeilen der Dateien, die nicht über lese() gelesen werden (qc/daten.py liest banken.csv selbst)
_KOPF_PFLICHT = {"banken.csv": ("BLZ", "PegasusKategorie", "BLZ Bezeichnung")}
_geprueft = {}


def pruefe_dateien(dir_=None):
    """Prüft beim Start alle Dateien in config/ (CSV und TXT): als UTF-8 lesbar, nicht gesperrt, Pflichtspalten da.

    So meldet die Startzelle einen Speicherfehler sofort und verständlich, statt dass ein späterer Schritt mit einem
    technischen Fehler abbricht. Unveränderte Dateien werden nur einmal geprüft.
    """
    ordner = Path(dir_ or CONFIG_DIR)
    for pfad in sorted(list(ordner.glob("*.csv")) + list(ordner.glob("*.txt"))):
        try:
            stand = pfad.stat()
        except OSError:
            continue
        merke = (str(pfad), stand.st_mtime, stand.st_size)
        if _geprueft.get(pfad.name) == merke:
            continue
        try:
            text = fehler.text_lesen(pfad, f"Die Steuerdatei {pfad.name}")
        except fehler.KlarerFehler as e:
            raise SteuerungsFehler(str(e)) from None
        pflicht = _KOPF_PFLICHT.get(pfad.name)
        if pflicht:
            kopf = next((z for z in text.splitlines() if z.strip() and not z.lstrip().startswith("#")), "")
            spalten = [s.strip() for s in kopf.split(";")]
            fehlt = [p for p in pflicht if p not in spalten]
            if fehlt:
                trenner = " Die Datei ist mit Komma statt Semikolon gespeichert." if "," in kopf and ";" not in kopf else ""
                raise SteuerungsFehler(f"{pfad.name}: Spalte(n) {', '.join(fehlt)} fehlen (Kopfzeile: {kopf}).{trenner} "
                                       f"Kopfzeile muss lauten: {';'.join(pflicht)}")
        _geprueft[pfad.name] = merke
