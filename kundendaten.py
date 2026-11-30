"""Kundendaten (Tibco-Kontakte): Abruf je Kontaktmonat per SQL, Zwischenspeicher in data/kundendaten/.

Der Bericht ist kumulativ ab cfg.kontakte_ab. Je Kontaktmonat gibt es eine Datei rbgooe_quick_checks_<Folgemonat>.csv;
nur fehlende Monate werden aus Tibco abgerufen. Bereits geladene Monate holt kontakte_abrufen(cfg, neu_ab="JJJJ-MM")
gezielt neu (z. B. nach einer Änderung der SQL-Abfrage); neu=True holt nur den Berichtsmonat neu.

Jeder Abruf wird geprüft, bevor er die bisherige Datei ersetzt: Platzhalter in der SQL vorhanden, Spalten laut
config/felder_tibco.csv vollständig, mindestens ein Kontakt, Kontaktdaten im richtigen Monat. Schlägt eine Prüfung fehl,
bleibt die bisherige Monatsdatei unverändert.
"""
import csv
from dataclasses import replace
from datetime import date, datetime
from pathlib import Path

from . import fehler, steuerung
from .config import Config
from .sperre import gesperrt

MONATE = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# Diesen Text ersetzt abruf_tibco durch einen Stichtag im Kontaktmonat. Er muss in sql/Quick_Checks_MAFO.sql stehen bleiben.
SQL_PLATZHALTER = "current_date - 28"


class AbrufFehler(RuntimeError):
    """Ein Tibco-Abruf ist unvollständig oder unplausibel; die bisherige Monatsdatei bleibt unverändert."""


def _int(v):
    try:
        return int(float((v or "").strip()))
    except ValueError:
        return None


def _datum(v):
    v = (v or "").strip()[:10]
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(v, fmt).date()
        except ValueError:
            pass
    return None


def _monat_lesen(text, name="neu_ab"):
    """'JJJJ-MM' -> (Jahr, Monat), mit verständlicher Meldung bei Tippfehlern."""
    try:
        j, m = (int(x) for x in str(text).strip().split("-"))
        if not (1 <= m <= 12 and 2000 <= j <= 2100):
            raise ValueError
    except ValueError:
        raise ValueError(f"{name} muss im Format JJJJ-MM stehen, z. B. '2025-09', steht aber '{text}'") from None
    return j, m


def csv_dateien(cfg: Config):
    """Alle zwischengespeicherten Kontaktdateien in data/kundendaten/."""
    return sorted(cfg.kundendaten_dir.glob(cfg.kontakte_muster))


def kontaktdatei(cfg: Config, jahr, monat):
    """Datei für einen Kontaktmonat; der Dateiname trägt den Folgemonat."""
    return cfg.kundendaten_dir / f"rbgooe_quick_checks_{jahr + (monat == 12)}{monat % 12 + 1:02d}.csv"


def kontaktmonate(cfg: Config):
    """[(Jahr, Monat)] von cfg.kontakte_ab bis zum Berichtsmonat."""
    j, m = (int(x) for x in cfg.kontakte_ab.split("-"))
    ende = cfg.jahr_monat
    monate = []
    while (j, m) <= ende:
        monate.append((j, m))
        j, m = (j + 1, 1) if m == 12 else (j, m + 1)
    return monate


def fehlende_monate(cfg: Config):
    return [(j, m) for j, m in kontaktmonate(cfg) if not kontaktdatei(cfg, j, m).exists()]


@gesperrt("Tibco-Abruf")
def kontakte_abrufen(cfg: Config, neu=False, neu_ab=None, log=print):
    """Ruft alle fehlenden Kontaktmonate aus Tibco ab.

    neu=True: der Berichtsmonat wird zusätzlich erneut geholt.
    neu_ab="JJJJ-MM": alle Monate ab diesem Monat bis zum Berichtsmonat werden erneut geholt (z. B. nach einer
    SQL-Änderung). Die bisherige Datei eines Monats wird erst ersetzt, wenn sein neuer Abruf vollständig und geprüft ist.
    """
    offen = fehlende_monate(cfg)
    if neu and cfg.jahr_monat not in offen:
        offen.append(cfg.jahr_monat)
    if neu_ab:
        ab = _monat_lesen(neu_ab)
        if ab > cfg.jahr_monat:
            raise ValueError(f"neu_ab {neu_ab} liegt nach dem Berichtsmonat {cfg.monat}")
        offen += [(j, m) for j, m in kontaktmonate(cfg) if (j, m) >= ab and (j, m) not in offen]
    offen.sort()
    if offen:
        log(f"Abruf aus Tibco für {len(offen)} Kontaktmonat(e): " + ", ".join(f"{j}-{m:02d}" for j, m in offen)
            + " (je Monat einige Minuten)")
    for j, m in offen:
        ziel, n = abruf_tibco(replace(cfg, monat=f"{j}-{m:02d}"), log=log)
        log(f"Kontaktmonat {j}-{m:02d}: {n} Kontakte -> {ziel.name}")
    if not offen:
        log(f"Alle {len(kontaktmonate(cfg))} Kontaktmonate liegen vor.")
    return offen


def sql_fuer_monat(cfg: Config):
    """SQL-Text für den Kontaktmonat cfg.monat; bricht ab, wenn der Platzhalter in der SQL fehlt."""
    j, m = cfg.jahr_monat
    stichtag = date(j, m, 15).isoformat()
    if not cfg.sql_datei.exists():
        raise AbrufFehler(f"Die SQL-Abfrage {cfg.sql_datei.name} fehlt in {cfg.sql_datei.parent}. Sicherung aus 99_Archiv zurückholen.")
    text = fehler.text_lesen(cfg.sql_datei, f"Die SQL-Abfrage {cfg.sql_datei.name}")
    if SQL_PLATZHALTER not in text:
        raise AbrufFehler(
            f"In {cfg.sql_datei.name} steht der Text '{SQL_PLATZHALTER}' nicht mehr. Über ihn wählt die Pipeline den "
            f"Kontaktmonat; ohne ihn käme jeder Abruf mit demselben Monat zurück. Den Text in der SQL wieder einsetzen "
            f"(wörtlich, mit Leerzeichen), dort wo der Monat gefiltert wird.")
    return text.replace(SQL_PLATZHALTER, f"cast('{stichtag}' as date)")


def pruefe_abruf(cfg: Config, datei: Path, spalten, n):
    """Prüft eine frisch abgerufene Monatsdatei. Gibt Hinweise zurück; bei echten Fehlern AbrufFehler."""
    sp = steuerung.felder("felder_tibco.csv", ("system",))
    steuerung.pruefe_spalten(f"Tibco-Abruf {cfg.monat}", spalten, sp, "felder_tibco.csv")
    if n == 0:
        raise AbrufFehler(f"Tibco hat für {cfg.monat} keine Kontakte geliefert. Verbindung, Kampagne und Filter in "
                          f"{cfg.sql_datei.name} prüfen; die bisherige Datei bleibt unverändert.")
    j, m = cfg.jahr_monat
    im_monat = ausserhalb = ohne_datum = 0
    with fehler.datei(datei, f"Der Tibco-Abruf {datei.name}"), open(datei, encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f, delimiter=";"):
            d = _datum(r.get(sp["kontaktdatum"]))
            if d is None:
                ohne_datum += 1
            elif (d.year, d.month) == (j, m):
                im_monat += 1
            else:
                ausserhalb += 1
    if im_monat == 0:
        raise AbrufFehler(f"Keiner der {n} Kontakte aus Tibco liegt im Monat {cfg.monat}. Vermutlich greift die "
                          f"Monatswahl in {cfg.sql_datei.name} nicht (Text '{SQL_PLATZHALTER}').")
    hinweise = []
    if ausserhalb:
        hinweise.append(f"{ausserhalb} von {n} Kontakten liegen außerhalb von {cfg.monat}")
    if ohne_datum:
        hinweise.append(f"{ohne_datum} von {n} Kontakten ohne lesbares Kontaktdatum")
    return hinweise


def abruf_tibco(cfg: Config, log=print):
    """Führt Quick_Checks_MAFO.sql für den Kontaktmonat cfg.monat über den ODBC-DSN tibco_dv aus.

    Die SQL arbeitet mit `current_date - 28`; hier wird ein Stichtag mitten im Monat eingesetzt,
    damit das Ergebnis nicht vom Ausführungsdatum abhängt. Das Ergebnis wird zuerst als .part geschrieben und geprüft
    (pruefe_abruf); erst danach ersetzt es die Monatsdatei.
    """
    import pyodbc

    sql = sql_fuer_monat(cfg)
    j, m = cfg.jahr_monat
    ziel = kontaktdatei(cfg, j, m)
    cfg.kundendaten_dir.mkdir(parents=True, exist_ok=True)
    teil = ziel.with_name(ziel.name + ".part")  # erst nach vollständigem und geprüftem Abruf umbenennen
    try:
        conn = pyodbc.connect("DSN=tibco_dv")
    except pyodbc.Error as e:
        raise fehler.klar(f"Kontaktmonat {cfg.monat}: " + fehler.tibco_text(e, "Verbindung"), e) from None
    try:
        with conn:
            cur = conn.cursor()
            cur.execute(sql)
            spalten = [c[0] for c in cur.description]
            with fehler.datei(teil, "Die Kontaktdatei"), open(teil, "w", encoding="utf-8", newline="") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(spalten)
                n = 0
                for row in cur:
                    w.writerow(row)
                    n += 1
        hinweise = pruefe_abruf(cfg, teil, spalten, n)
    except Exception as e:
        _wegraeumen(teil)
        if isinstance(e, pyodbc.Error):
            raise fehler.klar(f"Kontaktmonat {cfg.monat}: " + fehler.tibco_text(e, "Abfrage"), e) from None
        raise
    for h in hinweise:
        log(f"Hinweis Kontaktmonat {cfg.monat}: {h}")
    with fehler.datei(ziel, f"Die Kontaktdatei {ziel.name}"):
        teil.replace(ziel)
    return ziel, n


def _wegraeumen(pfad):
    """Löscht eine halb geschriebene .part-Datei; scheitert das, bleibt sie liegen (stört nicht, wird überschrieben)."""
    try:
        pfad.unlink()
    except OSError:
        pass


def altersgruppe(alter, gruppen=None):
    if alter is None:
        return None
    for ab, name in gruppen or steuerung.altersgruppen():
        if alter >= ab:
            return name
    return None


def lade_kontakte(cfg: Config, banken):
    """Kontakte bis Ende des Berichtsmonats, indiziert über 'BLZ|KundenId' (BLZ nach Zusammenlegung)."""
    fehlend = fehlende_monate(cfg)
    if fehlend:
        raise FileNotFoundError("Kontaktmonate fehlen in data/kundendaten/: " + ", ".join(f"{j}-{m:02d}" for j, m in fehlend)
                                + ". Abruf mit qc.kundendaten.kontakte_abrufen(cfg) (Notebook Schritt 2).")
    sp = steuerung.felder("felder_tibco.csv", ("system",))
    zusammen = cfg.zusammenlegung
    kundentypen = steuerung.kundentypen()
    gruppen = steuerung.altersgruppen()
    kontakte = {}
    for datei in csv_dateien(cfg):
        with fehler.datei(datei, f"Die Kontaktdatei {datei.name}"), open(datei, encoding="utf-8-sig", newline="") as f:
            leser = csv.DictReader(f, delimiter=";")
            steuerung.pruefe_spalten(datei.name, leser.fieldnames or [], sp, "felder_tibco.csv")
            for r in leser:
                kontakt = _datum(r[sp["kontaktdatum"]])
                if kontakt is None or kontakt > cfg.ende or r[sp["kundentyp"]] not in kundentypen:
                    continue
                geb = _datum(r[sp["geburtsdatum"]])
                alter = int((kontakt - geb).days / 365.25 + 0.5) if geb else None
                blz = r[sp["blz"]].strip()
                blz = zusammen.get(blz, blz)
                key = f"{blz}|{int(r[sp['kundennr']])}"
                kontakte.setdefault(key, []).append({
                    "BLZ": blz,
                    "KST": _int(r[sp["kostenstelle"]]),
                    "ReferentId": _int(r[sp["referent"]]),
                    "Kontaktdatum": kontakt,
                    "Geschlecht": r[sp["geschlecht"]].strip().capitalize(),
                    "KundenTyp": r[sp["kundentyp"]],
                    "Alter": alter,
                    "Altersgruppe": altersgruppe(alter, gruppen),
                    "PegasusKategorie": banken.get(blz, (None, None))[0],
                    "Jahr": kontakt.year,
                    "Quartal": f"Q{(kontakt.month - 1) // 3 + 1}",
                    "Monat": MONATE[kontakt.month - 1],
                    "KW": f"{kontakt.isocalendar()[1]:02d}",
                })
    return kontakte
