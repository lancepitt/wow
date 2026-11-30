"""Empfängerliste data/versand/empfaenger.csv aus der RAITEC-Liste der Ansprechpartner neu aufbauen.

Quelle: data/versand/RAITEC Data-Hub_Ansprechpartner.xlsx (Download aus dem RAITEC Data-Hub, Name gleich lassen).
Übernommen werden nur Personen mit einer Rolle aus config/empfaenger_rollen.csv. Jede Adresse kommt je Bank nur einmal vor
(Personen mit mehreren Rollen stehen in RAITEC mehrfach). Banken in BANKEN_OHNE_STANDARDMAIL (34000) werden nicht übernommen.

Anrede: zuerst config/anreden_korrektur.csv (je E-Mail-Adresse, bleibt bei jedem Neuaufbau erhalten), sonst über den
Vornamen: steht er nur in config/vornamen_frau.txt, wird es „Sehr geehrte Frau <Nachname>“, nur in config/vornamen_herr.txt
„Sehr geehrter Herr <Nachname>“. Unbekannte oder in beiden Listen stehende Vornamen bekommen die neutrale Anrede und stehen
im Protokoll oben. Dann den Vornamen in die passende Liste eintragen oder die Person in anreden_korrektur.csv aufnehmen.

art: folge, wenn die Bank schon in einem früheren Monat einen Bericht bekommen hat (02_Ergebnisse oder output/), sonst wie in
der bisherigen empfaenger.csv, sonst erst.

Die bisherige empfaenger.csv wird vorher nach data/versand/archiv/ kopiert. Das Protokoll mit jeder RAITEC-Zeile und der
Entscheidung steht in output/<Monat>/Versand/empfaenger_aufbau.csv.
"""
import csv
import re
import shutil
from datetime import datetime
from pathlib import Path

from . import fehler, steuerung
from .config import Config
from .sperre import gesperrt
from .versand import ANREDE_NEUTRAL

RAITEC_DATEI = "RAITEC Data-Hub_Ansprechpartner.xlsx"
# Spaltennamen der RAITEC-Liste; je Feld werden alle genannten Namen akzeptiert (der Data-Hub hat die BLZ-Spalte schon
# als "Firma-Kurz" und als "BLZ" geliefert). Neue Bezeichnung hier hinten anfügen.
SPALTEN = {"blz": ("Firma-Kurz", "BLZ"), "rolle": ("Rolle",), "nachname": ("Nachname",), "vorname": ("Vorname",),
           "email": ("E-Mail", "EMail", "E-Mail-Adresse")}
_KLEIN = {"von", "van", "de", "der", "den", "zu", "zur", "und", "di", "da", "del"}


def _liste(name):
    pfad = steuerung.CONFIG_DIR / name
    if not pfad.exists():
        raise steuerung.SteuerungsFehler(f"{name}: Datei fehlt in {pfad.parent}")
    try:
        text = fehler.text_lesen(pfad, f"Die Liste {name}")
    except fehler.KlarerFehler as e:
        raise steuerung.SteuerungsFehler(str(e)) from None
    return {z.strip().casefold() for z in text.splitlines() if z.strip() and not z.lstrip().startswith("#")}


def rollen():
    werte = [z["rolle"] for z in steuerung.lese("empfaenger_rollen.csv", ("rolle",)) if z["rolle"]]
    if not werte:
        raise steuerung.SteuerungsFehler("empfaenger_rollen.csv: keine Rolle eingetragen")
    return {r.casefold() for r in werte}


def korrekturen():
    """{email: briefanrede} aus config/anreden_korrektur.csv."""
    return {z["email"].casefold(): z["briefanrede"] for z in steuerung.lese("anreden_korrektur.csv", ("email", "briefanrede"))
            if z["email"]}


def nachname_schreiben(nachname):
    """HUBER -> Huber, MÜLLER-LEITNER -> Müller-Leitner, VON DER HEIDE -> von der Heide, O'BRIEN -> O'Brien."""
    teile = re.split(r"(\s+|-)", " ".join(str(nachname).split()))
    worte = [i for i, t in enumerate(teile) if t.strip() not in ("", "-")]
    out = []
    for i, t in enumerate(teile):
        if i not in worte:
            out.append(t)
        elif t.casefold() in _KLEIN and i != worte[-1]:
            out.append(t.lower())
        else:
            out.append("'".join(x[:1].upper() + x[1:].lower() for x in t.split("'")))
    return "".join(out)


def geschlecht(vorname, frau, herr):
    """'frau', 'herr' oder '' (unbekannt/mehrdeutig). Prüft den ganzen Vornamen, dann den ersten Teil (Anna Maria -> Anna)."""
    v = " ".join(str(vorname or "").split()).casefold()
    for kandidat in (v, re.split(r"[\s-]", v)[0] if v else ""):
        if not kandidat:
            continue
        f, h = kandidat in frau, kandidat in herr
        if f != h:
            return "frau" if f else "herr"
        if f and h:
            return ""
    return ""


def briefanrede(vorname, nachname, frau, herr):
    """(briefanrede, quelle)."""
    g = geschlecht(vorname, frau, herr)
    nn = nachname_schreiben(nachname)
    if g == "frau" and nn:
        return f"Sehr geehrte Frau {nn}", "Vorname (Liste Frau)"
    if g == "herr" and nn:
        return f"Sehr geehrter Herr {nn}", "Vorname (Liste Herr)"
    return ANREDE_NEUTRAL, "Vorname unbekannt: neutral"


def _blz(wert):
    if wert is None:
        return ""
    if isinstance(wert, float) and wert.is_integer():
        wert = int(wert)
    return str(wert).strip()


def _kopf_index(zeile):
    """{feld: Spaltennummer}, wenn die Zeile für jedes Feld einen der Namen aus SPALTEN enthält, sonst None."""
    kopf = [str(c).strip() if c is not None else "" for c in zeile]
    idx = {}
    for feld, namen in SPALTEN.items():
        treffer = [kopf.index(n) for n in namen if n in kopf]
        if not treffer:
            return None
        idx[feld] = treffer[0]
    return idx


def lese_raitec(pfad: Path):
    """Zeilen der RAITEC-Liste als Dicts. Gesucht wird in jedem Blatt in den ersten 20 Zeilen nach der Kopfzeile."""
    wb = fehler.excel_lesen(pfad, "Die RAITEC-Liste", read_only=True, data_only=True)
    try:
        blaetter = [(ws.title, list(ws.iter_rows(values_only=True))) for ws in wb.worksheets]
    finally:
        wb.close()
    for _, zeilen in blaetter:
        for i, z in enumerate(zeilen[:20]):
            idx = _kopf_index(z)
            if idx is None:
                continue
            daten = []
            for nr, r in enumerate(zeilen[i + 1:], start=i + 2):
                if not any(c not in (None, "") for c in r):
                    continue
                roh = {k: (r[j] if j < len(r) else None) for k, j in idx.items()}
                wert = {k: ("" if v is None else str(v).strip()) for k, v in roh.items()}
                wert["blz"] = _blz(roh["blz"])
                wert["zeile"] = nr
                daten.append(wert)
            return daten
    erwartet = "; ".join(" oder ".join(n) for n in SPALTEN.values())
    raise ValueError(f"{pfad.name}: keine Kopfzeile mit den Spalten {erwartet} in den ersten 20 Zeilen eines Blatts "
                     f"(Blätter: {', '.join(b for b, _ in blaetter)}). Hat RAITEC das Format geändert? Datei in Excel ansehen; "
                     f"neue Spaltennamen in qc/empfaenger.py bei SPALTEN ergänzen.")


def _hatte_bericht(cfg: Config):
    """BLZ, die in einem Monat vor cfg.monat einen Bericht bekommen haben (Dateien <BLZ>_Bericht... in Ablage oder output)."""
    blz = set()
    for wurzel in (cfg.ablage_dir, cfg.output_dir.parent):
        if not wurzel.exists():
            continue
        for monat in wurzel.iterdir():
            if monat.is_dir() and re.fullmatch(r"\d{4}-\d{2}", monat.name) and monat.name < cfg.monat:
                for p in monat.rglob("*_Bericht_*"):
                    blz.add(p.name.split("_")[0])
    return blz


def lese_bisherige(pfad: Path):
    """{blz: art} aus der bisherigen empfaenger.csv (folge gewinnt)."""
    art = {}
    if pfad.exists():
        with fehler.datei(pfad, "Die bisherige Empfängerliste"), open(pfad, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f, delimiter=";"):
                b, a = (r.get("blz") or "").strip(), (r.get("art") or "").strip()
                if b and a in ("erst", "folge") and art.get(b) != "folge":
                    art[b] = a
    return art


@gesperrt("Empfängerliste")
def aus_raitec(cfg: Config, datei=None, trocken=False, log=print):
    """Baut data/versand/empfaenger.csv aus der RAITEC-Liste neu auf. trocken=True: nur Protokoll, empfaenger.csv bleibt.

    Gibt eine Zusammenfassung zurück (Anzahlen, Banken, unbekannte Vornamen).
    """
    pfad = Path(datei) if datei else cfg.versand_dir / RAITEC_DATEI
    if not pfad.exists():
        raise FileNotFoundError(f"{pfad} fehlt. Die Liste im RAITEC Data-Hub (Ansprechpartner) herunterladen und unter diesem "
                                f"Namen in {pfad.parent} speichern.")
    rolle_ok, frau, herr, korr = rollen(), _liste("vornamen_frau.txt"), _liste("vornamen_herr.txt"), korrekturen()
    ohne_mail = {str(b) for b in cfg.banken_ohne_standardmail}
    ziel = cfg.versand_dir / "empfaenger.csv"
    art_alt, hatte = lese_bisherige(ziel), _hatte_bericht(cfg)

    protokoll, liste, gesehen = [], [], {}
    for r in lese_raitec(pfad):
        email = r["email"].strip()
        eintrag = {"zeile": r["zeile"], "blz": r["blz"], "rolle": r["rolle"], "vorname": r["vorname"], "nachname": r["nachname"],
                   "email": email, "briefanrede": "", "anrede_quelle": "", "art": "", "ergebnis": ""}
        protokoll.append(eintrag)
        if r["rolle"].casefold() not in rolle_ok:
            eintrag["ergebnis"] = "Rolle nicht in empfaenger_rollen.csv"
            continue
        if not r["blz"].isdigit():
            eintrag["ergebnis"] = "keine BLZ"
            continue
        if r["blz"] in ohne_mail:
            eintrag["ergebnis"] = "Bank ohne Standardmail (eigene Mail)"
            continue
        if "@" not in email:
            eintrag["ergebnis"] = "keine E-Mail-Adresse"
            continue
        schluessel = (r["blz"], email.casefold())
        if schluessel in gesehen:
            eintrag["ergebnis"] = f"doppelt (schon in Zeile {gesehen[schluessel]})"
            continue
        gesehen[schluessel] = r["zeile"]
        if email.casefold() in korr:
            anrede, quelle = korr[email.casefold()], "anreden_korrektur.csv"
        else:
            anrede, quelle = briefanrede(r["vorname"], r["nachname"], frau, herr)
        art = "folge" if r["blz"] in hatte else art_alt.get(r["blz"], "erst")
        eintrag.update(briefanrede=anrede, anrede_quelle=quelle, art=art, ergebnis="übernommen")
        liste.append({"blz": r["blz"], "email": email, "briefanrede": anrede, "art": art})

    if not liste:
        raise ValueError(f"Aus {pfad.name} wurde niemand übernommen. Rollen in config/empfaenger_rollen.csv mit der Spalte Rolle "
                         f"vergleichen; Protokoll nicht geschrieben, empfaenger.csv unverändert.")
    liste.sort(key=lambda z: (z["blz"], z["email"].casefold()))
    protokoll.sort(key=lambda z: (z["ergebnis"] != "übernommen" or z["anrede_quelle"] != "Vorname unbekannt: neutral",
                                  z["ergebnis"] != "übernommen", z["blz"], z["zeile"]))
    ordner = cfg.output_dir / "Versand"
    ordner.mkdir(parents=True, exist_ok=True)
    with fehler.datei(ordner / "empfaenger_aufbau.csv", "Das Protokoll empfaenger_aufbau.csv"), \
            open(ordner / "empfaenger_aufbau.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(protokoll[0]), delimiter=";")
        w.writeheader()
        w.writerows(protokoll)

    unbekannt = sorted({z["vorname"] for z in protokoll if z["anrede_quelle"] == "Vorname unbekannt: neutral"})
    doppelt = sum(1 for z in protokoll if z["ergebnis"].startswith("doppelt"))
    mehrfach = {}
    for z in liste:
        mehrfach.setdefault(z["email"].casefold(), set()).add(z["blz"])
    mehrere_banken = sorted(e for e, b in mehrfach.items() if len(b) > 1)
    erst = sorted({z["blz"] for z in liste if z["art"] == "erst"})
    zusammen = {"raitec_zeilen": len(protokoll), "empfaenger": len(liste), "banken": len({z["blz"] for z in liste}),
                "doppelt_entfernt": doppelt, "vornamen_unbekannt": unbekannt, "erstbericht": erst,
                "adresse_bei_mehreren_banken": len(mehrere_banken), "trocken": trocken}

    if not trocken:
        if ziel.exists():
            archiv = cfg.versand_dir / "archiv"
            archiv.mkdir(exist_ok=True)
            shutil.copy2(ziel, archiv / f"empfaenger_{datetime.now():%Y%m%d-%H%M%S}.csv")
        with fehler.datei(ziel, "Die Empfängerliste empfaenger.csv"), open(ziel, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["blz", "email", "briefanrede", "art"], delimiter=";")
            w.writeheader()
            w.writerows(liste)
    log(f"RAITEC: {len(protokoll)} Zeilen -> {len(liste)} Empfänger für {zusammen['banken']} Banken "
        f"({doppelt} doppelte Einträge entfernt){' | TROCKEN, empfaenger.csv unverändert' if trocken else f' | {ziel}'}")
    log(f"Erstbericht (noch nie ein Bericht): {', '.join(erst) or '-'}")
    if unbekannt:
        log(f"Neutrale Anrede, Vorname in keiner oder beiden Listen ({len(unbekannt)}): {', '.join(unbekannt)}. "
            f"In config/vornamen_frau.txt bzw. vornamen_herr.txt eintragen und Zelle erneut ausführen.")
    if mehrere_banken:
        log(f"Hinweis: {len(mehrere_banken)} Adresse(n) stehen bei mehreren Banken und bekommen je Bank eine Mail.")
    log(f"Protokoll (jede RAITEC-Zeile, Auffällige oben): {ordner / 'empfaenger_aufbau.csv'}")
    return zusammen
