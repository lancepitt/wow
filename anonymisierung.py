"""Anonymisierung der Freitexte: Textmuster, Anrede, Namensliste, optional LLM (Azure-Endpunkt), Freigabe durch einen Menschen.

Was wie anonymisiert wird, steuert der Fachbereich in config/anonymisierung.csv und config/anonymisierung_muster.csv
(siehe docs/Anonymisierung.md); llm und pruefung lassen sich im Notebook für einen Lauf überschreiben.
Zugang über .env (nur Variablennamen, keine Werte im Code), nur nötig wenn llm aktiv ist:
AZURE_OPENAI_API_KEY, AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_DEPLOYMENT, optional AZURE_OPENAI_API_VERSION.

Freigabe (Regel pruefung = ja): Jeder neue Text landet nach Regeln und optional LLM in der Prüfdatei
data/anonymisierung/pruefung/freigabe_<Umfrage>.xlsx. Ein Mensch liest jede Zeile, korrigiert übersehene Namen direkt im Text
und setzt in der Spalte "geprüft" ein x. freigabe_uebernehmen(cfg) übernimmt die Texte in den Bestand; erst danach gilt die
Anonymisierung als vollständig und die Berichte zeigen Freitexte. Gibt es offene Zeilen, öffnet sich die Prüfdatei in Excel.

Geschlecht (config/anonymisierung_geschlecht.csv): Wörter, die das Geschlecht einer Person verraten (er, ihm, seine, ihre usw.),
werden in neuen Texten durch beide Formen ersetzt (er/sie, seine/ihre). Rollenwörter aus config/anonymisierung_rollen.csv
(Berater, Beraterin, Kundenbetreuer usw.) werden samt Artikel davor neutral (die Beraterin -> der/die Berater/in),
ein Adjektiv davor bekommt beide Endungen (mein gewohnter Berater -> mein/e gewohnte/r Berater/in),
ebenso eine Anrede ohne Namen (der Herr, Hr., die Frau -> der/die Herr/Frau). Mit KI macht das Sprachmodell zusätzlich
alles neutral, was die Regeln nicht eindeutig erkennen (z. B. sie für eine einzelne Person).
Mehrdeutige Wörter (sie, ihr, sein, Mann, nicht gelistete Rollen) ersetzt keine Regel, sie stehen als Hinweis in der Prüfdatei.
"""
import csv
import hashlib
import json
import os
import re
import time
from collections import Counter
from datetime import datetime

import requests

from . import fehler
from . import regeln as rg
from . import steuerung
from .config import ZUGANG_PROFIL, Config, text_spalten, zugang_laden
from .sperre import gesperrt
from .regeln import pre_mask, rest_pii  # noqa: F401

PROMPT_VERSION = "7-adjektiv"  # bei Änderung des Prompts erhöhen: der Cache gilt dann nicht mehr

SYSTEM_PROMPT = """Du bist ein Datenschutz-Redakteur einer Bank. Die Texte sind Antworten von Kund:innen aus einer Befragung.
Aufgabe 1 (Namen): Ersetze die Namen von Personen (Kund:innen und Mitarbeiter:innen: Vornamen, Nachnamen, auch klein oder in Großbuchstaben geschrieben) durch den Platzhalter [anonymisiert].
- Steht vor dem Namen eine Anrede (Herr, Herrn, Frau, Hr., Hr, Hrn., Fr., Frl., in jeder Schreibweise) oder ein Titel (Mag., Dr., Ing., Dipl.-Ing., Mag.(FH) usw.), ersetze Anrede, Titel und Namen zusammen durch ein einziges [anonymisiert].
- Schon vorhandenes [anonymisiert] bleibt, steht davor noch eine Anrede, gehört sie mit hinein.
Aufgabe 2 (Geschlecht): Nichts im Text soll verraten, ob eine einzelne Person (Berater:in, Mitarbeiter:in, Kund:in) ein Mann oder eine Frau ist.
- Anrede ohne Namen wird zu Herr/Frau, der Artikel davor zu beiden Formen: der Herr, die Frau, Hr., die Dame -> der/die Herr/Frau.
- Pronomen für eine einzelne Person in beiden Formen: er, sie -> er/sie; ihm, ihr -> ihm/ihr; ihn, sie -> ihn/sie; sein, ihr -> sein/ihr; seine, ihre -> seine/ihre (ebenso seinen/ihren, seinem/ihrem, seiner/ihrer, seines/ihres).
- Rollen in beiden Formen mit Schrägstrich, Artikel davor ebenso: die Beraterin, der Berater -> der/die Berater/in; die Berater -> die Berater/innen; meinem Berater -> meinem/meiner Berater/in.
- Auch ein Adjektiv vor der Rolle bekommt beide Endungen, wenn sie sich unterscheiden: mein gewohnter Berater, meine gewohnte Beraterin -> mein/e gewohnte/r Berater/in; ein netter Berater -> ein/e nette/r Berater/in; einen netten Berater -> einen/eine nette/n Berater/in; kompetenter Berater -> kompetente/r Berater/in. Gleich bleibt es, wo beide Formen gleich enden (der/die nette Berater/in, mit meinem/meiner netten Berater/in).
- Schreibweise genau so: Schrägstrich ohne Leerzeichen, nach dem Schrägstrich klein weiter (Der/die, Er/sie), kurze Formen
  mein/e, ein/e, kein/e, Kolleg/in, Kund/in, Kolleg/innen, Kund/innen.
- Unverändert bleiben: die Höflichkeitsform (Sie, Ihr, Ihre als Anrede des Lesers), sie/ihr/ihre für mehrere Personen oder für die Bank, Filiale oder ein anderes Ding, und Formen, die schon einen Schrägstrich haben (er/sie, Berater/in).
Regeln:
- Verändere sonst nichts: Adressen, Orte, Firmen- und Bankennamen, Produktnamen, Zahlen, Datumsangaben und alle anderen Wörter bleiben unverändert.
- Rollen- und Berufsbezeichnungen (Mitarbeiter, Berater, Kunde, Geschäftsleiter usw.) sind keine Namen und werden nicht zu [anonymisiert].
- Sprache, Rechtschreibung, Zeichensetzung und Zeilenumbrüche unverändert lassen. Nichts ergänzen, nichts übersetzen, nichts bewerten.
- Ein Text ohne Namen und ohne Hinweis auf das Geschlecht wird unverändert zurückgegeben.
- Antwort ausschließlich als JSON: {"items":[{"id":<int>,"text":"<Text>"}, ...]} in der Reihenfolge der Eingabe.
"""


def _schluessel(text, deployment=""):
    # Modell und Prompt-Version sind Teil des Schlüssels, damit eine Änderung nie alte Ergebnisse wiederverwendet
    return hashlib.sha256(f"{deployment}|{PROMPT_VERSION}|{text}".encode("utf-8")).hexdigest()


class _AnthropicClient:
    """Claude-Deployments laufen über die Anthropic-Messages-Schnittstelle desselben Azure-Endpoints."""

    def __init__(self, endpoint, key):
        self.url = endpoint.rstrip("/") + "/anthropic/v1/messages"
        self.headers = {"x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json"}

    def nachricht(self, deployment, system, user):
        r = requests.post(self.url, headers=self.headers, timeout=120, json={
            "model": deployment, "max_tokens": 8000, "system": system,
            "messages": [{"role": "user", "content": user}],
        })
        if not r.ok:
            raise RuntimeError(f"Claude-Aufruf fehlgeschlagen: HTTP {r.status_code} {r.text[:200]}")
        data = r.json()
        text = "".join(b.get("text", "") for b in data["content"] if b.get("type") == "text")
        u = data.get("usage", {})
        return text, u.get("input_tokens", 0) + u.get("output_tokens", 0)


def _client():
    zugang_laden()
    fehlt = [k for k in ("AZURE_OPENAI_API_KEY", "AZURE_OPENAI_ENDPOINT", "AZURE_OPENAI_DEPLOYMENT") if not os.environ.get(k)]
    if fehlt:
        raise RuntimeError(f"Fehlende Zugangsdaten ({', '.join(fehlt)}). Eintragen in {ZUGANG_PROFIL} (Vorlage: .env.example)")
    deployment = os.environ["AZURE_OPENAI_DEPLOYMENT"]
    if deployment.lower().startswith("claude"):
        return _AnthropicClient(os.environ["AZURE_OPENAI_ENDPOINT"], os.environ["AZURE_OPENAI_API_KEY"]), deployment
    from openai import AzureOpenAI

    client = AzureOpenAI(
        api_key=os.environ["AZURE_OPENAI_API_KEY"],
        api_version=os.environ.get("AZURE_OPENAI_API_VERSION", "2024-12-01-preview"),
        azure_endpoint=os.environ["AZURE_OPENAI_ENDPOINT"],
    )
    return client, deployment


def _json_aus_text(text):
    """Claude kennt keinen JSON-Modus: erstes JSON-Objekt aus der Antwort holen."""
    m = re.search(r"\{.*\}", text, re.S)
    return json.loads(m.group(0))


def _llm_batch(client, deployment, texte):
    payload = {"items": [{"id": i, "text": t} for i, t in enumerate(texte)]}
    if isinstance(client, _AnthropicClient):
        inhalt, tokens = client.nachricht(deployment, SYSTEM_PROMPT, json.dumps(payload, ensure_ascii=False))
        data = _json_aus_text(inhalt)
    else:
        optionen = {}
        # gpt-5- und o-Modelle akzeptieren keine eigene Temperatur
        if not re.match(r"(?i)(gpt-5|o\d)", deployment):
            optionen["temperature"] = 0.0
        resp = client.chat.completions.create(
            model=deployment,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
            ],
            **optionen,
        )
        data = json.loads(resp.choices[0].message.content)
        tokens = resp.usage.total_tokens
    out = {item["id"]: item["text"] for item in data.get("items", [])}
    if set(out) != set(range(len(texte))):
        raise ValueError("LLM-Antwort passt nicht zur Eingabe")
    return [out[i] for i in range(len(texte))], tokens


def _lies_cache(cfg: Config, log=print):
    """Zwischenspeicher der KI-Ergebnisse. Ist er beschädigt, wird er beiseitegelegt und neu begonnen (kostet nur KI-Aufrufe)."""
    if not cfg.cache_datei.exists():
        return {}
    try:
        with fehler.datei(cfg.cache_datei, "Der KI-Zwischenspeicher"):
            return json.loads(cfg.cache_datei.read_text(encoding="utf-8"))
    except ValueError:
        kaputt = cfg.cache_datei.with_name(f"cache_beschaedigt_{datetime.now():%Y%m%d_%H%M%S}.json")
        cfg.cache_datei.replace(kaputt)
        log(f"   Hinweis: KI-Zwischenspeicher war beschädigt, beiseitegelegt als {kaputt.name}; es wird neu begonnen.")
        return {}


def _lade(cfg: Config):
    if not cfg.survey_csv.exists():
        raise fehler.KlarerFehler(f"Der LimeSurvey-Export {cfg.survey_csv.name} fehlt in {cfg.survey_csv.parent}. "
                                  f"Erst Schritt 1 ausführen.")
    with fehler.datei(cfg.survey_csv, f"Der LimeSurvey-Export {cfg.survey_csv.name}"), \
            open(cfg.survey_csv, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f, delimiter=";")
        spalten = reader.fieldnames
        zeilen = list(reader)
    return spalten, zeilen, [c for c in spalten if c in text_spalten()]


def lade_bestand(cfg: Config):
    """Bereits anonymisierte Texte: {(Antwort-ID, Spalte): Text}."""
    if not cfg.anonym_bestand.exists():
        return {}
    was = f"Der Bestand {cfg.anonym_bestand.name}"
    with fehler.datei(cfg.anonym_bestand, was), open(cfg.anonym_bestand, encoding="utf-8-sig", newline="") as f:
        leser = csv.DictReader(f, delimiter=";")
        fehlt = [k for k in ("id", "spalte", "text") if k not in (leser.fieldnames or [])]
        if fehlt:
            raise fehler.KlarerFehler(f"{was} hat nicht die Kopfzeile id;spalte;text (gelesen: {';'.join(leser.fieldnames or [])}). "
                                      f"Die Datei wurde vermutlich in Excel gespeichert. Sicherung aus 99_Archiv zurückholen "
                                      f"oder Entwickler fragen; den Bestand nur im Editor bearbeiten.")
        return {(r["id"], r["spalte"]): r["text"] for r in leser}


def _speichere_bestand(cfg: Config, bestand):
    cfg.anonym_bestand.parent.mkdir(parents=True, exist_ok=True)
    with fehler.datei(cfg.anonym_bestand, f"Der Bestand {cfg.anonym_bestand.name}"), \
            open(cfg.anonym_bestand, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";", quoting=csv.QUOTE_ALL)
        w.writerow(["id", "spalte", "text"])
        for (i, c), t in sorted(bestand.items(), key=lambda x: (int(x[0][0]), x[0][1])):
            w.writerow([i, c, t])


def importiere_bestand(cfg: Config, excel=None):
    """Übernimmt die bisher anonymisierten Texte aus der Excel der Fachabteilung (nur Lesezugriff)."""
    import openpyxl

    wb = fehler.excel_lesen(excel or cfg.anonym_excel, "Die bisherige Excel mit Befragungsdaten", read_only=True, data_only=True)
    zeilen = wb[wb.sheetnames[0]].iter_rows(values_only=True)
    kopf = [str(c or "").split(".")[0].strip() for c in next(zeilen)]
    idx = {k: i for i, k in enumerate(kopf)}
    bestand = lade_bestand(cfg)
    neu = 0
    for r in zeilen:
        if r[idx["id"]] is None:
            continue
        rid = str(int(float(r[idx["id"]])))
        for c in text_spalten():
            if c in idx and r[idx[c]] is not None and str(r[idx[c]]).strip():
                if (rid, c) not in bestand:
                    bestand[(rid, c)] = str(r[idx[c]]).strip()
                    neu += 1
    cfg.anonym_bestand.parent.mkdir(parents=True, exist_ok=True)
    _speichere_bestand(cfg, bestand)
    return {"neu_importiert": neu, "bestand_gesamt": len(bestand)}


def steuerung_aus_config(**ueberschreibe):
    """Wirksame Regeln: {namensliste, muster (Liste), anrede (None, 'mit_name', 'nur_name'), llm, triage, pruefung, geschlecht}.

    Grundlage sind config/anonymisierung.csv und config/anonymisierung_muster.csv; Schlüssel in `ueberschreibe` haben Vorrang.
    """
    r = steuerung.anonymisierung_regeln()
    wirksam = {
        "namensliste": r["namensliste"][0],
        "muster": steuerung.anonymisierung_muster() if r["muster"][0] else [],
        "anrede": r["anrede"][1] if r["anrede"][0] else None,
        "llm": r["llm"][0],
        "triage": r["triage"][0],
        "pruefung": r["pruefung"][0] if "pruefung" in r else True,
        "geschlecht": r["geschlecht"][0] if "geschlecht" in r else True,
    }
    wirksam.update({k: v for k, v in ueberschreibe.items() if v is not None})
    return wirksam


# --- Geschlecht neutral ------------------------------------------------------------------------------------------------

# Eindeutige Wörter: werden immer durch beide Formen ersetzt. Groß geschriebene Formen nur, wo sie nicht die Höflichkeitsform
# sein können (Ihre, Ihr, Sie bleiben, weil sie auch "Ihre Filiale" heißen können).
GESCHLECHT_STANDARD = [
    ("er", "er/sie"), ("Er", "Er/sie"),
    ("ihm", "ihm/ihr"), ("Ihm", "Ihm/ihr"),
    ("ihn", "ihn/sie"), ("Ihn", "Ihn/sie"),
    ("seine", "seine/ihre"), ("ihre", "seine/ihre"), ("Seine", "Seine/ihre"),
    ("seinen", "seinen/ihren"), ("ihren", "seinen/ihren"), ("Seinen", "Seinen/ihren"),
    ("seinem", "seinem/ihrem"), ("ihrem", "seinem/ihrem"), ("Seinem", "Seinem/ihrem"),
    ("seiner", "seiner/ihrer"), ("ihrer", "seiner/ihrer"), ("Seiner", "Seiner/ihrer"),
    ("seines", "seines/ihres"), ("ihres", "seines/ihres"), ("Seines", "Seines/ihres"),
]
GESCHLECHT_DATEI = "anonymisierung_geschlecht.csv"

# Nur Hinweise in der Prüfdatei (mehrdeutig, ein Mensch entscheidet)
_HINWEIS_WORTE = re.compile(r"(?<![\w/])(sie|ihr|sein|Frau|Herrn?|Hrn?|Frl|Dame|Mann)(?![\w/])")

# Anrede vor einem Namen in allen Schreibweisen, die qc/regeln.py nicht kennt: Hr, Hr.Mayer, HR., hr., Hrn., Frl., FRAU,
# Titel mit Klammer oder Bindestrich (Mag.(FH), Dipl.-Ing.). Läuft vor und nach regeln.py und nach der KI.
# Behandelt wie dort: mit_name ersetzt Anrede samt Titel und Namen, nur_name nur den Namen.
_ANREDE_WORT = r"(?:[Hh](?:[Ee][Rr][Rr][Nn]?|[Rr][Nn]?)|[Ff](?:[Rr][Aa][Uu]|[Rr][Ll]?)|Fräulein|Herr/Frau)"
_TITEL = r"(?:(?:MMag|DDr|Mag|Dr|Ing|DI|Prof|Dipl|Bakk|BSc|MSc|MBA)\.?(?:\s*\(FH\))?(?:\s*-\s*|\s*))*"
_NAME = r"[A-ZÄÖÜ][A-ZÄÖÜa-zäöüß]+(?:-[A-ZÄÖÜ][A-ZÄÖÜa-zäöüß]+)?"
# Vor- und Nachname (Frau Magdalena Huber) werden zusammen ersetzt
_ANREDE_ZUSATZ = re.compile(r"(?<![\w/])(" + _ANREDE_WORT + r")(?:\.\s*|\s+)" + _TITEL + r"(" + _NAME + r")(?:\s+(" + _NAME
                            + r"))?(?![\w/])")
_ANREDE_ZUSATZ_POST = re.compile(r"(?<![\w/])" + _ANREDE_WORT + r"(?:\.\s*|\s+)" + _TITEL + re.escape(rg.MARKE))


def anrede_zusatz(text, anrede, ausnahmen=frozenset()):
    """Anrede vor einem Namen in jeder Schreibweise wie die übrige Anrede-Regel behandeln (anrede: None, 'mit_name', 'nur_name').
    Nach der KI: bleibt eine Anrede vor [anonymisiert] stehen, wird sie bei mit_name mit ersetzt."""
    if not anrede or not text:
        return text

    def ersetze(m):
        name, zweiter = m.group(2), m.group(3)
        if name in ausnahmen or name in rg.TITEL or _ist_rolle(name):
            return m.group(0)  # Herrn Kundenberater: kein Name, wird später Herr/Frau Kundenberater/in
        ende = m.group(0)
        rest = ""
        # Zweites Wort nur, wenn das erste ein Vorname ist (Frau Magdalena Huber), sonst bleibt es (Herr Mayer Termin)
        if zweiter and (name.lower() not in _vornamen() or zweiter in ausnahmen or _ist_rolle(zweiter)):
            rest = m.group(0)[m.group(0).rindex(zweiter) - 1:]
        ersatz = rg.MARKE if anrede == "mit_name" else f"{m.group(1)} {rg.MARKE}"
        return ersatz + rest

    text = _ANREDE_ZUSATZ.sub(ersetze, text)
    if anrede == "mit_name":
        text = _ANREDE_ZUSATZ_POST.sub(rg.MARKE, text)
    return text


_HINWEIS_SATZANFANG = re.compile(r"(?:^|[.!?]\s+)(Sie|Ihr|Ihre|Ihren|Ihrem|Ihrer|Ihres|Sein)(?![\w/])")
_HINWEIS_ROLLE = re.compile(r"\b[A-ZÄÖÜ][a-zäöüß]*(?:erin|antin|entin|egin|istin|efin)\b")
# Adjektiv auf -er direkt vor einer neutralen Rolle, das die Regel nicht angepasst hat (ein/e netter Berater/in)
_HINWEIS_ADJEKTIV = re.compile(r"(?<![\w/])([a-zäöüß]{3,}er)\s+[A-ZÄÖÜ][a-zäöüß]*/in(?![\w/])")


# --- Rollenwörter (Berater/Beraterin) ----------------------------------------------------------------------------------
ROLLEN_DATEI = "anonymisierung_rollen.csv"
ROLLEN_STANDARD = [  # (männlich, weiblich, zusammengesetzt): zusammengesetzt = ja gilt auch für Kundenberater, Bankberaterin
    ("Berater", "Beraterin", True), ("Betreuer", "Betreuerin", True), ("Mitarbeiter", "Mitarbeiterin", True),
    ("Partner", "Partnerin", True), ("Leiter", "Leiterin", True), ("Verkäufer", "Verkäuferin", True),
    ("Vertreter", "Vertreterin", True), ("Chef", "Chefin", True), ("Kollege", "Kollegin", True),
    ("Experte", "Expertin", True), ("Spezialist", "Spezialistin", True), ("Assistent", "Assistentin", True),
    ("Praktikant", "Praktikantin", True), ("Kunde", "Kundin", False), ("Stammkunde", "Stammkundin", False),
    ("Neukunde", "Neukundin", False), ("Privatkunde", "Privatkundin", False), ("Firmenkunde", "Firmenkundin", False),
]
_MIN_VORSILBE = 3  # Kundenberater ja; kurze Vorsilben wie in Sekunde, Urkunde zählen nicht

# Artikel und Possessiva vor einem Rollenwort in der Einzahl: männliche bzw. weibliche Form -> beide Formen
_ART_M = {"der": "der/die", "den": "den/die", "dem": "dem/der", "des": "des/der",
          "ein": "ein/e", "einen": "einen/eine", "einem": "einem/einer", "eines": "eines/einer"}
_ART_W = {"die": "der/die", "der": "dem/der", "eine": "ein/e", "einer": "einem/einer"}
for _p in ("mein", "dein", "sein", "ihr", "unser", "kein"):
    _ART_M.update({_p: f"{_p}/e", _p + "en": f"{_p}en/{_p}e", _p + "em": f"{_p}em/{_p}er", _p + "es": f"{_p}es/{_p}er"})
    _ART_W.update({_p + "e": f"{_p}/e", _p + "er": f"{_p}em/{_p}er"})
for _p in ("dies", "jen", "jed"):
    _ART_M.update({_p + "er": f"{_p}er/{_p}e", _p + "en": f"{_p}en/{_p}e", _p + "em": f"{_p}em/{_p}er", _p + "es": f"{_p}es/{_p}er"})
    _ART_W.update({_p + "e": f"{_p}er/{_p}e", _p + "er": f"{_p}em/{_p}er"})
_ART_PLURAL = {"die", "meine", "deine", "seine", "ihre", "unsere", "eure", "keine", "diese", "jene", "alle", "viele", "einige",
               "mehrere", "beide", "andere", "welche", "solche", "manche", "wenige"}
_ARTIKEL = sorted(set(_ART_M) | set(_ART_W) | _ART_PLURAL, key=len, reverse=True)
_ARTIKEL_RX = "|".join(a for w in _ARTIKEL for a in (w, w[0].upper() + w[1:]))
_VERB_PLURAL = "sind|waren|haben|hatten|werden|wurden|können|konnten|müssen|mussten|sollten|wollen|nehmen|nahmen|gehen|kümmern"
# Artikel (auch schon neutral wie seine/ihre), bis zu drei Kleinwörter (sehr netten jungen), Rollenwort (nicht Teil von Kunden-Berater), Verb danach
_ROLLE_RX = re.compile(r"(?:(?<![\w/])(?P<det>(?:[a-zäöüßA-ZÄÖÜ]+/)?(?:" + _ARTIKEL_RX + r"))(?P<sep>\s+)"
                       r"(?P<adj>(?:[a-zäöüß]+\s+){0,3}))?"
                       r"(?<![\w/])(?P<wort>[A-ZÄÖÜ][a-zäöüß]+)(?![\w/-])(?:(?=\s+(?P<verb>" + _VERB_PLURAL + r")\b))?")


def _rollen_formen(paare):
    """{Wortform: (Stamm, Art, zusammengesetzt)}. Art: m (Grundform), ms (+s), mn (Dativ Plural), mo (schwach: Kollegen),
    w (Beraterin), wp (Beraterinnen). Stamm ist die weibliche Form ohne 'in' (Berater, Kolleg, Kund)."""
    formen = {}
    for m, w, zus in paare:
        stamm = w[:-2] if w.endswith("in") else m
        formen[w] = (stamm, "w", zus)
        formen[w + "nen"] = (stamm, "wp", zus)
        if m.endswith("e"):
            formen[m + "n"] = (stamm, "mo", zus)
        elif m.endswith(("ant", "ent", "ist")):
            formen[m + "en"] = (stamm, "mo", zus)
        elif m.endswith(("er", "el")):
            formen[m + "s"] = (stamm, "ms", zus)
            formen[m + "n"] = (stamm, "mn", zus)
        else:
            formen[m + "s"] = (stamm, "mp", zus)
        formen[m] = (stamm, "m" if m.endswith(("er", "el")) else "m1", zus)
    return formen


def _rolle_ersetzer(formen):
    """Ersetzungsfunktion für _ROLLE_RX: Rollenwort -> Berater/in bzw. Berater/innen, Artikel davor -> beide Formen."""
    lang_zuerst = sorted(formen, key=len, reverse=True)

    def finde(wort):
        if wort in formen:
            return "", wort
        for f in lang_zuerst:
            klein = f[0].lower() + f[1:]
            if formen[f][2] and wort.endswith(klein) and len(wort) - len(f) >= _MIN_VORSILBE:
                return wort[:len(wort) - len(f)], f
        return None, None

    def ersetze(m):
        vorsilbe, form = finde(m.group("wort"))
        if form is None:
            return m.group(0)
        stamm, art, _ = formen[form]
        det = m.group("det")
        d = det.lower().split("/")[-1] if det else None  # bei seine/ihre zählt ihre
        verb = bool(m.group("verb"))
        if art in ("w", "m1"):
            mehrzahl = False
        elif art in ("wp", "mn"):
            mehrzahl = True
        elif art == "m":  # Berater: Einzahl, außer mit Artikel der Mehrzahl (die Berater) oder ohne Artikel nach gute, nette
            vorher = re.search(r"(?<![\w/])([a-zäöüß]{4,})\s+$", m.string[:m.start()]) if d is None else None
            mehrzahl = d in _ART_PLURAL or (d is None and (verb or bool(
                vorher and vorher.group(1).endswith("e") and vorher.group(1) not in _ADJ_NICHT and _fall(vorher.group(1)) is None)))
        elif art == "ms":  # Beraters
            mehrzahl = False
        elif art == "mp":  # Chefs: des Chefs oder die Chefs
            mehrzahl = d not in _ART_M
        else:  # mo: Kollegen, den Kollegen
            mehrzahl = d not in _ART_M or d == "der"
        if vorsilbe:
            stamm = stamm[0].lower() + stamm[1:]
        neu = vorsilbe + stamm + ("/innen" if mehrzahl else "/in")
        if not det:
            return neu
        tabelle = _ART_W if art in ("w", "wp") else _ART_M
        if not mehrzahl and d in tabelle and "/" not in det:
            ersatz = tabelle[d]
            det = ersatz[0].upper() + ersatz[1:] if det[0].isupper() else ersatz
        return det + m.group("sep") + m.group("adj") + neu

    return ersetze


_ROLLEN_FORMEN = None
_VORNAMEN = None


def _vornamen():
    """Vornamen aus config/vornamen_frau.txt und vornamen_herr.txt (klein geschrieben), fehlen sie: leer."""
    global _VORNAMEN
    if _VORNAMEN is None:
        _VORNAMEN = set()
        for datei in ("vornamen_frau.txt", "vornamen_herr.txt"):
            pfad = steuerung.CONFIG_DIR / datei
            if pfad.exists():
                _VORNAMEN |= {z.strip().lower() for z in fehler.text_lesen(pfad, f"Die Liste {datei}").splitlines()
                              if z.strip() and not z.lstrip().startswith("#")}
    return _VORNAMEN


def _ist_rolle(wort):
    """True, wenn das Wort ein Rollenwort laut anonymisierung_rollen.csv ist (auch zusammengesetzt, z. B. Kundenberater)."""
    global _ROLLEN_FORMEN
    if _ROLLEN_FORMEN is None:
        _ROLLEN_FORMEN = _rollen_formen(_rollen_paare())
    if wort in _ROLLEN_FORMEN:
        return True
    return any(z and wort.endswith(f[0].lower() + f[1:]) and len(wort) - len(f) >= _MIN_VORSILBE
               for f, (_, _, z) in _ROLLEN_FORMEN.items())


def _rollen_paare():
    pfad = steuerung.CONFIG_DIR / ROLLEN_DATEI
    if pfad.exists():
        return [(z["maennlich"], z["weiblich"], z["zusammengesetzt"].lower() == "ja")
                for z in steuerung.lese(ROLLEN_DATEI, ("maennlich", "weiblich", "zusammengesetzt", "aktiv"))
                if z["aktiv"].lower() == "ja" and z["maennlich"] and z["weiblich"]]
    return ROLLEN_STANDARD


def rollen_regel():
    """(Muster, Ersetzungsfunktion) für Rollenwörter aus config/anonymisierung_rollen.csv, ohne diese Datei die eingebaute Liste."""
    return (_ROLLE_RX, _rolle_ersetzer(_rollen_formen(_rollen_paare())))


# Anrede ohne Namen (der Herr, die Frau, Hr.) wird zu Herr/Frau, der Artikel davor wie bei den Rollen zu beiden Formen.
# Fr. nur mit Artikel davor (sonst oft Freitag).
_ANREDE_ALLEIN_M = {"herrn", "herr", "hrn", "hrn.", "hr", "hr."}
_ANREDE_ALLEIN_RX = re.compile(r"(?:(?<![\w/])(?P<det>(?:[a-zäöüßA-ZÄÖÜ]+/)?(?:" + _ARTIKEL_RX + r"))(?P<sep>\s+)"
                               r"(?P<adj>(?:[a-zäöüß]+\s+){0,2}))?"
                               r"(?<![\w/])(?P<wort>[Hh]errn|[Hh]err|[Hh]rn\.?|[Hh]r\.?|HR\.|[Ff]rau|[Ff]rl\.?|Fräulein|Fr\.|Dame)(?![\w/-])")


def _anrede_allein(m):
    wort, det = m.group("wort"), m.group("det")
    if wort == "Fr." and not det:
        return m.group(0)
    neu = "Herr/Frau"
    if wort.endswith(".") and m.end() == len(m.string):  # Satzende behalten
        neu += "."
    if not det:
        return neu
    d = det.lower().split("/")[-1]
    tabelle = _ART_M if wort.lower() in _ANREDE_ALLEIN_M else _ART_W
    if d in tabelle and "/" not in det:
        ersatz = tabelle[d]
        det = ersatz[0].upper() + ersatz[1:] if det[0].isupper() else ersatz
    return det + m.group("sep") + m.group("adj") + neu


# Adjektiv vor einer neutralen Rolle (Berater/in, Herr/Frau): seine Endung verrät sonst das Geschlecht.
# mein/e gewohnter Berater/in -> mein/e gewohnte/r Berater/in; den/die netten Berater/in -> den/die nette/n Berater/in;
# bei gewohnter Beraterin -> bei gewohntem/r Berater/in. Nur Einzahl. Nach der/die, dem/der, des/der, einem/einer ist die
# Endung für beide gleich und bleibt. Maßgeblich ist das letzte Artikelwort vor den Adjektiven.
_POSS = ("mein", "dein", "sein", "ihr", "unser", "euer", "kein", "ein")
_DET_NOM = set(_POSS) | {p + "e" for p in _POSS} | {"eure"}  # ein/e, mein/e, seine/ihre: netter bzw. nette -> nette/r
_DET_AKK = {"den", "diesen", "jenen", "jeden"} | {p + "en" for p in _POSS} | {"euren"}  # den/die, einen/eine: netten -> nette/n
_PRAEP_DATIV = {"bei", "mit", "von", "zu", "nach", "aus", "seit", "vom", "zum", "beim"}
_ADJ_NICHT = {"immer", "wieder", "aber", "oder", "und", "sowie", "leider", "bisher", "sicher", "früher", "später", "weiter",
              "danke", "eher", "über", "unter", "hinter", "außer", "wider", "daher", "vorher", "nachher", "seither", "ziemlich",
              "sehr", "mehr", "eben", "gerne", "ohne", "bitte", "habe", "hatte", "wäre", "würde", "wurde", "werde", "super",
              "lauter", "weniger", "echt", "total", "voll", "ganz", "nur", "auch", "noch", "schon", "einige", "andere"}
_VERBINDER = {"und", "sowie", "oder", "sehr", "immer", "ganz", "echt", "total", "super", "wirklich", "äußerst", "besonders",
              "ziemlich", "recht", "so", "auch", "stets"}
_ADJ_RX = re.compile(r"(?<![\w/])(?P<folge>(?:(?![A-ZÄÖÜ][a-zäöüß]*/in(?:nen)?(?![\w/])|Herr/Frau)"
                     r"[A-Za-zäöüßÄÖÜ]+(?:/[a-zäöüß]+)*(?:\s+|,\s*)){1,5})"
                     r"(?=(?:[A-ZÄÖÜ][a-zäöüß]*/in|Herr/Frau)(?![\w/]))")


def _fall(wort):
    """Fall für die Adjektive nach diesem Wort: akk, nom, dativ, gleich (Endung für beide gleich) oder None (kein Artikel)."""
    teile = set(wort.lower().split("/"))
    if teile & _DET_AKK:
        return "akk"
    if teile & _DET_NOM:
        return "nom"
    if teile & _PRAEP_DATIV:
        return "dativ"
    if teile & set(_ARTIKEL):
        return "gleich"
    return None


def _adjektiv_neutral(m):
    stuecke = re.split(r"(\s+|,\s*)", m.group("folge"))  # Wort, Trenner, Wort, Trenner, ""
    worte = stuecke[0::2]
    # Adjektive = Kleinwörter direkt vor der Rolle (Verbinder wie und, sehr dazwischen erlaubt); davor das Artikelwort
    j = len(worte) - 1
    while j >= 0 and worte[j] == "":
        j -= 1
    adj_von = j + 1
    satzanfang = m.start() == 0 or re.search(r"[.!?:;]\s*$", m.string[:m.start()]) is not None
    while j >= 0 and worte[j] and "/" not in worte[j] and _fall(worte[j]) is None:
        w = worte[j].lower()
        if not (worte[j][0].islower() or (j == 0 and satzanfang)):  # groß nur am Satzanfang (Kompetenter Berater)
            break
        if w not in _VERBINDER and w in _ADJ_NICHT:
            break
        adj_von = j
        j -= 1
    if adj_von > j + 1 or adj_von >= len(worte):
        return m.group(0)
    fall = _fall(worte[j]) if j >= 0 else None
    if fall == "gleich":
        return m.group(0)
    fall = fall or "ohne"
    geaendert = False
    for i in range(adj_von, len(worte)):
        w = worte[i]
        if not w or w.lower() in _ADJ_NICHT or w.lower() in _VERBINDER or len(w) < 4:
            continue
        if fall == "dativ" and w.endswith(("er", "em")) and len(w) > 4:
            worte[i] = w[:-2] + "em/r"         # gewohnter, gewohntem -> gewohntem/r
        elif fall in ("nom", "ohne") and w.endswith("er") and len(w) > 4:
            worte[i] = w[:-1] + "/r"           # gewohnter -> gewohnte/r
        elif fall in ("nom", "ohne") and w.endswith("e"):
            worte[i] = w + "/r"                # (meine) nette -> nette/r
        elif fall == "akk" and w.endswith("en"):
            worte[i] = w[:-1] + "/n"           # netten -> nette/n
        elif fall == "akk" and w.endswith("e"):
            worte[i] = w + "/n"
        geaendert |= worte[i] != w
    if not geaendert:
        return m.group(0)
    stuecke[0::2] = worte
    return "".join(stuecke)


def geschlecht_regeln():
    """[(Muster, Ersetzung)] aus config/anonymisierung_geschlecht.csv, ohne diese Datei die eingebaute Liste.
    Zum Schluss die Rollenwörter (rollen_regel), die Anrede ohne Namen (Herr/Frau) und das Adjektiv davor (gewohnte/r);
    die Ersetzung ist dort eine Funktion."""
    pfad = steuerung.CONFIG_DIR / GESCHLECHT_DATEI
    if pfad.exists():
        paare = [(z["wort"], z["ersetzung"]) for z in steuerung.lese(GESCHLECHT_DATEI, ("wort", "ersetzung", "aktiv"))
                 if z["aktiv"].lower() == "ja" and z["wort"]]
    else:
        paare = GESCHLECHT_STANDARD
    # Schrägstrich als Grenze: was schon "seine/ihre" heißt, wird nicht noch einmal ersetzt
    return ([(re.compile(rf"(?<![\w/]){re.escape(w)}(?![\w/])"), e) for w, e in paare]
            + [rollen_regel(), (_ANREDE_ALLEIN_RX, _anrede_allein), (_ADJ_RX, _adjektiv_neutral)])


def geschlecht_neutral(text, regeln):
    """Ersetzt eindeutige Geschlechtswörter durch beide Formen (er -> er/sie). Mehrfach anwendbar ohne Doppelung."""
    if not text or not regeln:
        return text
    for rx, ersetzung in regeln:
        text = rx.sub(ersetzung, text)
    return text


def geschlecht_hinweis(text):
    """Mehrdeutige Wörter, die auf das Geschlecht schließen lassen könnten (für die Prüfdatei)."""
    worte = [m.group(1) for m in _HINWEIS_WORTE.finditer(text or "")]
    worte += [m.group(1) for m in _HINWEIS_SATZANFANG.finditer(text or "")]
    worte += _HINWEIS_ROLLE.findall(text or "")
    worte += [w for w in _HINWEIS_ADJEKTIV.findall(text or "") if w not in _ADJ_NICHT]
    return sorted(set(worte))


def _oeffnen(pfad, log=print):
    """Öffnet die Prüfdatei in Excel (nur unter Windows)."""
    if not hasattr(os, "startfile"):
        return False
    try:
        os.startfile(str(pfad))
    except OSError as e:
        log(f"   Prüfdatei konnte nicht geöffnet werden ({e}). Bitte von Hand öffnen: {pfad}")
        return False
    log(f"   Prüfdatei wird in Excel geöffnet: {pfad.name}")
    return True


def _vorbereiten(zeilen, text_cols, cfg: Config, bestand=None, triage=None, namensliste=None, muster=None, anrede=None):
    """Vorbereitung der noch nicht anonymisierten Texte: deterministische Vorstufe, danach geht jeder Text ans LLM.

    Alle Schalter (None = laut config/anonymisierung*.csv):
    bestand: bereits anonymisierte (Antwort-ID, Spalte)-Einträge werden ausgelassen.
    namensliste: bekannte Vor- und Nachnamen (config/namensliste.txt und Referenten) vorab durch [anonymisiert] ersetzen.
    muster: Liste aktiver Textmuster (E-Mail, IBAN usw.), die vorab ersetzt werden.
    anrede: 'mit_name' (Herr/Frau samt Namen) oder 'nur_name' (nur der Name) per Regel ersetzen, None = nicht.
    triage: nur Texte mit auffälligem Restrisiko ans LLM, die übrigen gelten als fertig (kann weniger schwärzen).
    """
    s = steuerung_aus_config(triage=triage, namensliste=namensliste, muster=muster, anrede=anrede)
    bestand = bestand or {}
    originale = {(z[c] or "").strip() for z in zeilen for c in text_cols
                 if (z[c] or "").strip() and (z["id"], c) not in bestand}
    namen_re = rg.namens_regex(cfg, originale) if s["namensliste"] else None
    ausnahmen = rg._liste(cfg.namensliste_ausnahmen)
    # Anrede-Erweiterung vor regeln.py (sonst gilt dort z. B. "Mag" aus "Hr. Mag.(FH) Mayer" als Name) und danach
    maske = {t: anrede_zusatz(rg.regel_maske(anrede_zusatz(t, s["anrede"], ausnahmen), namen_re, s["muster"], s["anrede"],
                                             ausnahmen), s["anrede"], ausnahmen)
             for t in sorted(originale)}
    # Geschlechtsregeln schon vor der KI: was die Regeln erkennen, ist neutral, die KI muss nur noch den Rest finden
    if s["geschlecht"]:
        g_regeln = geschlecht_regeln()
        maske = {t: geschlecht_neutral(m, g_regeln) for t, m in maske.items()}
    if namen_re is not None:
        treffer = Counter(w for t in originale for w in set(namen_re.findall(t)))
        cfg.namensliste_treffer_csv.parent.mkdir(parents=True, exist_ok=True)
        with open(cfg.namensliste_treffer_csv, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["wort", "texte"])
            w.writerows(treffer.most_common())
    if not s["triage"]:
        return maske, set(maske.values())
    df = rg.dokumenthaeufigkeit(set(maske.values()))
    kopf = rg.kopfnomen(df)
    risiko = {m for m in set(maske.values()) if rg.restrisiko(m, df, kopf)}
    return maske, risiko


@gesperrt("Anonymisierung")
def anonymisiere_survey(cfg: Config, dry_run=False, nur_regeln=False, batch_size=24, max_retries=3, max_texte=None,
                        triage=None, namensliste=None, muster=None, anrede=None, llm=None, pruefung=None, oeffnen=True,
                        log=print):
    """Schreibt data/surveys/anonymisiert/survey_<id>_anonymisiert.csv.

    Ablauf (Regeln und Schalter siehe config/anonymisierung.csv): 1 Textmuster, 2 Anrede, 3 Namensliste ersetzen vorab durch
    [anonymisiert], 4 das LLM schwärzt alle weiteren Namen von Kund:innen und Mitarbeiter:innen, 5 Anrede-Nachbearbeitung.
    Ergebnisse werden je Modell und Prompt-Version zwischengespeichert. Die Schalter triage, namensliste, muster und anrede
    überschreiben bei Bedarf die Konfiguration (None = Konfiguration).
    dry_run: nur Vorschau der Statistik. nur_regeln (oder llm = nein): kein LLM. Scheitert ein LLM-Aufruf, bleibt der Text
    regelmaskiert und wird in `fallback` gezählt (nicht im Cache).
    llm, pruefung: True/False überschreiben config/anonymisierung.csv (None = Konfiguration).
    oeffnen: wartet etwas auf Freigabe, öffnet sich die Prüfdatei in Excel (nur Windows).
    Geschlecht: neue Texte bekommen zum Schluss beide Formen (er/sie, seine/ihre), siehe geschlecht_regeln.
    Vollständig ist der Lauf
    - mit pruefung: wenn kein neuer Text mehr auf Freigabe wartet (neue Texte stehen in der Prüfdatei, siehe freigabe_uebernehmen);
    - ohne pruefung: wenn jeder neue Text vom LLM bearbeitet wurde (ohne LLM also nie, sobald es neue Texte gibt).
    """
    zugang_laden()
    s = steuerung_aus_config(triage=triage, namensliste=namensliste, muster=muster, anrede=anrede, llm=llm, pruefung=pruefung)
    nur_regeln = nur_regeln or not s["llm"]
    deployment = os.environ.get("AZURE_OPENAI_DEPLOYMENT", "")
    spalten, zeilen, text_cols = _lade(cfg)
    bestand = lade_bestand(cfg)
    maske, risiko = _vorbereiten(zeilen, text_cols, cfg, bestand, **{k: s[k] for k in ("triage", "namensliste", "muster", "anrede")})
    g_regeln = geschlecht_regeln() if s["geschlecht"] else []
    cache = _lies_cache(cfg, log)
    stats = {
        "modus": "vorschau" if dry_run else ("nur_regeln" if nur_regeln else "hybrid"),
        "triage": s["triage"], "namensliste": s["namensliste"], "muster": [m[0] for m in s["muster"]],
        "anrede": s["anrede"], "pruefung": s["pruefung"],
        "modell": deployment, "prompt_version": PROMPT_VERSION,
        "texte": len(maske), "durch_regeln_veraendert": sum(1 for t, m in maske.items() if t != m),
        "regel_endgueltig": len(set(maske.values()) - risiko), "llm_noetig": len(risiko),
        "cache_treffer": 0, "llm": 0, "fallback": 0, "tokens": 0, "geschlecht": s["geschlecht"], "geschlecht_neutral": 0,
    }

    ergebnis = {m: m for m in set(maske.values()) - risiko}
    zu_senden = []
    for m in sorted(risiko):
        k = _schluessel(m, deployment)
        if k in cache:
            ergebnis[m] = cache[k]
            stats["cache_treffer"] += 1
        else:
            zu_senden.append(m)
    stats["llm_offen"] = len(zu_senden)
    if max_texte is not None:
        zu_senden, uebrig = zu_senden[:max_texte], zu_senden[max_texte:]
    else:
        uebrig = []
    if dry_run or nur_regeln:
        uebrig, zu_senden = uebrig + zu_senden, []

    if zu_senden:
        client, deployment = _client()
        for start in range(0, len(zu_senden), batch_size):
            teil = zu_senden[start:start + batch_size]
            for versuch in range(max_retries + 1):
                try:
                    antworten, tokens = _llm_batch(client, deployment, teil)
                    for m, a in zip(teil, antworten):
                        ergebnis[m] = a
                        cache[_schluessel(m, deployment)] = a
                    stats["llm"] += len(teil)
                    stats["tokens"] += tokens
                    break
                except Exception:
                    if versuch == max_retries:
                        uebrig += teil
                    else:
                        time.sleep(1.0 * (versuch + 1))
        cfg.cache_datei.parent.mkdir(parents=True, exist_ok=True)
        cfg.cache_datei.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    for m in uebrig:
        ergebnis[m] = m
    stats["fallback"] = len(uebrig)

    rest = 0
    neu_im_bestand = {}
    zur_freigabe = []
    fertig_unveraendert = set(uebrig)
    for z in zeilen:
        for c in text_cols:
            t = (z[c] or "").strip()
            if not t:
                continue
            if (z["id"], c) in bestand:
                z[c] = bestand[(z["id"], c)]
            else:
                z[c] = ergebnis[maske[t]]
                if maske[t] not in fertig_unveraendert:
                    neu_im_bestand[(z["id"], c)] = z[c]
            z[c] = anrede_zusatz(rg.anrede_nachbearbeiten(z[c], s["anrede"]), s["anrede"])
            if (z["id"], c) not in bestand:
                # Bestand bleibt unverändert, nur neue Texte werden geschlechtsneutral
                neutral = geschlecht_neutral(z[c], g_regeln)
                stats["geschlecht_neutral"] += neutral != z[c]
                z[c] = neutral
                if (z["id"], c) in neu_im_bestand:
                    neu_im_bestand[(z["id"], c)] = neutral
            rest += rest_pii(z[c])
            if (z["id"], c) not in bestand:
                zur_freigabe.append((z["id"], c, z[c]))
    stats["restmuster"] = rest
    stats["aus_bestand"] = sum(1 for z in zeilen for c in text_cols if (z[c] or "").strip() and (z["id"], c) in bestand)
    if s["pruefung"]:
        stats["freigabe_offen"] = len(zur_freigabe)
        stats["vollstaendig"] = (not dry_run) and not zur_freigabe
    else:
        stats["vollstaendig"] = (not dry_run) and stats["fallback"] == 0
    if dry_run:
        return None, stats

    cfg.survey_anonym_csv.parent.mkdir(parents=True, exist_ok=True)
    with fehler.datei(cfg.survey_anonym_csv, f"Die anonymisierte Umfrage {cfg.survey_anonym_csv.name}"), \
            open(cfg.survey_anonym_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=spalten, delimiter=";", quoting=csv.QUOTE_ALL)
        w.writeheader()
        w.writerows(zeilen)
    # Berichte mit Freitexten dürfen nur aus vollständig anonymisierten Daten entstehen
    if s["pruefung"]:
        # Bestand erst nach Freigabe durch einen Menschen (freigabe_uebernehmen)
        datei = schreibe_freigabe(cfg, zur_freigabe, bestand) if (zur_freigabe or freigabe_datei(cfg).exists()) else None
        stats["freigabe_datei"] = str(datei or "")
        if datei and zur_freigabe and oeffnen:
            stats["geoeffnet"] = _oeffnen(datei, log)
    elif neu_im_bestand and not nur_regeln:
        _speichere_bestand(cfg, {**bestand, **neu_im_bestand})
    cfg.survey_anonym_status.write_text(json.dumps(stats), encoding="utf-8")
    return cfg.survey_anonym_csv, stats


def audit_stichprobe(cfg: Config, n=200, seed=42, batch_size=24):
    """Kontrolle der Regeln: Eine feste Stichprobe der rein regelbasiert freigegebenen Texte geht ans LLM.

    Gibt zurück, wie viele davon das LLM noch verändern würde (mögliche übersehene Personenangaben). Es werden
    weder Texte ausgegeben noch gespeichert.
    """
    import random

    spalten, zeilen, text_cols = _lade(cfg)
    maske, risiko = _vorbereiten(zeilen, text_cols, cfg, triage=True)
    final = sorted(set(maske.values()) - risiko)
    probe = random.Random(seed).sample(final, min(n, len(final)))
    client, deployment = _client()
    abweichend = 0
    for start in range(0, len(probe), batch_size):
        teil = probe[start:start + batch_size]
        antworten, _ = _llm_batch(client, deployment, teil)
        abweichend += sum(1 for a, b in zip(teil, antworten) if a.strip() != b.strip())
    return {"geprueft": len(probe), "abweichend": abweichend, "quote": round(abweichend / max(1, len(probe)), 3),
            "modell": deployment}



# --- Freigabe durch einen Menschen -------------------------------------------------------------------------------------

# Seit 08.12.2026 mit Spalte D „Originaltext“ (Text vor der Anonymisierung aus dem Rohexport, nur zum Vergleichen),
# damit man sieht, ob zu viel ersetzt wurde. Prüfdateien im alten Aufbau (ohne D) werden weiter gelesen.
FREIGABE_KOPF = ["Nr", "Antwort-ID", "Spalte", "Originaltext (nur lesen)", "Text (bei Bedarf hier korrigieren)", "Hinweis",
                 "geprüft (x)"]
FREIGABE_KOPF_ALT = ["Nr", "Antwort-ID", "Spalte", "Text (bei Bedarf hier korrigieren)", "Hinweis", "geprüft (x)"]
FREIGABE_ANLEITUNG = [
    "So prüfst du die neuen Freitexte",
    "",
    "1. Lies jeden Text im Blatt 'Texte'. Ziel: kein Name einer Person, keine E-Mail-Adresse, Telefonnummer, IBAN,",
    "   Konto-, Kunden- oder Kartennummer bleibt stehen.",
    "2. Findest du so etwas, ersetze es direkt in der Spalte 'Text' durch [anonymisiert]. Sonst nichts am Text ändern.",
    "   Soll ein Text gar nicht in den Bericht, lösche den Text in der Zelle ganz.",
    "   Die Spalte 'Originaltext' zeigt den Text vor der Anonymisierung. Vergleiche: Wurde zu viel ersetzt (ein normales",
    "   Wort statt eines Namens), setze das Wort in der Spalte 'Text' wieder ein. Die Spalte 'Originaltext' nicht ändern.",
    "3. Setze in der Spalte 'geprüft (x)' ein x, sobald eine Zeile geprüft ist (auch wenn nichts zu ändern war).",
    "4. Gelb sind alle Zeilen, die noch kein x haben. Die Spalte 'Hinweis' nennt Wörter, die ein Name sein könnten oder",
    "   das Geschlecht verraten. Das ist nur eine Hilfe: auch Zeilen mit 'kein Hinweis' müssen gelesen werden.",
    "   Geschlecht: er/sie, seine/ihre, der/die Berater/in, Herr/Frau usw. setzt die Regel schon ein. Steht im Hinweis 'Geschlecht',",
    "   das Wort prüfen und bei Bedarf neutral schreiben, z. B. 'sie war nett' -> 'er/sie war nett', 'ein/e netter",
    "   Berater/in' -> 'ein/e nette/r Berater/in'.",
    "5. Datei speichern und schließen. Dann im Notebook die Zelle 'Freigabe übernehmen' ausführen.",
    "",
    "Gut zu wissen",
    "- Du kannst in Etappen prüfen: übernommen werden nur Zeilen mit x, der Rest bleibt in dieser Datei.",
    "- Übernommene Texte stehen im Bestand und werden nie wieder geprüft oder verändert.",
    "- Ein Name, der öfter vorkommt, gehört zusätzlich in config/namensliste.txt, dann ersetzt ihn künftig die Regel.",
    "- Ein normales Wort, das fälschlich ersetzt wurde, gehört in config/namensliste_ausnahmen.txt.",
    "- Die Berichte zeigen Freitexte erst, wenn alle neuen Texte freigegeben sind.",
]


def freigabe_datei(cfg: Config):
    return cfg.anonymisierung_pruefung_dir / f"freigabe_{cfg.survey_id}.xlsx"


def _nicht_geoeffnet(pfad):
    """Bricht verständlich ab, wenn Excel die Datei noch gesperrt hält (Windows)."""
    try:
        with open(pfad, "r+b"):
            pass
    except PermissionError:
        raise PermissionError(f"Die Prüfdatei {pfad.name} ist noch in Excel geöffnet. Bitte speichern, schließen und die "
                              f"Zelle erneut ausführen.") from None


def _lies_freigabe(pfad):
    """{(Antwort-ID, Spalte): (Text, geprüft)} aus der Prüfdatei.

    Verschlüsselte, beschädigte oder geöffnete Dateien und veränderte Spalten werden verständlich gemeldet (qc/fehler.py).
    """
    wb = fehler.excel_lesen(pfad, "Die Prüfdatei", data_only=True)
    if "Texte" not in wb.sheetnames:
        raise fehler.KlarerFehler(f"In der Prüfdatei {pfad.name} fehlt das Blatt „Texte“ (gefunden: {', '.join(wb.sheetnames)}). "
                                  f"Blatt wieder „Texte“ nennen, speichern, schließen und die Zelle erneut ausführen.")
    ws = wb["Texte"]
    kopf = [str(c or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())]
    if kopf[:7] == list(FREIGABE_KOPF):
        i_text, i_x = 4, 6                      # Aufbau seit 08.12.2026 mit Originaltext in D
    elif kopf[:6] == list(FREIGABE_KOPF_ALT):
        i_text, i_x = 3, 5                      # alte Prüfdatei ohne Originaltext
    else:
        raise fehler.KlarerFehler(f"In der Prüfdatei {pfad.name} haben sich die Spalten verschoben. Erwartet: "
                                  f"{' | '.join(FREIGABE_KOPF)}; gefunden: {' | '.join(kopf)}. Keine Spalte einfügen oder löschen; "
                                  f"rückgängig machen (oder Datei aus pruefung/erledigt/ holen), speichern, schließen und die "
                                  f"Zelle erneut ausführen.")
    out = {}
    for nr, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not r or r[1] is None:
            continue
        try:
            rid = str(int(float(r[1])))
        except (TypeError, ValueError):
            raise fehler.KlarerFehler(f"Prüfdatei {pfad.name}, Zeile {nr}: In Spalte B (Antwort-ID) steht „{r[1]}“ statt einer "
                                      f"Zahl. Die Spalten A, B und C nicht ändern, nur Text ({'DE'[i_text - 3]}) und x "
                                      f"({'FG'[i_x - 5]}). Wert korrigieren, "
                                      f"speichern, schließen und die Zelle erneut ausführen.") from None
        text = "" if len(r) <= i_text or r[i_text] is None else str(r[i_text]).strip()
        geprueft = len(r) > i_x and str(r[i_x] or "").strip().lower() in ("x", "ja", "ok", "1")
        out[(rid, str(r[2]))] = (text, geprueft)
    return out


def _hinweis(text, df, kopf, klein=frozenset()):
    teile = []
    worte = sorted({w for w in rg.restrisiko(text, df, kopf) if w.lower() not in klein})
    if worte:
        teile.append("seltene Großwörter: " + ", ".join(worte[:8]))
    if rest_pii(text):
        teile.append("mögliche E-Mail, IBAN oder Kartennummer")
    if re.search(r"\d(?:[\s/-]?\d){5,}", text):
        teile.append("lange Ziffernfolge")
    geschlecht = geschlecht_hinweis(text)
    if geschlecht:
        teile.append("Geschlecht: " + ", ".join(geschlecht[:8]))
    return "; ".join(teile) or "kein Hinweis, trotzdem lesen"


def _originaltexte(cfg: Config):
    """{(Antwort-ID, Spalte): Text vor der Anonymisierung} aus dem LimeSurvey-Rohexport, nur für die Prüfdatei.

    Fehlt der Export oder ist er nicht lesbar, bleibt die Spalte leer; die Prüfung selbst geht trotzdem.
    """
    try:
        _, zeilen, text_cols = _lade(cfg)
    except Exception:
        return {}
    return {(z["id"], c): (z[c] or "").strip() for z in zeilen for c in text_cols if (z[c] or "").strip()}


def schreibe_freigabe(cfg: Config, eintraege, bestand=None):
    """Schreibt bzw. ergänzt die Prüfdatei. eintraege: [(Antwort-ID, Spalte, Text)].

    Zeilen, die schon in der Datei stehen, bleiben samt Korrekturen und x erhalten; bereits übernommene (im Bestand) fallen weg.
    """
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    bestand = bestand or {}
    pfad = freigabe_datei(cfg)
    alt = _lies_freigabe(pfad) if pfad.exists() else {}
    zeilen = {k: v for k, v in alt.items() if k not in bestand}
    for rid, spalte, text in eintraege:
        zeilen.setdefault((rid, spalte), (text, False))
    if not zeilen:
        if pfad.exists():
            _nicht_geoeffnet(pfad)
            pfad.unlink()
        return None
    texte = {t for t, _ in zeilen.values()}
    df = rg.dokumenthaeufigkeit(texte)
    kopf = rg.kopfnomen(df)
    klein = rg.kleinwoerter(texte, min_anzahl=2)
    liste = [(k, t, g, _hinweis(t, df, kopf, klein)) for k, (t, g) in zeilen.items()]
    # zuerst offene Zeilen mit Hinweis, dann offene ohne Hinweis, geprüfte zuletzt
    liste.sort(key=lambda x: (x[2], x[3].startswith("kein Hinweis"), int(x[0][0]), x[0][1]))

    original = _originaltexte(cfg)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Texte"
    ws.append(FREIGABE_KOPF)
    gelb = PatternFill("solid", fgColor="FFF2CC")
    grau = Font(color="595959")
    for nr, ((rid, spalte), text, geprueft, hinweis) in enumerate(liste, 1):
        ws.append([nr, int(rid), spalte, original.get((rid, spalte), ""), text, hinweis, "x" if geprueft else ""])
        for zelle in ws[ws.max_row]:
            zelle.alignment = Alignment(wrap_text=True, vertical="top")
            if not geprueft:
                zelle.fill = gelb
        ws.cell(row=ws.max_row, column=4).font = grau
    for zelle in ws[1]:
        zelle.font = Font(bold=True, color="FFFFFF")
        zelle.fill = PatternFill("solid", fgColor="1F4E79")
    for spalte, breite in zip("ABCDEFG", (6, 12, 16, 60, 60, 36, 12)):
        ws.column_dimensions[spalte].width = breite
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{ws.max_row}"
    dv = DataValidation(type="list", formula1='"x"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"G2:G{max(2, ws.max_row)}")
    an = wb.create_sheet("Anleitung")
    for z in FREIGABE_ANLEITUNG:
        an.append([z])
    an["A1"].font = Font(bold=True, size=13)
    an.column_dimensions["A"].width = 120

    pfad.parent.mkdir(parents=True, exist_ok=True)
    if pfad.exists():
        _nicht_geoeffnet(pfad)
    tmp = pfad.with_name(pfad.stem + ".neu.xlsx")
    with fehler.datei(pfad, "Die Prüfdatei"):
        wb.save(tmp)
        tmp.replace(pfad)
    return pfad


def freigabe_stand(cfg: Config):
    """Wie weit ist die Prüfung? {'datei', 'zeilen', 'geprueft', 'offen'} oder None, wenn keine Prüfdatei vorliegt."""
    pfad = freigabe_datei(cfg)
    if not pfad.exists():
        return None
    zeilen = _lies_freigabe(pfad)
    geprueft = sum(1 for _, g in zeilen.values() if g)
    return {"datei": str(pfad), "zeilen": len(zeilen), "geprueft": geprueft, "offen": len(zeilen) - geprueft}


@gesperrt("Freigabe übernehmen")
def freigabe_uebernehmen(cfg: Config, llm=None, log=print):
    """Übernimmt alle mit x markierten Zeilen der Prüfdatei in den Bestand und erneuert danach die anonymisierte Umfrage.

    Auf korrigierte Texte werden die aktiven Textmuster und die Geschlechtsregel noch einmal angewandt (Sicherheitsnetz für
    Eingetipptes). Bleiben Zeilen offen, öffnet sich die Prüfdatei wieder in Excel.
    Die verarbeitete Prüfdatei wird nach pruefung/erledigt/ kopiert, jede Übernahme steht in pruefung/freigabe_protokoll.csv.
    """
    import shutil

    pfad = freigabe_datei(cfg)
    if not pfad.exists():
        log(f"{cfg.survey_name}: keine Prüfdatei, nichts zu übernehmen.")
        return {"uebernommen": 0, "offen": 0}
    _nicht_geoeffnet(pfad)
    zeilen = _lies_freigabe(pfad)
    wirksam = steuerung_aus_config()
    muster = wirksam["muster"]
    g_regeln = geschlecht_regeln() if wirksam["geschlecht"] else []
    bestand = lade_bestand(cfg)
    neu, geaendert = {}, 0
    for (rid, spalte), (text, geprueft) in zeilen.items():
        if not geprueft:
            continue
        sicher = pre_mask(text, muster) if (text and muster) else text
        sicher = geschlecht_neutral(sicher, g_regeln)
        geaendert += sicher != text
        neu[(rid, spalte)] = sicher
    offen = len(zeilen) - len(neu)
    if not neu:
        log(f"{cfg.survey_name}: noch keine Zeile mit x markiert ({offen} offen) in {pfad.name}.")
        return {"uebernommen": 0, "offen": offen}

    zeit = datetime.now()
    erledigt = cfg.anonymisierung_pruefung_dir / "erledigt"
    erledigt.mkdir(parents=True, exist_ok=True)
    kopie = erledigt / f"freigabe_{cfg.survey_id}_{zeit:%Y%m%d_%H%M%S}.xlsx"
    n = 1
    while kopie.exists():
        n += 1
        kopie = erledigt / f"freigabe_{cfg.survey_id}_{zeit:%Y%m%d_%H%M%S}_{n}.xlsx"
    with fehler.datei(kopie, "Die Sicherung der Prüfdatei"):
        shutil.copy2(pfad, kopie)
    _speichere_bestand(cfg, {**bestand, **neu})
    protokoll = cfg.anonymisierung_pruefung_dir / "freigabe_protokoll.csv"
    neu_datei = not protokoll.exists()
    with fehler.datei(protokoll, "Das Freigabeprotokoll"), open(protokoll, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if neu_datei:
            w.writerow(["zeitpunkt", "umfrage", "uebernommen", "durch_muster_nachgebessert", "offen", "benutzer"])
        w.writerow([zeit.isoformat(timespec="seconds"), cfg.survey_id, len(neu), geaendert, offen,
                    os.environ.get("USERNAME") or os.environ.get("USER") or ""])

    # Prüfdatei auf die offenen Zeilen kürzen und anonymisierte Umfrage samt Status neu schreiben
    rest = [(rid, sp, t) for (rid, sp), (t, g) in zeilen.items() if not g]
    pfad.unlink()
    if rest:
        schreibe_freigabe(cfg, rest, {**bestand, **neu})
    _, stats = anonymisiere_survey(cfg, llm=llm, pruefung=True, log=log)
    log(f"{cfg.survey_name}: {len(neu)} Texte freigegeben ({geaendert} durch Muster nachgebessert), "
        f"{stats.get('freigabe_offen', 0)} offen, vollständig: {stats['vollstaendig']}")
    return {"uebernommen": len(neu), "nachgebessert": geaendert, "offen": stats.get("freigabe_offen", 0),
            "vollstaendig": stats["vollstaendig"]}


# --- Einen Monat neu anonymisieren -------------------------------------------------------------------------------------

def _monat_schluessel(cfg: Config, monat):
    """{(Antwort-ID, Spalte)} aller Freitexte im Bestand, deren Antwort im Monat JJJJ-MM abgegeben wurde (datestamp)."""
    datum = steuerung.felder("felder_limesurvey.csv", ("system",))["datestamp"]
    _, zeilen, text_cols = _lade(cfg)
    ids = {z["id"] for z in zeilen if (z.get(datum) or "").strip()[:7] == monat}
    bestand = lade_bestand(cfg)
    return {k for k in bestand if k[0] in ids}, len(ids)


@gesperrt("Monat neu anonymisieren")
def monat_neu_anonymisieren(cfg: Config, monat, ausfuehren=False, llm=True, log=print):
    """Holt die Freitexte eines Befragungsmonats (JJJJ-MM, Datum der Antwort) aus dem Bestand und anonymisiert sie neu:
    mit den aktuellen Regeln und, wenn llm, mit KI. Danach stehen sie wieder in der Prüfdatei und brauchen eine neue Freigabe.

    ausfuehren=False: zeigt nur, wie viele Texte es wären. Mit ausfuehren=True vorher:
    - bricht ab, wenn in der Prüfdatei Zeilen mit x stehen, die noch nicht übernommen sind (erst Schritt 3b);
    - verschiebt eine vorhandene Prüfdatei nach pruefung/erledigt/ (sonst behielte sie die alten Texte dieser Zeilen);
    - sichert den Bestand nach bestand/sicherung/ und vermerkt den Lauf in pruefung/neu_anonymisiert_protokoll.csv.
    Zurück: Sicherung als Bestand zurückkopieren und die Prüfdatei aus erledigt/ zurückholen.
    """
    import shutil

    if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", str(monat or "")):
        raise fehler.KlarerFehler(f"MONAT muss JJJJ-MM sein, z. B. \"2026-11\" (gelesen: „{monat}“).")
    schluessel, antworten = _monat_schluessel(cfg, monat)
    pfad = freigabe_datei(cfg)
    if not ausfuehren:
        log(f"{cfg.survey_name}: {antworten} Antworten aus {monat}, davon {len(schluessel)} Freitexte im Bestand. "
            f"Vorschau, nichts geändert.")
        return {"antworten": antworten, "texte": len(schluessel), "ausgefuehrt": False}
    if not schluessel:
        log(f"{cfg.survey_name}: keine freigegebenen Freitexte aus {monat} im Bestand, nichts zu tun.")
        return {"antworten": antworten, "texte": 0, "ausgefuehrt": False}
    zeit = datetime.now()
    if pfad.exists():
        _nicht_geoeffnet(pfad)
        offen_mit_x = [k for k, (_, g) in _lies_freigabe(pfad).items() if g]
        if offen_mit_x:
            raise fehler.KlarerFehler(f"In der Prüfdatei {pfad.name} stehen {len(offen_mit_x)} Zeilen mit x, die noch nicht "
                                      f"übernommen sind. Erst im Notebook Schritt 3b ausführen, dann diese Zelle erneut.")
        erledigt = cfg.anonymisierung_pruefung_dir / "erledigt"
        erledigt.mkdir(parents=True, exist_ok=True)
        ziel = erledigt / f"freigabe_{cfg.survey_id}_vor_neu_{monat}_{zeit:%Y%m%d_%H%M%S}.xlsx"
        with fehler.datei(ziel, "Die Prüfdatei"):
            shutil.move(str(pfad), str(ziel))
        log(f"   Prüfdatei beiseitegelegt: erledigt/{ziel.name}")
    bestand = lade_bestand(cfg)
    sicherung = cfg.anonym_bestand.parent / "sicherung" / f"{cfg.anonym_bestand.stem}_vor_neu_{monat}_{zeit:%Y%m%d_%H%M%S}.csv"
    sicherung.parent.mkdir(parents=True, exist_ok=True)
    with fehler.datei(sicherung, "Die Sicherung des Bestands"):
        shutil.copy2(cfg.anonym_bestand, sicherung)
    _speichere_bestand(cfg, {k: v for k, v in bestand.items() if k not in schluessel})
    protokoll = cfg.anonymisierung_pruefung_dir / "neu_anonymisiert_protokoll.csv"
    neu_datei = not protokoll.exists()
    with fehler.datei(protokoll, "Das Protokoll"), open(protokoll, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if neu_datei:
            w.writerow(["zeitpunkt", "umfrage", "monat", "texte", "sicherung", "benutzer"])
        w.writerow([zeit.isoformat(timespec="seconds"), cfg.survey_id, monat, len(schluessel), sicherung.name,
                    os.environ.get("USERNAME") or os.environ.get("USER") or ""])
    log(f"{cfg.survey_name}: {len(schluessel)} Freitexte aus {monat} aus dem Bestand genommen (Sicherung: bestand/sicherung/"
        f"{sicherung.name}). Neu anonymisieren{' mit KI' if llm else ''} ...")
    _, stats = anonymisiere_survey(cfg, llm=llm, pruefung=True, log=log)
    if llm and stats.get("fallback"):
        log(f"   ACHTUNG: {stats['fallback']} Texte konnte die KI nicht bearbeiten. Sie stehen nur mit den Regeln anonymisiert "
            f"in der Prüfdatei; dort besonders genau lesen.")
    log(f"   {stats.get('freigabe_offen', 0)} Texte warten auf Freigabe: {stats.get('freigabe_datei', '')}")
    return {"antworten": antworten, "texte": len(schluessel), "ausgefuehrt": True, "sicherung": str(sicherung),
            "ki": stats.get("llm", 0), "ki_gescheitert": stats.get("fallback", 0), "freigabe_offen": stats.get("freigabe_offen", 0)}
