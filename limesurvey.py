"""Minimaler LimeSurvey RemoteControl 2 (JSON-RPC) Client; Zugangsdaten kommen aus der .env."""
import base64
import csv
import io
import json
import os
import subprocess
from datetime import datetime, timedelta
from pathlib import Path

import requests

from . import steuerung
from .config import ZUGANG_PROFIL, Config, zugang_laden
from .sperre import gesperrt

FENSTER_TAGE = 60  # so weit zurück werden Antworten erneut geholt (Kontakt-Antwort-Abstand ist auf 60 Tage begrenzt)


def _zeit(text):
    try:
        return datetime.strptime(text.strip(), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


class LimeSurveyError(Exception):
    pass


class LimeSurveyClient:
    def __init__(self, url, user, password, timeout=120, proxy=None):
        self.url = url
        self.user = user
        self.password = password
        self.timeout = timeout
        self.proxy = proxy
        self.session_key = None
        self._http = requests.Session()
        self._http.headers.update({"Content-Type": "application/json"})

    def _call(self, method, *params):
        payload = {"method": method, "params": list(params), "id": 1}
        if self.proxy:
            data = self._post_via_curl(payload)
        else:
            resp = self._http.post(self.url, json=payload, timeout=self.timeout)
            resp.raise_for_status()
            data = resp.json()
        if data.get("error"):
            raise LimeSurveyError(f"{method}: {data['error']}")
        result = data.get("result")
        if isinstance(result, dict) and "status" in result:
            raise LimeSurveyError(f"{method}: {result['status']}")
        return result

    def _post_via_curl(self, payload):
        # Windows-curl kann Proxy-Auth per SSO (Negotiate); requests nicht.
        cmd = [
            "curl.exe", "-sS", "--fail-with-body", "-m", str(self.timeout),
            "-x", self.proxy, "--proxy-negotiate", "-U", ":",
            "-H", "Content-Type: application/json",
            "--data-binary", "@-", self.url,
        ]
        proc = subprocess.run(cmd, input=json.dumps(payload).encode(), capture_output=True)
        if proc.returncode != 0:
            raise LimeSurveyError(proc.stderr.decode(errors="replace").strip())
        return json.loads(proc.stdout)

    def __enter__(self):
        self.session_key = self._call("get_session_key", self.user, self.password)
        return self

    def __exit__(self, *exc):
        if self.session_key:
            try:
                self._call("release_session_key", self.session_key)
            finally:
                self.session_key = None

    def list_surveys(self):
        return self._call("list_surveys", self.session_key, None)

    def export_responses(self, survey_id, document_type="csv", language=None, von_id=None):
        params = [self.session_key, survey_id, document_type, language]
        if von_id is not None:
            params += ["all", "code", "short", von_id]  # Standardwerte des Voll-Exports, dazu ab Antwort-ID
        result = self._call("export_responses", *params)
        return base64.b64decode(result)


def client_from_env():
    zugang_laden()
    fehlt = [k for k in ("LIMESURVEY_URL", "LIMESURVEY_USER", "LIMESURVEY_PASSWORD") if not os.environ.get(k)]
    if fehlt:
        raise LimeSurveyError(f"Fehlende Zugangsdaten ({', '.join(fehlt)}). Eintragen in {ZUGANG_PROFIL} (Vorlage: .env.example)")
    return LimeSurveyClient(
        os.environ["LIMESURVEY_URL"], os.environ["LIMESURVEY_USER"], os.environ["LIMESURVEY_PASSWORD"],
        proxy=os.environ.get("LIMESURVEY_PROXY") or None,
    )


def _csv_lesen(daten: bytes):
    leser = csv.reader(io.StringIO(daten.decode("utf-8-sig"), newline=""), delimiter=";")
    kopf = next(leser)
    return kopf, [r for r in leser if r]


@gesperrt("LimeSurvey-Export")
def export_antworten(cfg: Config, voll=False, ziel=None):
    """Erweitert den vorhandenen Export unter data/surveys/roh/survey_<id>.csv um neue Antworten.

    Neu geholt wird ab der ersten Antwort-ID der letzten FENSTER_TAGE (so kommen auch Antworten dazu, die erst jetzt
    abgeschlossen wurden); alles davor bleibt unverändert. Ohne vorhandene Datei, mit voll=True oder bei geändertem
    Spaltenkopf wird alles geholt. Gibt (Datei, Anzahl Antworten gesamt, Anzahl neu geholt) zurück.
    """
    ziel = Path(ziel) if ziel else cfg.survey_csv
    ziel.parent.mkdir(parents=True, exist_ok=True)
    sys_ = steuerung.felder("felder_limesurvey.csv", ("system",))
    with client_from_env() as ls:
        if voll or not ziel.exists():
            alt, kopf, ab = [], None, None
        else:
            kopf, alt = _csv_lesen(ziel.read_bytes())
            i_id, i_ds = kopf.index(sys_["id"]), kopf.index(sys_["datestamp"])
            zeiten = [(int(r[i_id]), _zeit(r[i_ds])) for r in alt]
            neueste = max((t for _, t in zeiten if t), default=None)
            im_fenster = [i for i, t in zeiten if t and neueste and t >= neueste - timedelta(days=FENSTER_TAGE)]
            ab = min([*im_fenster, max((i for i, _ in zeiten), default=0) + 1])
        daten = ls.export_responses(cfg.survey_id, von_id=ab)
    if ab is None:
        ziel.write_bytes(daten)
        zeilen = len(_csv_lesen(daten)[1])
        return ziel, zeilen, zeilen
    neu_kopf, neu = _csv_lesen(daten)
    if neu_kopf != kopf:
        raise LimeSurveyError("Spaltenkopf des Exports hat sich geändert: bitte einmal mit voll=True den kompletten Export holen")
    behalten = [r for r in alt if int(r[i_id]) < ab]
    gesamt = sorted([*behalten, *neu], key=lambda r: int(r[i_id]))
    tmp = ziel.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";", quoting=csv.QUOTE_ALL, lineterminator="\n")
        w.writerow(kopf)
        w.writerows(gesamt)
    tmp.replace(ziel)
    return ziel, len(gesamt), len(neu)

