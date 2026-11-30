"""Sperrdatei gegen gleichzeitige Läufe, wenn mehrere Personen die Pipeline auf dem Share starten.

Jeder schreibende Schritt (LimeSurvey-Export, Tibco-Abruf, Anonymisierung, Freigabe, Berichte, Mails, Ablage) legt für seine
Dauer die Datei LAEUFT_GERADE.txt im Pipeline-Ordner an (wer, welcher Rechner, welcher Schritt, seit wann) und löscht sie am
Ende wieder, auch bei einem Fehler. Startet in dieser Zeit jemand anderes einen Schritt, bricht er mit einer Meldung ab.

Ist ein Lauf hart abgebrochen (Rechner aus, Kernel beendet), bleibt die Datei liegen. Ist sie älter als SPERRE_STUNDEN,
wird sie mit einer Warnung übernommen; sonst die Datei von Hand löschen, wenn sicher niemand mehr arbeitet.

Der Dekorator übersetzt außerdem technische Fehler eines Schritts in eine verständliche Meldung (qc/fehler.py).
"""
import functools
import os
import socket
import time
from datetime import datetime

from . import fehler
from .config import BASE

SPERRDATEI = BASE / "LAEUFT_GERADE.txt"
SPERRE_STUNDEN = 3

_tiefe = 0  # verschachtelte Schritte im selben Lauf halten die Sperre nur einmal


class GesperrtFehler(RuntimeError):
    """Ein anderer Lauf arbeitet gerade im selben Pipeline-Ordner."""


def _wer():
    return os.environ.get("USERNAME") or os.environ.get("USER") or "unbekannt"


def _anlegen(schritt):
    inhalt = (f"benutzer: {_wer()}\nrechner: {socket.gethostname()}\nschritt: {schritt}\n"
              f"seit: {datetime.now():%Y-%m-%d %H:%M:%S}\nkennung: {os.getpid()}-{time.time_ns()}\n")
    with open(SPERRDATEI, "x", encoding="utf-8") as f:  # "x": scheitert, wenn die Datei schon existiert
        f.write(inhalt)
    return inhalt


def belegen(schritt):
    """Legt die Sperrdatei an und gibt ihren Inhalt zurück (zum Freigeben)."""
    try:
        return _anlegen(schritt)
    except FileExistsError:
        pass
    try:
        alt = SPERRDATEI.read_text(encoding="utf-8")
        alter_h = (time.time() - SPERRDATEI.stat().st_mtime) / 3600
    except FileNotFoundError:  # gerade freigegeben
        return _anlegen(schritt)
    if alter_h < SPERRE_STUNDEN:
        angaben = ", ".join(z.strip() for z in alt.splitlines() if not z.startswith("kennung"))
        raise GesperrtFehler(f"Die Pipeline läuft gerade ({angaben}). Bitte warten, bis der Lauf fertig ist. Läuft sicher "
                             f"nichts mehr, die Datei {SPERRDATEI.name} im Pipeline-Ordner löschen und den Schritt wiederholen.")
    print(f"WARNUNG: alte Sperrdatei ({alter_h:.0f} Stunden) übernommen, ein früherer Lauf wurde wohl abgebrochen.")
    SPERRDATEI.unlink(missing_ok=True)
    return _anlegen(schritt)


def freigeben(inhalt):
    """Löscht die Sperrdatei, aber nur, wenn sie noch die eigene ist."""
    try:
        if SPERRDATEI.read_text(encoding="utf-8") == inhalt:
            SPERRDATEI.unlink()
    except FileNotFoundError:
        pass


def gesperrt(schritt):
    """Dekorator: der Schritt läuft nur, wenn kein anderer Lauf aktiv ist."""
    def deko(fn):
        @functools.wraps(fn)
        def wrapper(*args, **kwargs):
            global _tiefe
            if _tiefe:
                return fn(*args, **kwargs)
            try:
                inhalt = belegen(schritt)
            except OSError as e:
                k = fehler.fuer_datei(e, SPERRDATEI, f"Die Sperrdatei {SPERRDATEI.name}")
                if k is None:
                    raise
                raise k from None
            _tiefe += 1
            try:
                return fn(*args, **kwargs)
            except Exception as e:
                k = fehler.uebersetze(e, schritt)
                if k is None:
                    raise
                raise k from None
            finally:
                _tiefe -= 1
                freigeben(inhalt)
        return wrapper
    return deko
