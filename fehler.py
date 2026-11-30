"""Verständliche Fehlermeldungen: technische Fehler werden in eine Meldung übersetzt, die sagt, was zu tun ist.

Abgedeckt: Excel-Dateien, die verschlüsselt (Vertraulichkeitsbezeichnung), leer, beschädigt oder im falschen Format
gespeichert sind; geöffnete oder gesperrte Dateien; CSV- und Textdateien, die nicht als UTF-8 gespeichert sind;
nicht erreichbare Netzlaufwerke; Tibco (ODBC), Outlook und LimeSurvey.

Genutzt an zwei Stellen:
- gezielt in den Modulen, wo die betroffene Datei bekannt ist (Prüfdatei, RAITEC-Liste, Steuerdateien, Bestand, Empfänger);
- als Netz um jeden Notebook-Schritt mit Sperre (qc/sperre.py): Was dort noch technisch ankommt, wird übersetzt.
Jede Meldung endet mit dem technischen Originaltext in Klammern, damit ein Entwickler die Ursache sieht.
Fehler, die hier nicht bekannt sind, bleiben unverändert.
"""
import errno
import zipfile
from contextlib import contextmanager
from pathlib import Path

# So beginnt eine Office-Datei, die nicht als Zip gespeichert ist: verschlüsselt oder im alten Format .xls
OLE_KOPF = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
# Windows: Netzwerkpfad nicht gefunden, Netzwerkname nicht mehr verfügbar, Netzwerkname nicht gefunden, unerwarteter Netzwerkfehler
_NETZ_WINERROR = (53, 64, 67, 59)


class KlarerFehler(RuntimeError):
    """Fehler mit einer Meldung, die sagt, was zu tun ist."""


def technisch(e):
    text = str(e).strip()
    return f"{type(e).__name__}: {text}" if text else type(e).__name__


def klar(text, e=None):
    """KlarerFehler mit dem technischen Originaltext am Ende."""
    return KlarerFehler(f"{text}\n(technisch: {technisch(e)})" if e is not None else text)


def _name(pfad):
    return Path(pfad).name if pfad else "eine Datei"


def _dateikopf(pfad):
    try:
        with open(pfad, "rb") as f:
            return f.read(8)
    except OSError:
        return None


# ---------------------------------------------------------------- Dateien

def gesperrt_text(pfad, was=""):
    was = was or f"Die Datei {_name(pfad)}"
    return (f"{was} ist gerade geöffnet oder gesperrt ({pfad}). In Excel bzw. im Editor speichern und schließen, dann die "
            f"Zelle erneut ausführen. Ist die Datei nirgends offen, fehlen auf diesem Ordner vielleicht die Schreibrechte.")


def kodierung_text(pfad, was=""):
    was = was or f"Die Datei {_name(pfad)}"
    if str(pfad).lower().endswith(".csv"):
        wie = ("Das passiert, wenn Excel sie als „CSV (Trennzeichen-getrennt)“ speichert. In Excel öffnen, Datei > Speichern "
               "unter > Dateityp „CSV UTF-8 (durch Trennzeichen getrennt)“ wählen, Excel schließen und die Zelle erneut ausführen.")
    else:
        wie = "Im Editor öffnen, Datei > Speichern unter > Codierung „UTF-8“ wählen, schließen und die Zelle erneut ausführen."
    return f"{was} ist nicht als UTF-8 gespeichert ({pfad}). {wie}"


def excel_text(pfad, was=""):
    """Erklärt, warum eine .xlsx-Datei nicht lesbar ist (am Dateikopf erkannt)."""
    was = was or f"Die Excel-Datei {_name(pfad)}"
    kopf = _dateikopf(pfad) if pfad else None
    if kopf is not None and len(kopf) == 0:
        return (f"{was} ist leer (0 Byte): {pfad}. Meist ist das Speichern oder die Synchronisierung (OneDrive, SharePoint) "
                f"nicht fertig geworden. Datei neu speichern bzw. neu herunterladen und die Zelle erneut ausführen.")
    if kopf is not None and kopf.startswith(OLE_KOPF):
        return (f"{was} ist verschlüsselt gespeichert: {pfad}. Excel verschlüsselt eine Datei, wenn beim Speichern eine "
                f"Vertraulichkeitsbezeichnung mit Verschlüsselung gesetzt ist (seltener: die Datei ist im alten Format .xls "
                f"gespeichert). Python kann sie dann nicht lesen. So beheben: Datei in Excel öffnen, eine "
                f"Vertraulichkeitsbezeichnung ohne Verschlüsselung wählen, als „Excel-Arbeitsmappe (*.xlsx)“ speichern, Excel "
                f"schließen und die Zelle erneut ausführen.")
    if kopf is not None and kopf.startswith(b"PK"):
        return (f"{was} ist beschädigt: {pfad}. In Excel öffnen (Excel bietet dann eine Reparatur an), als "
                f"„Excel-Arbeitsmappe (*.xlsx)“ neu speichern, schließen und die Zelle erneut ausführen.")
    if kopf is None:
        return (f"{was} ist verschlüsselt, beschädigt oder keine Excel-Arbeitsmappe (*.xlsx){f': {pfad}' if pfad else ''}. "
                f"In Excel öffnen, eine Vertraulichkeitsbezeichnung ohne Verschlüsselung wählen, als „Excel-Arbeitsmappe "
                f"(*.xlsx)“ speichern, schließen und die Zelle erneut ausführen.")
    return (f"{was} ist keine Excel-Arbeitsmappe, obwohl sie auf .xlsx endet: {pfad}. Vermutlich wurde sie in einem anderen "
            f"Format gespeichert (z. B. CSV oder Webseite). In Excel öffnen, als „Excel-Arbeitsmappe (*.xlsx)“ speichern, "
            f"schließen und die Zelle erneut ausführen.")


def netz_text(pfad):
    return (f"Das Netzlaufwerk ist nicht erreichbar ({pfad}). Verbindung zum RLB-Netz bzw. VPN prüfen, im Explorer einmal "
            f"den Ordner öffnen und die Zelle erneut ausführen.")


def _ist_excel_fehler(e):
    return isinstance(e, zipfile.BadZipFile) or type(e).__name__ == "InvalidFileException"


def _ist_netzfehler(e):
    return isinstance(e, OSError) and getattr(e, "winerror", None) in _NETZ_WINERROR


def _auspacken(e):
    """xlsxwriter verpackt den Fehler beim Anlegen eines Berichts (meist: Bericht in Excel geöffnet) in FileCreateError."""
    if type(e).__name__ == "FileCreateError" and e.args and isinstance(e.args[0], OSError):
        return e.args[0]
    return e


def fuer_datei(e, pfad, was=""):
    """KlarerFehler für einen Fehler beim Lesen oder Schreiben der Datei `pfad`, None wenn unbekannt."""
    if isinstance(e, KlarerFehler):
        return None
    e = _auspacken(e)
    if isinstance(e, UnicodeDecodeError):
        return klar(kodierung_text(pfad, was), e)
    if _ist_excel_fehler(e):
        return klar(excel_text(pfad, was), e)
    if _ist_netzfehler(e):
        return klar(netz_text(getattr(e, "filename", None) or pfad), e)
    if isinstance(e, PermissionError):
        return klar(gesperrt_text(getattr(e, "filename", None) or pfad, was), e)
    if isinstance(e, FileNotFoundError):
        return klar(f"{was or 'Die Datei'} fehlt: {getattr(e, 'filename', None) or pfad}", e)
    if isinstance(e, OSError) and e.errno == errno.ENOSPC:
        return klar(f"Auf dem Laufwerk ist kein Platz mehr frei ({pfad}). Platz schaffen und die Zelle erneut ausführen.", e)
    return None


@contextmanager
def datei(pfad, was=""):
    """Übersetzt Fehler beim Lesen oder Schreiben einer bekannten Datei: `with fehler.datei(pfad, "Die Prüfdatei"): ...`"""
    try:
        yield
    except Exception as e:
        k = fuer_datei(e, pfad, was)
        if k is None:
            raise
        raise k from None


def excel_lesen(pfad, was="", **optionen):
    """openpyxl.load_workbook mit verständlicher Meldung bei verschlüsselten, gesperrten oder beschädigten Dateien."""
    import openpyxl

    with datei(pfad, was):
        return openpyxl.load_workbook(pfad, **optionen)


def text_lesen(pfad, was=""):
    """Liest eine Textdatei (UTF-8, mit oder ohne BOM) mit verständlicher Meldung bei falscher Codierung oder Sperre."""
    with datei(pfad, was):
        with open(pfad, encoding="utf-8-sig", newline="") as f:
            return f.read()


# ---------------------------------------------------------------- Fremdsysteme

def tibco_text(e, phase="Abfrage"):
    """Meldung für einen pyodbc-Fehler. phase: 'Verbindung' oder 'Abfrage'."""
    zustand = str(e.args[0]) if getattr(e, "args", None) else ""
    art = type(e).__name__
    if zustand == "IM002" or "Data source name not found" in str(e) or "Datenquellenname nicht gefunden" in str(e):
        return ("Die ODBC-Datenquelle tibco_dv ist auf diesem Rechner nicht eingerichtet (oder nur für 32 Bit). In Windows "
                "„ODBC-Datenquellen (64-Bit)“ öffnen und prüfen, ob tibco_dv dort steht; sonst bei der IT einrichten lassen.")
    if zustand == "28000" or "password" in str(e).lower() or "login" in str(e).lower():
        return ("Tibco lehnt die Anmeldung ab. Benutzer und Kennwort der ODBC-Datenquelle tibco_dv prüfen (Kennwort "
                "abgelaufen?), dann die Zelle erneut ausführen.")
    if phase == "Verbindung" or zustand.startswith("08") or zustand in ("HYT00", "HYT01") or art == "OperationalError":
        return ("Keine Verbindung zu Tibco. Ist der Rechner im RLB-Netz bzw. im VPN? Später erneut versuchen. Bereits "
                "geladene Monate bleiben unverändert.")
    if art == "ProgrammingError" or zustand.startswith("42"):
        return ("Tibco lehnt die SQL-Abfrage ab (Tabelle oder Spalte unbekannt, Tippfehler). Wurde sql/Quick_Checks_MAFO.sql "
                "geändert, die Sicherung zurückholen; sonst hat sich in Tibco etwas geändert: Entwickler fragen. Bereits "
                "geladene Monate bleiben unverändert.")
    return ("Fehler bei der Tibco-Abfrage. Verbindung (Netz, VPN) prüfen und die Zelle erneut ausführen; tritt er wieder auf, "
            "Entwickler fragen. Bereits geladene Monate bleiben unverändert.")


def outlook_text(e):
    """Meldung für einen Fehler von Outlook (pywin32, com_error)."""
    if isinstance(e, ImportError):
        return ("Das Python-Paket pywin32 fehlt in dieser Umgebung, ohne das Python Outlook nicht steuern kann. IT bitten, "
                "pywin32 im Kernel quickchecks zu installieren, oder OUTLOOK_ENTWUERFE = False setzen und die Mails aus den "
                ".eml-Dateien öffnen.")
    code = e.args[0] if getattr(e, "args", None) else None
    if code == -2147221005:  # ungültige Klasse: Outlook nicht installiert
        return "Outlook ist auf diesem Rechner nicht installiert oder nicht registriert."
    if code in (-2146959355, -2147023174, -2147023170, -2147417848):  # Start gescheitert, RPC nicht verfügbar, getrennt
        return ("Outlook antwortet nicht. Outlook öffnen, warten, bis es fertig geladen ist (keine offenen Dialoge), und die "
                "Zelle erneut ausführen. Laufen Outlook und Jupyter mit unterschiedlichen Rechten (als Administrator), "
                "beide normal starten.")
    return ("Outlook hat den Auftrag abgelehnt. Outlook öffnen, offene Dialoge schließen und prüfen, ob das Postfach im "
            "Namen von marktforschung@rlbooe.at senden darf; dann die Zelle erneut ausführen.")


def ist_outlook_fehler(e):
    return type(e).__name__ == "com_error" or type(e).__module__ in ("pywintypes", "win32com", "win32com.client")


def limesurvey_text(e):
    """Meldung für einen Fehler beim Aufruf von LimeSurvey (curl über den Proxy oder requests)."""
    t = str(e)
    if isinstance(e, FileNotFoundError):
        return ("curl.exe wurde nicht gefunden. Es gehört zu Windows (C:\\Windows\\System32\\curl.exe); IT fragen, ob es "
                "gesperrt ist.")
    if "407" in t or "Proxy Authentication" in t:
        return ("Der Proxy lehnt die Anmeldung ab (407). Mit dem eigenen Windows-Konto angemeldet und im RLB-Netz? Einmal im "
                "Browser eine externe Seite öffnen, dann die Zelle erneut ausführen.")
    if "(6)" in t or "(5)" in t or "resolve" in t.lower():
        return ("Der Name des LimeSurvey-Servers oder des Proxys ist nicht auflösbar. Netz bzw. VPN prüfen, LIMESURVEY_URL in "
                "der .env im Benutzerprofil prüfen.")
    if "(7)" in t or "(28)" in t or "timed out" in t.lower() or "Connection" in type(e).__name__ or "Timeout" in type(e).__name__:
        return "LimeSurvey ist nicht erreichbar (Verbindung abgelehnt oder Zeitüberschreitung). Netz bzw. VPN prüfen, später erneut versuchen."
    if "(35)" in t or "(60)" in t or "SSL" in t or "certificate" in t.lower():
        return "Die sichere Verbindung zu LimeSurvey scheitert (Zertifikat). IT fragen, ob der Proxy die Seite umleitet."
    if "Invalid user name or password" in t:
        return "LimeSurvey lehnt Benutzer oder Kennwort ab. LIMESURVEY_USER und LIMESURVEY_PASSWORD in der .env im Benutzerprofil prüfen."
    if "No permission" in t:
        return "Das LimeSurvey-Konto hat keine Berechtigung für diese Umfrage. In LimeSurvey die Rechte des Kontos prüfen lassen."
    if "Invalid session key" in t:
        return "Die LimeSurvey-Sitzung ist abgelaufen. Zelle erneut ausführen."
    if "(22)" in t or "returned error" in t:
        return "LimeSurvey meldet einen Serverfehler (HTTP-Fehler). LIMESURVEY_URL prüfen, später erneut versuchen."
    if isinstance(e, ValueError):  # Antwort war kein JSON
        return ("LimeSurvey hat keine gültige Antwort geschickt (vermutlich eine Anmelde- oder Wartungsseite). Später erneut "
                "versuchen; LIMESURVEY_URL in der .env im Benutzerprofil prüfen.")
    return ""


# ---------------------------------------------------------------- Netz um jeden Schritt

def uebersetze(e, schritt=""):
    """KlarerFehler für einen Fehler, der bis zum Notebook-Schritt durchgekommen ist; None, wenn er unbekannt ist."""
    if isinstance(e, KlarerFehler):
        return None
    vorn = f"Schritt {schritt}: " if schritt else ""
    modul = type(e).__module__ or ""
    if modul.startswith("pyodbc"):
        return klar(vorn + tibco_text(e), e)
    if ist_outlook_fehler(e):
        return klar(vorn + outlook_text(e), e)
    if modul.startswith(("requests", "urllib3")):
        return klar(vorn + (limesurvey_text(e) or "Keine Verbindung zum Server. Netz bzw. VPN prüfen und erneut versuchen."), e)
    if isinstance(e, UnicodeDecodeError):
        return klar(vorn + "Eine Datei ist nicht als UTF-8 gespeichert, meist eine CSV-Datei, die in Excel als „CSV "
                    "(Trennzeichen-getrennt)“ gespeichert wurde. Die zuletzt bearbeitete Datei in config/ oder data/ in Excel "
                    "öffnen, unter Dateityp „CSV UTF-8 (durch Trennzeichen getrennt)“ speichern und die Zelle erneut ausführen.", e)
    if _ist_excel_fehler(e):
        return klar(vorn + excel_text(None, "Eine Excel-Datei"), e)
    e = _auspacken(e)
    pfad = getattr(e, "filename", None)
    if pfad and isinstance(e, OSError):
        k = fuer_datei(e, pfad)
        return KlarerFehler(vorn + str(k)) if k else None
    if isinstance(e, PermissionError):
        return klar(vorn + "Eine Datei ist gerade geöffnet oder gesperrt, meist ein Bericht oder eine Liste in Excel. Alle "
                    "Dateien aus output/ und 02_Ergebnisse/ in Excel schließen und die Zelle erneut ausführen.", e)
    return None
