"""Mail-Entwürfe für die BLZ-Berichte: je Empfänger ein Outlook-Entwurf (nie ein Versand).

Empfänger stehen in data/versand/empfaenger.csv (Spalten blz;email;briefanrede;art). Die Liste baut qc/empfaenger.py aus der
RAITEC-Liste der Ansprechpartner auf (Notebook Schritt 8a); sie kann auch von Hand gepflegt werden.
`art` = erst (Erstbericht) oder folge (Folgebericht). Text, Betreff, Absender und Lesehilfe wie im bisherigen Versand-Notebook;
die Mail enthält keine Zahlen, die Ergebnisse stehen im Bericht.
"""
# Sperre, Texte zu tools/, Anrede-Prüfung, Telefonnummer 22248, doppelte Empfänger, Banken ohne Standardmail, Schutz gegen
# doppelt angelegte Outlook-Entwürfe. Im Original ist ein Zeichen vor "wir helfen" nur als Kästchen zu sehen (hier "–").
import csv
import getpass
import html
import mimetypes
import re
from datetime import datetime
from email.message import EmailMessage
from email.policy import SMTP
from pathlib import Path

from . import fehler
from .config import BASE, Config
from .sperre import gesperrt

ABSENDER = "marktforschung@rlbooe.at"
SIGNATUR = ("Marktforschung RLB OÖ", "Vertriebssteuerung Privatkunden", "+43 732 6596 22248", ABSENDER)
_LESEHILFE_STUDIE = BASE.parent / "00_Projekt" / "Lesehilfe" / "QC_Beratung_Lesehilfe.pdf"
_LESEHILFE_ALT = Path(r"U:\rlbnas1_rlb_v\PVK_VM\Mafo\01_Eigenstudien_Eigenforschung\01_MAFO\15_QuickChecks2025\QC_Beratung_Lesehilfe.pdf")
LESEHILFE = _LESEHILFE_STUDIE if _LESEHILFE_STUDIE.exists() else _LESEHILFE_ALT
MONATE = ["Jänner", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"]
PORTAL = "https://smart-smartreporting.common.prd.linz10.rbgi.at/biportal-biportal-ui/biportal-ui/reports/cont"
WORKING = "https://working.raiffeisen.at/ContentDelivery/views/1973/119/121/?articleId=5e07a563-28a8-4177-8a5e-7816de4c2a39"

EINLEITUNG = {
    "erst": ("es freut uns, Ihnen mitteilen zu können, dass genügend Kundenrückmeldungen im Zuge der Quick Check Befragung "
             "\"Beratungsqualität\" eingelangt sind und wir Ihnen eine Auswertung der Kundenzufriedenheit nach einem "
             "persönlichen Beratungsgespräch zur Verfügung stellen können."),
    "folge": ("wir möchten Sie darüber informieren, dass die aktuelle Auswertung der Quick Check Befragung "
              "\"Beratungsqualität\" im SMART BI Portal verfügbar ist."),
}
UNTERSTUETZUNG = {
    "erst": "Kontaktieren Sie uns – wir helfen Ihnen gerne weiter.",
    "folge": "Zögern Sie nicht, uns direkt zu kontaktieren – wir helfen Ihnen gerne weiter.",
}


def monat_text(cfg: Config):
    j, m = cfg.jahr_monat
    return f"{MONATE[m - 1]} {j}"


def lade_empfaenger(cfg: Config, log=print):
    """{blz: [{email, briefanrede, art}]}. Steht eine Adresse bei derselben Bank mehrfach, zählt nur die erste Zeile."""
    pfad = cfg.versand_dir / "empfaenger.csv"
    if not pfad.exists():
        raise FileNotFoundError(f"{pfad} fehlt. Mit Notebook Schritt 8a aus der RAITEC-Liste erzeugen oder von Hand anlegen: "
                                f"Spalten blz;email;briefanrede;art (siehe Pflegehandbuch)")
    out, gesehen, doppelt = {}, set(), []
    with fehler.datei(pfad, "Die Empfängerliste empfaenger.csv"), open(pfad, encoding="utf-8-sig", newline="") as f:
        leser = csv.DictReader(f, delimiter=";")
        fehlt = [k for k in ("blz", "email", "briefanrede") if k not in (leser.fieldnames or [])]
        if fehlt:
            raise fehler.KlarerFehler(f"{pfad.name}: Spalte(n) {', '.join(fehlt)} fehlen (Kopfzeile: {';'.join(leser.fieldnames or [])}). "
                                      f"Kopfzeile muss lauten: blz;email;briefanrede;art. Mit Schritt 8a neu aufbauen oder "
                                      f"korrigieren und als „CSV UTF-8 (durch Trennzeichen getrennt)“ speichern.")
        for r in leser:
            blz, email = (r["blz"] or "").strip(), (r["email"] or "").strip()
            if not email:
                continue
            if (blz, email.casefold()) in gesehen:
                doppelt.append(f"{blz} {email}")
                continue
            gesehen.add((blz, email.casefold()))
            out.setdefault(blz, []).append(
                {"email": email, "briefanrede": (r["briefanrede"] or "").strip(), "art": _art(r.get("art"))})
    if doppelt:
        log(f"empfaenger.csv: {len(doppelt)} doppelte Zeile(n) übersprungen (je Bank und Adresse nur eine Mail): {', '.join(doppelt)}")
    return out


ANREDE_NEUTRAL = "Sehr geehrte Damen und Herren"
_ANREDE_FORM = re.compile(r"^(Sehr geehrte Frau|Sehr geehrter Herr) \S")


def pruefe_anrede(briefanrede):
    """(Anrede für die Mail, Hinweis). Der Hinweis ist leer, wenn die Anrede in Ordnung ist.

    Leer oder Herr/Frau passt nicht zu geehrte/geehrter: neutrale Anrede. Andere Formen bleiben, werden aber gemeldet.
    Ob Herr oder Frau stimmt, kann das Programm nicht wissen; das zeigt die Kontrollliste anreden_pruefen.csv.
    """
    a = " ".join(briefanrede.split()).rstrip(",").strip()
    if not a:
        return ANREDE_NEUTRAL, "leer: neutrale Anrede verwendet"
    if a == ANREDE_NEUTRAL or _ANREDE_FORM.match(a):
        return a, ""
    if a.startswith(("Sehr geehrte Herr", "Sehr geehrter Frau")):
        return ANREDE_NEUTRAL, "geehrte/geehrter passt nicht zu Herr/Frau: neutrale Anrede verwendet"
    return a, "ungewöhnliche Form, unverändert verwendet"


def betreff(cfg, blz):
    return f"Auswertung BLZ {blz} Kundenbefragung Quick Checks Beratungsqualität {monat_text(cfg)}"


def _art(wert):
    """erst oder folge; leer oder unbekannt zählt als folge (wie bisher)."""
    wert = (wert or "").strip().lower()
    return wert if wert in EINLEITUNG else "folge"


def mail_html(cfg, ctx, oe, anrede, art, mit_bericht):
    """HTML-Text der Mail wie im bisherigen Versand-Notebook (ohne Zahlen). oe bleibt als Parameter, wird nicht mehr gebraucht.

    mit_bericht: Bericht hängt als Excel-Datei an, sonst Verweis auf das SMART BI Portal.
    """
    blz = ctx["id"]
    art = _art(art)
    if mit_bericht:
        bericht = ("<p><b>Ergebnisbericht:</b> Sie finden den vollständigen Bericht für Ihre Bank (BLZ "
                   f"{blz}) als Excel-Datei im Anhang dieser E-Mail.</p>")
    else:
        bericht = (f"<p><b>Ergebnisbericht:</b> Sie finden den vollständigen Bericht für Ihre Bank im <a href=\"{PORTAL}\">SMART BI Portal</a> "
                   "als eigene XLS-Auswertung (QuickChecks_Beratungsqualitaet) unter dem Menüpunkt „Produkt- und Vertriebscontrolling“ "
                   "sowie in Ihrem Downloadcenter. Zugriff haben alle Personen in Ihrer Bank, die auch auf das Vertriebsdashboard "
                   "zugreifen können (IDM Recht BIVERT1).</p>")
    name, bereich, tel, mail = SIGNATUR
    return f"""<html><body style="font-family: Arial; font-size: 12pt;">
<p>{html.escape(anrede)},</p>
<p>{EINLEITUNG[art]}</p>
{bericht}
<p><b>Lesehilfe:</b> Um Ihnen das Lesen des Berichts und das Interpretieren der Ergebnisse zu erleichtern, haben wir eine ausführliche Lesehilfe an diese E-Mail angehängt.</p>
<p><b>Zusätzliche Informationen:</b> Auf <a href="{WORKING}">working@Raiffeisen</a> finden Sie zusätzlich die detaillierten Ergebnisse der RBG OÖ sowie weitere Informationen zu den Quick Check Befragungen.</p>
<p><b>Unterstützung:</b> Benötigen Sie Unterstützung bei der Interpretation und Einordnung der Ergebnisse? {UNTERSTUETZUNG[art]}</p>
<p>Wir wünschen Ihnen spannende Einblicke in die Meinung Ihrer Kund:innen.</p>
<p> </p>
<p>Freundliche Grüße,<br>Ihre Marktforschung der RLB OÖ</p>
<br><p><b>{name}</b><br>{bereich}<br>____________________<br>Raiffeisenlandesbank Oberösterreich Aktiengesellschaft<br>4020 Linz, Europaplatz 1a<br>Tel. {tel} | {mail}</p>
</body></html>"""


def schreibe_eml(pfad: Path, an, betreff_, body, anhaenge):
    """Schreibt die Mail als .eml (Entwurf, `X-Unsent`): Doppelklick öffnet sie in Outlook zum Absenden. Ohne Outlook-Zugriff."""
    m = EmailMessage(policy=SMTP)
    m["From"], m["To"], m["Subject"], m["X-Unsent"] = ABSENDER, an, betreff_, "1"
    m.set_content("Diese E-Mail enthält HTML-Inhalt.")
    m.add_alternative(body, subtype="html")
    for a in anhaenge:
        typ, _ = mimetypes.guess_type(a.name)
        haupt, sub = (typ or "application/octet-stream").split("/")
        m.add_attachment(a.read_bytes(), maintype=haupt, subtype=sub, filename=a.name)
    pfad.write_bytes(m.as_bytes())


def _outlook_abbruch(e, angelegt, blz, email, merker, test_an):
    """Verständliche Meldung, wenn Outlook mitten im Anlegen abbricht: wie viele Entwürfe es schon gibt und wie es weitergeht."""
    text = fehler.outlook_text(e)
    if angelegt == 0:
        weiter = "Es wurde noch kein Entwurf angelegt."
    else:
        weiter = (f"{angelegt} Entwürfe sind schon in Outlook (Ordner Entwürfe), der nächste (BLZ {blz}, {email}) nicht mehr. "
                  f"Damit niemand doppelt eine Mail bekommt: in Outlook alle Entwürfe dieses Laufs löschen (Betreff "
                  f"„Auswertung BLZ … Kundenbefragung Quick Checks Beratungsqualität …“)")
        if not test_an:
            weiter += f", dann {merker} löschen"
        weiter += " und die Zelle erneut ausführen."
    if angelegt == 0 and not test_an and merker.exists():
        try:
            merker.unlink()  # noch nichts angelegt: der nächste Lauf darf ohne Handgriff starten
        except OSError:
            weiter += f" Vor dem nächsten Lauf {merker} löschen."
    elif not test_an:
        try:
            merker.write_text(f"abgebrochen {datetime.now():%d.%m.%Y %H:%M} nach {angelegt} Entwürfen, {getpass.getuser()}\n",
                              encoding="utf-8")
        except OSError:
            pass
    return fehler.klar(f"{text} {weiter}", e)


@gesperrt("Mail-Entwürfe")
def erstelle_entwuerfe(cfg: Config, blz_ctx, oe, nur_blz=None, bericht_anhaengen=False, test_an=None, trocken=False, limit=None,
                       eml_exportieren=True, log=print):
    """Legt je Empfänger einen Outlook-Entwurf an (Mail.Save, kein Versand) und schreibt ein Protokoll nach output/<Monat>/Versand/.

    trocken: nichts in Outlook anlegen, nur Vorschau-HTML, .eml-Dateien und Protokoll erzeugen.
    test_an: alle Entwürfe gehen an diese Adresse (Betreff mit [TEST]) statt an die echten Empfänger.
    eml_exportieren: jede Mail zusätzlich als .eml-Datei nach output/<Monat>/Versand/eml/ schreiben (für die Ablage).
    Banken in cfg.banken_ohne_standardmail (34000) bekommen keine Mail; ihre Mail wird von Hand geschrieben.
    Outlook-Entwürfe werden je Monat nur einmal angelegt (Merkdatei Versand/outlook_angelegt.txt), außer an test_an.
    """
    empfaenger = lade_empfaenger(cfg, log=log)
    ordner = cfg.output_dir / "Versand"
    eml_ordner = ordner / "eml"
    ordner.mkdir(parents=True, exist_ok=True)
    merker = ordner / "outlook_angelegt.txt"
    if not trocken and not test_an and merker.exists():
        raise RuntimeError(f"Outlook-Entwürfe für {cfg.monat} wurden schon angelegt ({merker.read_text(encoding='utf-8').strip()}). "
                           f"Ein zweiter Lauf würde jede Mail doppelt anlegen. Neu anlegen: erst die Entwürfe in Outlook löschen, "
                           f"dann {merker} löschen.")
    ohne_mail = {str(b) for b in cfg.banken_ohne_standardmail}
    if eml_exportieren and eml_ordner.exists():
        for alt in eml_ordner.glob("*.eml"):  # Reste früherer Läufe würden sonst in die Ablage kommen
            alt.unlink()
    lesehilfe_ok = LESEHILFE.exists()
    if not lesehilfe_ok:
        log(f"Achtung: Lesehilfe nicht gefunden, kein Anhang: {LESEHILFE}")
    outlook = None
    if not trocken:
        try:
            import win32com.client
            outlook = win32com.client.Dispatch("outlook.application")
        except Exception as e:  # pywin32 fehlt oder Outlook startet nicht; noch kein Entwurf angelegt
            if not (isinstance(e, ImportError) or fehler.ist_outlook_fehler(e)):
                raise
            raise fehler.klar(fehler.outlook_text(e) + " Es wurde noch kein Entwurf angelegt.", e) from None
        if not test_an:  # vor dem ersten Entwurf, damit auch ein abgebrochener Lauf nicht unbemerkt wiederholt wird
            merker.write_text(f"begonnen {datetime.now():%d.%m.%Y %H:%M}, {getpass.getuser()}, Lauf nicht abgeschlossen\n", encoding="utf-8")

    protokoll, ohne_empfaenger, vorschau_geschrieben, anreden = [], [], set(), []
    for ctx in blz_ctx:
        blz = ctx["id"]
        if nur_blz and blz not in nur_blz:
            continue
        if blz in ohne_mail:
            continue
        if blz not in empfaenger:
            ohne_empfaenger.append(blz)
            continue
        endung = ".xlsm" if cfg.berichts_modus == "makro" else ".xlsx"
        bericht = cfg.output_dir / "Excel" / f"{blz}_Bericht_QC_Beratungsqualität_{cfg.monat}{endung}"
        for e in empfaenger[blz]:
            if limit and len(protokoll) >= limit:
                break
            anrede, hinweis = pruefe_anrede(e["briefanrede"])
            anreden.append({"blz": blz, "email": e["email"], "briefanrede": e["briefanrede"], "verwendet": anrede, "hinweis": hinweis})
            body = mail_html(cfg, ctx, oe, anrede, e["art"], bericht_anhaengen)
            subject = ("[TEST] " if test_an else "") + betreff(cfg, blz)
            anhaenge = ([bericht] if bericht_anhaengen and bericht.exists() else []) + ([LESEHILFE] if lesehilfe_ok else [])
            if e["art"] not in vorschau_geschrieben:
                (ordner / f"Vorschau_{e['art']}.html").write_text(body, encoding="utf-8")
                vorschau_geschrieben.add(e["art"])
            msg_name = ""
            if eml_exportieren:
                eml_ordner.mkdir(exist_ok=True)
                lokal = re.sub(r"[^A-Za-z0-9._-]", "_", e["email"].split("@")[0])
                eml = eml_ordner / f"{blz}_{len(protokoll) + 1:03d}_{lokal}.eml"
                schreibe_eml(eml, test_an or e["email"], subject, body, anhaenge)
                msg_name = eml.name
            if outlook is not None:
                try:
                    mail = outlook.CreateItem(0)
                    mail.Subject = subject
                    mail.To = test_an or e["email"]
                    mail.SentOnBehalfOfName = ABSENDER
                    for a in anhaenge:
                        mail.Attachments.Add(str(a))
                    mail.HTMLBody = body
                    mail.Save()
                except Exception as fehler_outlook:
                    if not fehler.ist_outlook_fehler(fehler_outlook):
                        raise
                    raise _outlook_abbruch(fehler_outlook, len(protokoll), blz, e["email"], merker, test_an) from None
            protokoll.append({"blz": blz, "empfaenger": test_an or e["email"], "art": e["art"], "betreff": subject,
                              "anhaenge": "; ".join(a.name for a in anhaenge), "eml": msg_name})
    if outlook is not None and not test_an:
        merker.write_text(f"{datetime.now():%d.%m.%Y %H:%M}, {len(protokoll)} Entwürfe, {getpass.getuser()}\n", encoding="utf-8")
    with open(ordner / "entwuerfe.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["blz", "empfaenger", "art", "betreff", "anhaenge", "eml"], delimiter=";")
        w.writeheader()
        w.writerows(protokoll)
    anreden.sort(key=lambda z: (not z["hinweis"], z["blz"]))  # Auffällige zuerst
    with open(ordner / "anreden_pruefen.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["blz", "email", "briefanrede", "verwendet", "hinweis"], delimiter=";")
        w.writeheader()
        w.writerows(anreden)
    auffaellig = sum(1 for z in anreden if z["hinweis"])
    log(f"Anreden: {len(anreden)} geprüft, {auffaellig} auffällig | Kontrollliste (Herr/Frau prüfen): {ordner / 'anreden_pruefen.csv'}")
    log(f"{'Vorschau' if trocken else 'Outlook-Entwürfe'}: {len(protokoll)} Mails für {len({p['blz'] for p in protokoll})} Banken | Protokoll: {ordner / 'entwuerfe.csv'}")
    if ohne_mail & {c["id"] for c in blz_ctx}:
        log(f"Keine Mail aus der Pipeline (eigene Mail von Hand): {', '.join(sorted(ohne_mail & {c['id'] for c in blz_ctx}))}")
    if ohne_empfaenger:
        log(f"Banken mit Bericht, aber ohne Empfänger in data/empfaenger.csv ({len(ohne_empfaenger)}): {', '.join(ohne_empfaenger)}")
    return protokoll
