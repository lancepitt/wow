"""Mails für die BLZ-Berichte: je Empfänger eine .eml-Datei (8b), auf Wunsch ein Outlook-Entwurf (8c, nie ein Versand),
und Schritt 10: Versand aller .eml-Dateien über Outlook, nur mit SENDEN_FREIGABE = "SENDEN <Berichtsmonat>" (sende_eml).

Empfänger stehen in data/versand/empfaenger.csv (Spalten blz;email;briefanrede;art). Die Liste baut qc/empfaenger.py aus der
RAITEC-Liste der Ansprechpartner auf (Notebook Schritt 8a); sie kann auch von Hand gepflegt werden.
`art` = erst (Erstbericht) oder folge (Folgebericht). Text, Betreff, Absender und Lesehilfe wie im bisherigen Versand-Notebook;
die Mail enthält keine Zahlen, die Ergebnisse stehen im Bericht.
"""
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
        bericht = cfg.output_dir / "Excel" / f"{blz}_Bericht_QC_Beratungsqualität_{cfg.monat}.xlsm"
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


# ---- Schritt 10: Mails aus den .eml-Dateien senden -----------------------------------------------------------------
GESENDET = "gesendet.csv"
_GESENDET_SPALTEN = ["zeit", "benutzer", "art", "eml", "empfaenger", "betreff", "anhaenge"]


def freigabe_text(cfg: Config):
    """Text, der in SENDEN_FREIGABE stehen muss, damit Schritt 10 sendet, z. B. „SENDEN 2026-11“."""
    return f"SENDEN {cfg.monat}"


def _lies_eml(pfad: Path):
    """(Empfänger, Betreff, HTML-Text, [(Dateiname, Bytes)], Absender) aus einer .eml-Datei von schreibe_eml()."""
    from email import policy
    from email.parser import BytesParser

    with fehler.datei(pfad, f"Die Maildatei {pfad.name}"):
        m = BytesParser(policy=policy.default).parsebytes(pfad.read_bytes())
    teil = m.get_body(preferencelist=("html",))
    if teil is None:
        raise fehler.KlarerFehler(f"{pfad.name}: kein HTML-Text gefunden. Schritt 8b erneut ausführen.")
    anhaenge = [(a.get_filename() or "Anhang", a.get_payload(decode=True) or b"") for a in m.iter_attachments()]
    return str(m["To"] or "").strip(), str(m["Subject"] or "").strip(), teil.get_content(), anhaenge, str(m["From"] or ABSENDER)


def _gesendet(pfad: Path):
    """{(empfaenger klein, betreff)} aller echt gesendeten Mails laut Protokoll."""
    if not pfad.exists():
        return set()
    with fehler.datei(pfad, f"Das Sendeprotokoll {pfad.name}"), open(pfad, encoding="utf-8-sig", newline="") as f:
        return {(z["empfaenger"].casefold(), z["betreff"]) for z in csv.DictReader(f, delimiter=";") if z.get("art") == "echt"}


def _protokolliere(pfad: Path, zeile):
    neu = not pfad.exists()
    with fehler.datei(pfad, f"Das Sendeprotokoll {pfad.name}"), open(pfad, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=_GESENDET_SPALTEN, delimiter=";")
        if neu:
            w.writeheader()
        w.writerow(zeile)


@gesperrt("Mails senden")
def sende_eml(cfg: Config, freigabe="", test_an=None, erneut=False, nur_blz=None, log=print):
    """Schritt 10: sendet jede Mail aus output/<Monat>/Versand/eml/ über das Outlook dieses Rechners (Mail.Send).

    Gesendet wird nur, wenn `freigabe` genau freigabe_text(cfg) ist („SENDEN <Berichtsmonat>“); sonst zeigt die Funktion nur,
    was sie senden würde. Empfänger, Betreff, Text und Anhänge kommen unverändert aus der .eml-Datei, Absender
    marktforschung@rlbooe.at. Jede gesendete Mail steht sofort in Versand/gesendet.csv; ein weiterer Lauf sendet nur noch die
    fehlenden (Abbruch: einfach erneut ausführen). `erneut=True` sendet auch schon gesendete noch einmal.
    `test_an`: alle Mails nur an diese Adresse, Betreff mit [TEST]; zählt nicht als gesendet.
    `nur_blz`: nur Mails dieser Banken (Dateiname beginnt mit der BLZ).
    """
    ordner = cfg.output_dir / "Versand"
    eml_ordner = ordner / "eml"
    protokoll = ordner / GESENDET
    dateien = sorted(eml_ordner.glob("*.eml")) if eml_ordner.exists() else []
    if nur_blz:
        dateien = [p for p in dateien if p.name.split("_")[0] in {str(b) for b in nur_blz}]
    if not dateien:
        log(f"Keine Maildateien in {eml_ordner}. Erst Schritt 8b ausführen.")
        return {"gesendet": 0, "offen": 0}
    mails = []
    for p in dateien:
        an, betreff_, body, anhaenge, absender = _lies_eml(p)
        mails.append({"eml": p, "an": an, "betreff": betreff_, "body": body, "anhaenge": anhaenge, "absender": absender})
    if not test_an:
        aus_test = [m["eml"].name for m in mails if m["betreff"].startswith("[TEST]")]
        if aus_test:
            raise fehler.KlarerFehler(
                f"{len(aus_test)} Maildateien stammen aus einem Testlauf (Betreff mit [TEST], z. B. {aus_test[0]}). "
                f"Es wurde nichts gesendet. Erst Schritt 8b ohne MAIL_TEST_AN erneut ausführen, dann diese Zelle.")
    schon = set() if (erneut or test_an) else _gesendet(protokoll)
    offen = [m for m in mails if test_an or (m["an"].casefold(), m["betreff"]) not in schon]
    soll = freigabe_text(cfg)
    ziel = f"an die Testadresse {test_an}" if test_an else "an die echten Empfänger"
    log(f"{len(mails)} Maildateien in {eml_ordner}, davon {len(mails) - len(offen)} schon gesendet, {len(offen)} zu senden ({ziel}).")
    if (ordner / "outlook_angelegt.txt").exists() and not test_an:
        log("Hinweis: Für diesen Monat wurden auch Outlook-Entwürfe angelegt (8c). Diese Entwürfe nicht zusätzlich senden, "
            "sondern in Outlook löschen.")
    if (freigabe or "").strip() != soll:
        for m in offen[:200]:
            log(f"  würde senden: {m['eml'].name} -> {test_an or m['an']}")
        log(f"NICHTS GESENDET. Zum Senden in dieser Zelle SENDEN_FREIGABE = \"{soll}\" setzen und die Zelle erneut ausführen.")
        return {"gesendet": 0, "offen": len(offen), "freigabe": False}
    if not offen:
        log("Alle Mails sind schon gesendet. Noch einmal senden: ERNEUT_SENDEN = True.")
        return {"gesendet": 0, "offen": 0, "freigabe": True}
    try:
        import win32com.client
        outlook = win32com.client.Dispatch("outlook.application")
    except Exception as e:
        if not (isinstance(e, ImportError) or fehler.ist_outlook_fehler(e)):
            raise
        raise fehler.klar(fehler.outlook_text(e) + " Es wurde noch keine Mail gesendet.", e) from None
    import tempfile

    gesendet = 0
    with tempfile.TemporaryDirectory(prefix="qc_senden_") as tmp:
        for m in offen:
            subject = m["betreff"] if (not test_an or m["betreff"].startswith("[TEST]")) else "[TEST] " + m["betreff"]
            try:
                mail = outlook.CreateItem(0)
                mail.Subject = subject
                mail.To = test_an or m["an"]
                mail.SentOnBehalfOfName = ABSENDER
                for i, (name, daten) in enumerate(m["anhaenge"]):
                    ablage = Path(tmp) / str(i)
                    ablage.mkdir()
                    (ablage / name).write_bytes(daten)
                    mail.Attachments.Add(str(ablage / name))
                mail.HTMLBody = m["body"]
                mail.Send()
            except Exception as e:
                if not fehler.ist_outlook_fehler(e):
                    raise
                raise fehler.klar(f"{fehler.outlook_text(e)} {gesendet} Mails sind gesendet und stehen in {protokoll}; "
                                  f"{m['eml'].name} und die folgenden nicht. Zelle erneut ausführen: Es werden nur die "
                                  f"fehlenden gesendet.", e) from None
            gesendet += 1
            _protokolliere(protokoll, {"zeit": f"{datetime.now():%d.%m.%Y %H:%M:%S}", "benutzer": getpass.getuser(),
                                       "art": "test" if test_an else "echt", "eml": m["eml"].name, "empfaenger": test_an or m["an"],
                                       "betreff": subject, "anhaenge": "; ".join(n for n, _ in m["anhaenge"])})
    log(f"Gesendet: {gesendet} Mails {ziel} | Protokoll: {protokoll}")
    return {"gesendet": gesendet, "offen": len(offen) - gesendet, "freigabe": True}
