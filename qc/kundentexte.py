"""Kundenspezifische Texte des QC-Berichts an EINER Stelle (Bankname, Gruppe, Fragetexte, Item-Texte).

HIER NUR NEUTRALE PLATZHALTER: vor dem Einsatz durch die echten Texte ersetzen.

Alle anderen Module lesen diese Texte nur von hier. Für eine andere Kundin / zum Anonymisieren nur diese Datei anpassen.
"""

# Kurzbezeichnungen in Grafiken und Legenden
BANK_KURZ = "BANK"                    # Vergleichswert im Dashboard KST
GRUPPE_KURZ = "GRUPPE"                # Vergleichswert im Dashboard BLZ
GRUPPE_LANG = "Gruppe gesamt"         # Legende/Fußzeile Dashboard BLZ
GRUPPE_VERBUND = "Bankengruppe"       # Legende Dashboard BLZ
KUNDEN_GRUPPE = "Kund:innen"          # Eckdaten Dashboard BLZ

# Fragetexte der Textblätter
FRAGE_TEXT_BANK = '"FRAGE 1: Gründe, warum die Bank nicht stärker weiterempfohlen wird"'
FRAGE_TEXT_BERATUNG = '"FRAGE 2: Gründe, warum die Beratung nicht stärker weiterempfohlen wird"'
FRAGE_TEXT_VORSCHLAG = '"FRAGE 3: Verbesserungsvorschläge zur Beratung"'

# Überschriften der Detailblöcke
BLOCK_ZUFRIEDENHEIT = "ZUFRIEDENHEIT: Fragetext"
BLOCK_BERATUNG = "BERATUNG: Fragetext"
BLOCK_SERVICE = "SERVICE & BETREUUNG: Fragetext"
BLOCK_WEITEREMPFEHLUNG = "WEITEREMPFEHLUNG: Fragetext"

# Item-Texte je Datenfeld
LABELS = {
    "BankZufriedenheit": "BankZufriedenheit",
    "BeratungZufriedenheit": "BeratungZufriedenheit",
    "Gespraech_FinanzielleSituation": "Gespraech_FinanzielleSituation",
    "Gespraech_SpezielleBeduerfnisse": "Gespraech_SpezielleBeduerfnisse",
    "Gespraech_RichtigeLoesung": "Gespraech_RichtigeLoesung",
    "Gespraech_Mehrwert": "Gespraech_Mehrwert",
    "Berater_Verstaendlich": "Berater_Verstaendlich",
    "Berater_Vorbereitung": "Berater_Vorbereitung",
    "Berater_Kompetenz": "Berater_Kompetenz",
    "Berater_PreisLeistung": "Berater_PreisLeistung",
    "ServiceQ_Wohlfuehlen": "ServiceQ_Wohlfuehlen",
    "ServiceQ_Willkommen": "ServiceQ_Willkommen",
    "ServiceQ_OnlineServices": "ServiceQ_OnlineServices",
    "ServiceQ_Zuverlaessigkeit": "ServiceQ_Zuverlaessigkeit",
    "ServiceQ_Erreichbarkeit": "ServiceQ_Erreichbarkeit",
}
