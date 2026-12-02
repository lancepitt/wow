"""Kundenspezifische Texte des QC-Berichts an EINER Stelle (Bankname, Gruppe, Fragetexte, Item-Texte).

Alle anderen Module lesen diese Texte nur von hier. Für eine andere Kundin / zum Anonymisieren nur diese Datei anpassen.
"""

# Kurzbezeichnungen in Grafiken und Legenden
BANK_KURZ = "RB"                      # Vergleichswert im Dashboard KST ("RB: 76%", "Ø Wert RB", "TOP 3 RANKING IN RB")
GRUPPE_KURZ = "OÖ"                    # Vergleichswert im Dashboard BLZ ("OÖ: 70%", "RANKING IN OÖ")
GRUPPE_LANG = "Raiffeisen OÖ"         # Legende/Fußzeile Dashboard BLZ ("Ø Wert Raiffeisen OÖ")
GRUPPE_VERBUND = "RBGOÖ"              # Legende Dashboard BLZ ("auswertbaren BLZ in der RBGOÖ")
KUNDEN_GRUPPE = "Raiffeisenkund:innen"  # Eckdaten Dashboard BLZ ("n=... Raiffeisenkund:innen nach ...")

# Fragetexte der Textblätter
FRAGE_TEXT_BANK = '"Was sind die Gründe, warum Sie Ihre Raiffeisenbank nicht stärker weiterempfehlen?"'
FRAGE_TEXT_BERATUNG = '"Was sind die Gründe, warum Sie die Beratung nicht stärker weiterempfehlen?"'
FRAGE_TEXT_VORSCHLAG = ('"Wie könnte man die Beratung bei der Raiffeisenbank Ihrer Ansicht nach weiter verbessern? '
                        'Gibt es etwas, das noch nicht so gut geklappt hat?"')

# Überschriften der Detailblöcke
BLOCK_ZUFRIEDENHEIT = ("ZUFRIEDENHEIT: Wenn Sie an Ihre Raiffeisenbank denken, wie zufrieden sind Sie als Kunde / Kundin "
                       "alles in allem mit der Bank / mit der Beratung?")
BLOCK_BERATUNG = "BERATUNG: Inwieweit treffen folgende Aussagen auf Ihr letztes Beratungsgespräch zu?"
BLOCK_SERVICE = ("SERVICE & BETREUUNG: Inwieweit treffen folgende Aussagen auf die Service- und Betreuungsqualität "
                 "in Ihrer Raiffeisenbank zu?")
BLOCK_WEITEREMPFEHLUNG = "WEITEREMPFEHLUNG: Werden Sie aufgrund Ihrer Erfahrungen die Raiffeisenbank und die Beratung weiterempfehlen?"

# Item-Texte je Datenfeld
LABELS = {
    "BankZufriedenheit": "Bank", "BeratungZufriedenheit": "Beratung",
    "Gespraech_FinanzielleSituation": "- wurde meine aktuelle finanzielle Situation besprochen",
    "Gespraech_SpezielleBeduerfnisse": "- wurde auf meine speziellen Bedürfnisse eingegangen",
    "Gespraech_RichtigeLoesung": "- wurde genau die richtige Lösung für mein Anliegen gefunden",
    "Gespraech_Mehrwert": "- konnte ich einen persönlichen Mehrwert erkennen",
    "Berater_Verstaendlich": "- hat die Inhalte verständlich erklärt",
    "Berater_Vorbereitung": "- war auf das Gespräch gut vorbereitet",
    "Berater_Kompetenz": "- war kompetent",
    "Berater_PreisLeistung": "- hat mich (…) über Zinsen/Gebühren/Konditionen informiert",
    "ServiceQ_Wohlfuehlen": "(…) es herrscht eine angenehme Atmosphäre",
    "ServiceQ_Willkommen": "(…) Eindruck willkommen zu sein",
    "ServiceQ_OnlineServices": "(…) Online-Services (...) sind einfach zu bedienen",
    "ServiceQ_Zuverlaessigkeit": "(…) halten Vereinbarungen zuverlässig ein",
    "ServiceQ_Erreichbarkeit": "(…) Ansprechperson ist problemlos erreichbar",
}
