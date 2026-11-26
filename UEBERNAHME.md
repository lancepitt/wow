# Übernahme: Tibco-Abruf, Anonymisierung mit Freigabe, neues Notebook (Stand 26.11.2026)

## Welche Datei ersetzt welche (1 zu 1, im Pipeline-Ordner `04_Pipeline`)

| Aus diesem Repo | Ersetzt im Pipeline-Ordner |
|---|---|
| `qc/kundendaten.py` | `qc/kundendaten.py` |
| `qc/anonymisierung.py` | `qc/anonymisierung.py` |
| `config/anonymisierung.csv` | `config/anonymisierung.csv` |
| `config/anonymisierung_muster.csv` | `config/anonymisierung_muster.csv` |
| `QuickChecks_Pipeline.ipynb` | `QuickChecks_Pipeline.ipynb` |

Nicht kopieren: `UEBERNAHME.md`, `_pruefhilfe/`. Alle anderen Dateien bleiben unverändert (`regeln.py`, `steuerung.py`,
`config.py`, `daten.py` usw. brauchen keine Änderung).

Vorher die alten Dateien sichern, z. B. nach `99_Archiv/2026-11-26/`.

## Vor dem Ersetzen: Abschrift prüfen

`qc/anonymisierung.py` und `qc/kundendaten.py` beruhen auf einer Abschrift von Fotos. In VS Code alt und neu vergleichen
(rechte Maustaste auf die alte Datei, *Select for Compare*, dann auf die neue, *Compare with Selected*):

- **anonymisierung.py:** Erwartet sind genau die Änderungen in `_pruefhilfe/anonymisierung.diff`. Taucht im Vergleich
  zusätzlich eine andere Zeile auf, ist das ein Abschreibfehler: dann die Zeile aus der alten Datei übernehmen.
- **kundendaten.py:** Neu sind `SQL_PLATZHALTER`, `AbrufFehler`, `_monat_lesen`, `sql_fuer_monat`, `pruefe_abruf`, der
  Parameter `neu_ab` in `kontakte_abrufen` und der Parameter `log` samt Prüfung in `abruf_tibco`. Der Rest muss gleich sein
  (bis auf den Docstring und einen Kommentar mit Umlauten statt `ä`).

## Erster Lauf danach

1. Kernel neu starten.
2. Einstellungszelle prüfen. **Neu:** die Variable heißt jetzt `ZUSAMMENGELEGTE_BLZ` (vorher `ZUSAMMENGELEGT_BLZ`), passend
   zu `qc/config.py`. Wer dort Fusionen eingetragen hatte, überträgt sie.
3. Zellen von oben ausführen. Schritt 3 legt `data/anonymisierung/pruefung/freigabe_755359.xlsx` (und `_655359`) an, Schritt 3c
   hält an, solange Texte offen sind.
4. Prüfdatei bearbeiten (Blatt *Anleitung*), speichern, schließen, ab Schritt 3b weiter.

## Was sich ändert

**Tibco (`kundendaten.py`)**
1. Fehlt in der SQL der Text `current_date - 28`, bricht der Abruf mit klarer Meldung ab (vorher: still falscher Monat).
2. `kontakte_abrufen(cfg, neu_ab="JJJJ-MM")` holt alle Monate ab diesem Monat neu; im Notebook `TIBCO_NEU_AB`. Kein Verschieben
   von Dateien mehr nötig.
3. Jeder Abruf wird vor dem Ersetzen geprüft: Spalten laut `felder_tibco.csv`, mindestens ein Kontakt, Kontakte im richtigen
   Monat. Bei einem Fehler bleibt die alte Monatsdatei unverändert, die `.part`-Datei wird entfernt.

**Anonymisierung**
- Textmuster sind jetzt aktiv: E-Mail, IBAN, Kartennummer, Telefon (neue Regel, die Beträge wie 250.000 stehen lässt) und neu
  Konto-, Kunden-, Depot- und Vertragsnummern nach dem Stichwort.
- Das Sprachmodell ist abschaltbar (`ANONYMISIERUNG_KI` im Notebook, Vorgabe `False`; Regel `llm` in `anonymisierung.csv`).
- Neue Regel `pruefung`: neue Texte kommen erst nach Freigabe durch einen Menschen in die Berichte. Freigegebene Texte gehen in
  den Bestand und werden nie erneut geprüft. Protokoll in `pruefung/freigabe_protokoll.csv`, Kopie jeder geprüften Datei in
  `pruefung/erledigt/`.
- Mit `FREIGABE_DURCH_MENSCH = False` und `ANONYMISIERUNG_KI = True` läuft alles wie bisher.

**Notebook**
- Alle Schalter in der Einstellungszelle: LimeSurvey-Vollexport, Tibco neu ab, KI, Freigabe, Testlauf (`TEST_BLZ`),
  Weiter ohne Freitexte.
- Neue Schritte 3b (Freigabe übernehmen) und 3c (Kontrolle vor den Berichten).
- Prüfzelle 7 berücksichtigt den Testlauf; Ablage (Schritt 9) läuft im Testlauf nicht, weil sie im Ziel Dateien entfernt.
- Die doppelte Zelle „Module neu laden“ ist entfallen: nach einem Dateiaustausch den Kernel neu starten.

## Getestet

Lokal mit erfundenen Daten und nachgebauter Tibco-Verbindung: Abruf fehlender Monate, `neu_ab`, alle Fehlerfälle (leer,
falscher Monat, fehlende Spalte, fehlender Platzhalter), Anonymisierung mit und ohne KI (KI-Antwort simuliert), Freigabe in
zwei Etappen, Sicherheitsnetz für eingetippte Nummern, Notebook-Zellen 1 bis 3c. Nicht getestet: echte Tibco-, LimeSurvey- und
Azure-Verbindung, Schritte 4 bis 9 mit echten Daten.
