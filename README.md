# Quick Checks: Aufbau, neue Studie, Betrieb auf dem Share

Stand 27.11.2026. Jede Studie liegt in einem eigenen Ordner mit demselben Aufbau. Die Auswertung (`04_Pipeline`) findet alle
Dateien relativ zu ihrem eigenen Ort. Der ganze Ordner `02_Quick Checks neu` lässt sich deshalb verschieben, umbenennen
oder auf einen Share kopieren, ohne dass etwas angepasst werden muss. Laufwerksbuchstaben oder feste Pfade gibt es nicht.

## Aufbau

```
02_Quick Checks neu/
  README.md                  diese Datei
  _Vorlage_Studie/           Kopiervorlage für eine neue Studie (inkl. 04_Pipeline ohne Daten)
  01_Allgemeine Unterlagen/  studienübergreifend: Präsentationen, Folienmaster, Stammdaten, Betriebsvereinbarung
  02_After Sales/            Beratungsqualität, läuft monatlich
  03_Videoberatung/ ...      weitere Studien, gleicher Aufbau wie die Vorlage
  99_Archiv/                 Abgeschlossenes und Altbestände
```

Jede Studie:

| Ordner | Inhalt |
|---|---|
| `00_Projekt` | Projektblatt, Fragebogen, Korrespondenz, Stammdaten |
| `01_Monatslauf` | Checkliste des Monatslaufs |
| `02_Ergebnisse` | Berichte, Mails und Manifest je Monat; schreibt die Pipeline im letzten Schritt (Ablage) |
| `03_Sonderanalysen` | Ad-hoc-Auswertungen |
| `04_Pipeline` | Notebook, Programm (`qc/`), Steuerdateien (`config/`), Tibco-Abfrage (`sql/`), Arbeitsdaten (`data/`, `output/`) |
| `99_Archiv` | alte Fassungen der Studie, auch alte Pipeline-Ordner |

## Neue Studie anlegen

1. `_Vorlage_Studie` kopieren und umbenennen, z. B. `05_Firmenkunden`.
2. In `04_Pipeline/config/umfragen.csv` die LimeSurvey-ID(s) und Kurznamen eintragen.
3. `config/felder_limesurvey.csv` an die Fragecodes des neuen Fragebogens anpassen.
4. `config/einstellungen.csv` (Schwellenwerte, Vergleichsgruppe), `config/banken.csv` und `data/versand/empfaenger.csv` prüfen.
5. Im Notebook nur Schritt 1 (LimeSurvey) ausführen. Meldet er fehlende Spalten, Schritt 3 wiederholen.
6. Weicht der Fragebogen inhaltlich von After Sales ab (andere Fragen, andere Kennzahlen), müssen `sql/`,
   `qc/kennzahlen.py` und das Berichtslayout (`qc/excel_*`, `qc/pdf_bericht.py`) von einer Entwicklerin oder einem
   Entwickler angepasst werden. Das geht nicht über die Steuerdateien.
7. Testlauf mit `TEST_BLZ = ["<eine BLZ>"]` in der Einstellungszelle, Ergebnis in `output/` prüfen, dann den vollen Lauf.

`04_Pipeline/VORLAGE_VERSION.txt` sagt, aus welchem Stand der Vorlage eine Studie stammt. Wird ein Fehler in `qc/` behoben
(z. B. in der Anonymisierung), die Änderung in die Vorlage und in jede laufende Studie übernehmen und die Version erhöhen.

## Monatslauf

Ab dem 1. eines Monats das Notebook `04_Pipeline/QuickChecks_Pipeline.ipynb` von oben ausführen. Der Berichtsmonat ist
automatisch der Vormonat (Lauf am 01.12. ergibt November); nur für Nachläufe `BERICHTSMONAT = "JJJJ-MM"` setzen.

## Empfänger und Anrede der Mails

Die Empfänger baut Schritt 8a jeden Monat neu aus der RAITEC-Liste der Ansprechpartner auf:
1. Im RAITEC Data-Hub (Ansprechpartner) die Liste herunterladen und als
   `04_Pipeline/data/versand/RAITEC Data-Hub_Ansprechpartner.xlsx` speichern (Name gleich lassen).
2. Übernommen werden die Rollen in `config/empfaenger_rollen.csv` (bisher Geschäftsleitung 1, Geschäftsleiter Markt,
   Geschäftsleiter Marktfolge, VertriebsleitungzA, Vertriebsleitung). Jede Adresse bekommt je Bank nur eine Mail, auch wenn
   die Person in RAITEC mehrere Rollen hat.
3. Herr oder Frau ergibt sich aus dem Vornamen: `config/vornamen_frau.txt` und `config/vornamen_herr.txt`. Unbekannte
   Vornamen bekommen „Sehr geehrte Damen und Herren“ und werden im Notebook genannt; dann den Namen in die passende Liste
   eintragen und Schritt 8a wiederholen. Feste Ausnahmen (z. B. mit Titel) je Adresse in `config/anreden_korrektur.csv`.
4. Erstbericht oder Folgebericht: Folgebericht, wenn die Bank in einem früheren Monat schon einen Bericht hatte.
5. Ergebnis: `data/versand/empfaenger.csv` (die alte Liste geht nach `data/versand/archiv/`), Protokoll jeder RAITEC-Zeile
   in `output/<Monat>/Versand/empfaenger_aufbau.csv`.

Mit `EMPFAENGER_AUS_RAITEC = False` bleibt `empfaenger.csv` unverändert und kann von Hand gepflegt werden (Spalten
`blz;email;briefanrede;art`). Vor jeder Mail wird die Anrede geprüft: leer oder „geehrte Herr“/„geehrter Frau“ wird zu
„Sehr geehrte Damen und Herren“; alle Anreden stehen in `output/<Monat>/Versand/anreden_pruefen.csv`.

**34000 (RLB OÖ)** steht in `BANKEN_OHNE_STANDARDMAIL`: bekommt das PDF der RBG OÖ, aber keine Mail aus der Pipeline. Die
Mail an 34000 wird wie bisher von Hand geschrieben.

**Outlook-Entwürfe** legt Schritt 8c im Outlook des Rechners an (Absender marktforschung@rlbooe.at, Lesehilfe im Anhang),
nie ein Versand. Je Monat nur einmal; `output/<Monat>/Versand/outlook_angelegt.txt` verhindert doppelte Entwürfe. Zum Testen
`MAIL_TEST_AN` auf die eigene Adresse setzen.

## Nach dem Lauf (von Hand)

1. **SMART BI Portal:** Das Vertriebscontrolling lädt die Berichte aus dem bisherigen Ordner `02_After Sales\AktuelleBerichte`
   im alten Quick-Checks-Ordner. Bis das umgestellt ist, die Excel-Berichte aus `02_Ergebnisse/<Monat>/` dorthin kopieren
   (keine Dateien von 34000) und dem Vertriebscontrolling Bescheid geben.
2. **34000:** PDF und eigene Mail von Hand. Die Teilberichte `34000_RLB_Bankstellen_…` und `34000_HYPO_Bankstellen_…`
   (der ganze Excel-Bericht von 34000, im Dashboard KST sind die Kostenstellen bis 350 bzw. über 350 angehakt, festgelegt
   in `config/teilberichte.csv`) gehen von Hand an die Zuständigen bei RLB und HYPO.
3. **Versand:** erst wenn die Berichte im Portal online sind, Entwürfe stichprobenartig prüfen und senden.

## Betrieb auf dem Share

**Einmal je Rechner und Person** (liegt nicht im Ordner, zieht also nicht mit um):
- Python-Umgebung mit den Paketen aus `requirements.txt` und der Jupyter-Kernel `quickchecks`. Die Umgebung nie auf den
  Share legen: Sie enthält feste Pfade und ist über das Netz sehr langsam.
- ODBC-Verbindung `tibco_dv` (Benutzer-DSN).
- Outlook (Desktop) mit Senderecht für marktforschung@rlbooe.at und das Python-Paket `pywin32` (für Schritt 8c).
- Zugangsdaten in `%USERPROFILE%\QuickChecks\.env` (Vorlage `04_Pipeline/.env.example`). Nie im Studienordner: Auf dem
  Share könnte sie jeder lesen. Eine `.env` im Pipeline-Ordner wird noch gelesen, aber mit Warnung.

**Zugriffsrechte:** `04_Pipeline/data/` enthält Tibco-Kundenkontakte, noch nicht anonymisierte Freitexte und die RAITEC-Liste mit Namen und Adressen. Den Share
(mindestens diesen Ordner) nur für die Personen freigeben, die die Auswertung machen.

**Gleichzeitige Läufe:** Während ein Schritt schreibt, liegt `04_Pipeline/LAEUFT_GERADE.txt` (wer, Rechner, Schritt, seit
wann). Ein zweiter Lauf bricht dann mit einer Meldung ab. Nach einem harten Abbruch bleibt die Datei liegen: löschen, wenn
sicher niemand mehr arbeitet; nach 3 Stunden wird sie automatisch übernommen.

**Pfadlänge:** Windows erlaubt meist 260 Zeichen je Pfad, Excel 218. Den Share-Pfad bis `02_Quick Checks neu` kurz halten.

**Keine Verknüpfungen:** keine `.lnk`-Dateien und keine Excel-Bezüge auf andere Dateien mit festem Pfad anlegen. Webadressen
(`.url`) sind unkritisch.
