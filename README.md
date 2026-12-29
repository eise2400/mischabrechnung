# mischabrechnung
Umsetzen der Rechnungen in ZUGFeRD

Verarbeitet die von der Access-Anwendung je Rechnung erzeugten Dateipaare
(`Rechnung_<ID>.pdf` + `Rechnung_<ID>.xml`) aus `VonAccess` und verteilt sie
je nach Datensatz (`<Versand><E-Mail>` vorhanden oder nicht) zum Drucken oder
per E-Mail-Versand.

Aus dem PDF und dem Datensatz wird zusätzlich eine **ZUGFeRD/Factur-X-PDF**
(Profil EN16931 / "COMFORT") erzeugt: Die Rechnungsdaten aus dem
Access-Datensatz werden als strukturierte CII-XML in das vorhandene PDF
eingebettet, bevor es gedruckt oder versendet wird.

## Installation

```
pip install -r requirements.txt
cp config.example.py config.py
```

Anschließend `config.py` mit den eigenen Zugangs- und Firmendaten befüllen
(siehe unten). `config.py` enthält Zugangsdaten (SMTP-Passwort) und
Firmendaten und wird bewusst **nicht** versioniert (`.gitignore`) - sie
landet also nie auf GitHub. `config.example.py` ist die im Repo
versionierte Vorlage/Dokumentation ohne echte Zugangsdaten.

## Setup / Anpassungen vor dem produktiven Einsatz

Die folgenden Punkte in **`config.py`** (nicht im Skript selbst) müssen
geprüft/angepasst werden, bevor die erzeugten Dateien als echte
E-Rechnungen versendet werden:

1. **GMX_EMAIL / GMX_PASSWORD**: Echte SMTP-Zugangsdaten eintragen.
2. **Verkäuferdaten** (`SELLER_*`): Aus der bestehenden Rechnungsvorlage
   (Beispiel-PDF) übernommen. Bitte insbesondere
   `SELLER_VAT_ID`/`SELLER_TAX_NUMBER`, IBAN/BIC und Adresse gegenprüfen.
3. **Mengeneinheiten** (`UNIT_CODE_MAP`): Access liefert Einheiten als
   Freitext (`l`, `kg`, `dt`, ...). Bisher unbekannte Einheiten fallen auf
   `C62` (Stück) zurück und werden im Log als Warnung ausgegeben - die
   Zuordnung sollte dann ergänzt werden.
4. **UStTyp-Codes** (`USTTYP_ZERO_RATE_CATEGORY_MAP`): Wird nur zur
   Unterscheidung bei 0% Steuersatz benötigt (steuerbefreit vs. "echt" 0%
   steuerbar). Solange der Steuersatz > 0 ist, verwendet das Skript ohnehin
   automatisch die EN16931-Kategorie "S".
5. **ZUGFERD_XSD_PRUEFEN**: Standardmäßig aktiv (`True`), damit ungültige
   XML nicht unbemerkt in Umlauf kommt. Erfordert, dass die factur-x-Library
   ihre XSD-Dateien lokal zur Verfügung hat (Standard bei `pip install`).
6. **ZUGFERD_AKTIV**: Not-Aus-Schalter. Bei `False` verhält sich das Skript
   wie vor der ZUGFeRD-Umstellung (reines Access-PDF ohne eingebettete
   E-Rechnung).
7. **BCC / EML_Datei_sichern / EMAIL_senden**: Betriebs-Schalter für den
   E-Mail-Versand (Blindkopie, .eml-Sicherung, tatsächlicher Versand vs.
   Testlauf).

## Fehlerverhalten

Schlägt die PDF/ZUGFeRD-Erzeugung für eine Rechnung fehl (z. B. ungültige
ZUGFeRD-XML), bleiben PDF und XML unverändert im Quellverzeichnis
`VonAccess` liegen - nichts wird verschoben, archiviert oder gelöscht. So
geht kein Beleg verloren, und der Lauf kann nach einer Korrektur einfach
wiederholt werden.

## SEPA-Lastschrift

`Rechnung_SEPAAbbuchung` wird aktuell nur als Freitext-Hinweis in der
Rechnung abgebildet, nicht als strukturiertes ZUGFeRD-Zahlungsmittel
(TypeCode 59): EN16931 verlangt dafür zwingend eine Mandatsreferenz und
eine Gläubiger-ID, die Access nicht liefert. Für eine strukturierte Abbildung
würden die Gläubiger-Identifikationsnummer und eine Zuordnungsregel für die
Mandatsreferenz je Kunde benötigt.

## Bekannte Einschränkung: PDF/A-3-Konformität

Die von Access exportierten PDFs enthalten zwar eingebettete Schriften,
aber i. d. R. kein ICC-Farbprofil (`OutputIntent`), das für ein formal
striktes PDF/A-3 erforderlich ist. Die `factur-x`-Bibliothek ergänzt die
nötigen ZUGFeRD-/PDF/A-Metadaten und ein Standard-sRGB-Profil beim
Einbetten; **vor dem produktiven Einsatz sollte trotzdem stichprobenartig
mit einem PDF/A- bzw. ZUGFeRD-Validator (z. B. veraPDF oder der
KoSIT-/FeRD-Validator) geprüft werden**, dass die erzeugten Dateien
tatsächlich konform sind.

## Sammeldruck

Beim Zusammenführen mehrerer Rechnungen zu `Sammeldruck.pdf` (reiner
Papierausdruck) bleibt die eingebettete ZUGFeRD-XML der einzelnen
Rechnungen ggf. nicht erhalten. Das ist unschädlich, da die maßgeblichen
ZUGFeRD-Einzel-PDFs bereits vorher unverändert ins Ablage-Archiv
verschoben werden.

## Logging

INFO-Meldungen der `factur-x`-Bibliothek landen nur in `logdatei.log`, nicht
auf dem Bildschirm (dort erscheinen nur Warnungen/Fehler sowie die
Meldungen des Skripts selbst).

## Dieselverbrauchs-Statistik (jährlich je Kunde)

Die Statistik selbst kommt direkt aus einem bestehenden **Access-Bericht**
(gruppiert je Kunde) - Access bleibt alleinige Quelle der Wahrheit dafür,
keine separate Datenerfassung in diesem Projekt nötig.

**Ablauf:**
1. In Access wird der vorhandene Dieselstatistik-Bericht für alle Kunden
   als eine einzelne PDF-Datei gespeichert/exportiert
   (`DIESEL_REPORT_PDF`, siehe `config.py`).
2. Im Kopfbereich jedes Kunden-Abschnitts muss ein Textfeld mit **weißer
   Schriftfarbe** (unsichtbar beim Lesen, aber im PDF-Text enthalten)
   folgenden Inhalt haben:
   ```
   ="<Dokumentart>Dieselstatistik</Dokumentart>" &
   "<Kunde_ID>" & [Kunde_ID] & "</Kunde_ID>" &
   "<Kunde_Vorname>" & [Kunde_Vorname] & "</Kunde_Vorname>" &
   "<Kunde_Nachname>" & [Kunde_Nachname] & "</Kunde_Nachname>" &
   "<Kunde_Geschlecht>" & [Kunde_Geschlecht] & "</Kunde_Geschlecht>" &
   "<Kunde_AnredeDu>" & [Kunde_AnredeDu] & "</Kunde_AnredeDu>" &
   "<Kunde_EmailAdresse>" & [Kunde_EmailAdresse] & "</Kunde_EmailAdresse>"
   ```
   (Feldnamen in eckigen Klammern an die tatsächlichen Access-Feldnamen
   anpassen.) Access darf dieses Textfeld auf jeder Seite eines
   mehrseitigen Kunden-Abschnitts wiederholen (z.B. "Gruppenkopfzeile
   wiederholen") - `dieselstatistik.py` erkennt das und behandelt
   aufeinanderfolgende Seiten mit derselben `Kunde_ID` als einen
   zusammenhängenden Abschnitt.
3. **Aufteilen und kontrollieren** (versendet noch nichts):
   ```
   python dieselstatistik.py split [JAHR]
   ```
   Teilt die Gesamt-PDF anhand der Markierung in Einzel-PDFs je Kunde auf
   (`DIESEL_VERSAND_DIR`) und schreibt zusätzlich eine Übersichtsdatei
   `Uebersicht_<Jahr>.csv` (Kunde, E-Mail, ermittelte Anrede, Status) - vor
   dem eigentlichen Versand prüfen, ob die Anrede je Kunde korrekt ist und
   stichprobenartig einzelne PDFs öffnen.
4. **Versenden** (erst nach der Kontrolle):
   ```
   python dieselstatistik.py send [JAHR]
   ```
   Versendet die bereits aufgeteilten PDFs aus `DIESEL_VERSAND_DIR` per
   E-Mail - mit derselben Firma/Du/Sie-Anrede-Logik wie beim
   Rechnungsversand, über eigene Vorlagen (`DIESEL_EMAIL_DU`/`_SIE`/`_FIRMA`
   + `_HTML`, Platzhalter `{anrede}`, `{vorname}`, `{jahr}`), und mit
   **Pause zwischen den E-Mails** (zufällig 3–7 Minuten, wie beim
   Rechnungsversand). Bricht bei einem echten SMTP-Fehler den gesamten
   restlichen Versand ab (nichts geht dabei verloren, einfach erneut
   `send` aufrufen). Ohne Jahresangabe wird jeweils das Vorjahr verwendet.
   Erfolgreich versendete PDFs werden nach `DIESEL_ABLAGE_DIR` archiviert;
   Kunden ohne hinterlegte E-Mail-Adresse werden übersprungen, deren PDF
   bleibt im Versand-Ordner liegen und wird am Ende protokolliert (kein
   automatischer Postversand, aber nichts geht unbemerkt unter).

**Verworfener Ansatz:** Eine frühere Version hat den Dieselverbrauch
selbst aus den Rechnungs-XML-Dateien erfasst (CSV-Protokoll) und ein
eigenes PDF mit nachgebautem Rechnungs-Briefkopf erzeugt. Das wurde zugunsten
des Access-Berichts wieder verworfen - weniger Code, eine Quelle der
Wahrheit, keine Nacherfassung nötig.

## Test

`build_zugferd_xml()` wurde gegen reale Access-Datensätze geprüft
(einfache und mehrzeilige Rechnungen, 7 % und 19 % USt., SEPA-Lastschrift):
Die berechnete Bruttosumme stimmt jeweils exakt mit `Rechnung_Bruttosumme`
aus Access überein. Ebenso getestet: Verhalten bei fehlgeschlagener
ZUGFeRD-Erzeugung (Quelldateien bleiben liegen), Konsolen-Filterung der
factur-x-Log-Meldungen, End-to-End-Lauf gegen die echte factur-x-Bibliothek
(Version 7.10) inkl. Rücklesen der eingebetteten XML aus dem erzeugten PDF,
sowie `dieselstatistik.py` gegen eine synthetische Mehrkunden-PDF
(normaler Einzelkunde, Kunde ohne E-Mail, sowie ein über zwei Seiten
laufender Kunde mit wiederholter Markierung) - inklusive `split`/`send`
getrennt, Übersichtsdatei-Inhalt, Wartezeit zwischen E-Mails (nur vor dem
jeweils nächsten tatsächlichen Versand, nicht vor übersprungenen Kunden)
und Abbruch des gesamten restlichen Versands bei einem simulierten
SMTP-Fehler.
