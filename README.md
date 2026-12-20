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

Bei jeder erfolgreich verarbeiteten Rechnung werden Positionen mit
`Auftragsposition_Dieselverbrauch` automatisch in die CSV-Protokolldatei
`DIESEL_CSV_PATH` (siehe `config.py`) eingetragen. Wichtig:
`Auftragsposition_Dieselverbrauch` ist ein **Faktor** (Liter je
Mengeneinheit der Position), kein Absolutwert - der tatsächliche
Dieselverbrauch ist `Menge * Faktor` (wird so in der CSV gespeichert).

**Nacherfassung bereits verarbeiteter Rechnungen** (z.B. alle Rechnungen
eines Jahres, falls diese Erfassung erst nachträglich eingeführt wurde):
Access kann die betreffenden Rechnungen erneut als XML (PDF wird dafür
nicht benötigt) in das Verzeichnis `DIESEL_BACKFILL_DIR` exportieren.
Anschließend:
```
python diesel_backfill.py
```
Das Skript liest nur die XML-Dateien dort, verändert/löscht nichts, und
überspringt Rechnung-IDs, die schon in der CSV stehen (keine
Doppelzählung bei mehrfachem Ausführen oder Überschneidung mit der
laufenden Erfassung).

**Jährliche Auswertung und Versand** (`dieselstatistik.py`): Summiert den
Dieselverbrauch je Kunde für ein Jahr und erzeugt je Kunde ein PDF, versendet
per E-Mail:
```
python dieselstatistik.py [JAHR]
```
Ohne Jahresangabe wird das Vorjahr verwendet. Kunden ohne hinterlegte
E-Mail-Adresse werden übersprungen (PDF wird trotzdem erzeugt und unter
`DIESEL_STATEMENT_DIR/<Jahr>/` abgelegt) und am Ende protokolliert - es
geht also nichts unbemerkt unter, es wird nur nicht automatisch per Post
verschickt.

Das PDF übernimmt Briefkopf und Fußzeile optisch exakt von der echten
Rechnungsvorlage (Logo, Firmenblock, Kontaktdaten, Steuernummer/
Bankverbindung) - inklusive der Original-Schriftart (`assets/*.ttf`,
aus einer echten Rechnung extrahiert) und des Original-Logos
(`assets/logo.png`). Es wird dabei **kein** echtes Rechnungs-PDF als
Hintergrund wiederverwendet (das würde fremde Kundendaten unsichtbar, aber
weiterhin textextrahierbar im PDF hinterlassen) - der komplette Briefkopf
wird aus Logo + exakt vermessenen Textpositionen neu zusammengesetzt.
Neue Firmendaten dafür in `config.py`: `SELLER_NAME_TITLE`,
`SELLER_NAME_SUBTITLE`, `SELLER_MOBILE`, `SELLER_KFZ`.

Ist eine Rechnung lang (viele Lieferungen im Jahr), wird das PDF automatisch
mehrseitig, jede Seite mit vollständigem Briefkopf/Fußzeile.

## Test

`build_zugferd_xml()` wurde gegen reale Access-Datensätze geprüft
(einfache und mehrzeilige Rechnungen, 7 % und 19 % USt., SEPA-Lastschrift):
Die berechnete Bruttosumme stimmt jeweils exakt mit `Rechnung_Bruttosumme`
aus Access überein. Ebenso getestet: Verhalten bei fehlgeschlagener
ZUGFeRD-Erzeugung (Quelldateien bleiben liegen), Konsolen-Filterung der
factur-x-Log-Meldungen, End-to-End-Lauf gegen die echte factur-x-Bibliothek
(Version 7.10) inkl. Rücklesen der eingebetteten XML aus dem erzeugten PDF,
sowie die Dieselverbrauchs-Erfassung (laufend und per Nacherfassung,
inklusive Duplikatsvermeidung).
