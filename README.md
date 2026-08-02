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
```

## Setup / Anpassungen vor dem produktiven Einsatz

Die folgenden Punkte im Skript **müssen geprüft/angepasst werden**, bevor die
erzeugten Dateien als echte E-Rechnungen versendet werden:

1. **Verkäuferdaten** (`SELLER_*`-Konstanten): Aus der bestehenden
   Rechnungsvorlage (Beispiel-PDF) übernommen. Bitte insbesondere
   `SELLER_VAT_ID`/`SELLER_TAX_NUMBER`, IBAN/BIC und Adresse gegenprüfen.
2. **Mengeneinheiten** (`UNIT_CODE_MAP`): Access liefert Einheiten als
   Freitext (`l`, `kg`, `dt`, ...). Bisher unbekannte Einheiten fallen auf
   `C62` (Stück) zurück und werden im Log als Warnung ausgegeben - die
   Zuordnung sollte dann ergänzt werden.
3. **UStTyp-Codes** (`USTTYP_ZERO_RATE_CATEGORY_MAP`): Wird nur zur
   Unterscheidung bei 0% Steuersatz benötigt (steuerbefreit vs. "echt" 0%
   steuerbar). Solange der Steuersatz > 0 ist, verwendet das Skript ohnehin
   automatisch die EN16931-Kategorie "S".
4. **ZUGFERD_XSD_PRUEFEN**: Standardmäßig aktiv (`True`), damit ungültige
   XML nicht unbemerkt in Umlauf kommt. Erfordert, dass die factur-x-Library
   ihre XSD-Dateien lokal zur Verfügung hat (Standard bei `pip install`).
5. **ZUGFERD_AKTIV**: Not-Aus-Schalter. Bei `False` verhält sich das Skript
   wie vor der ZUGFeRD-Umstellung (reines Access-PDF ohne eingebettete
   E-Rechnung).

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

## Test

`build_zugferd_xml()` wurde gegen reale Access-Datensätze geprüft
(einfache und mehrzeilige Rechnungen, 7 % und 19 % USt., SEPA-Lastschrift):
Die berechnete Bruttosumme stimmt jeweils exakt mit `Rechnung_Bruttosumme`
aus Access überein. Ebenso getestet: Verhalten bei fehlgeschlagener
ZUGFeRD-Erzeugung (Quelldateien bleiben liegen) und Konsolen-Filterung der
factur-x-Log-Meldungen.
