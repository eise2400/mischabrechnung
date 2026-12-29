# Rechnungsversand für Mischabrechnung
VERSION = "1.5.1"
# Version 1.5.1 vom 29.12.2026
# - SELLER_VAT_ID und SELLER_TAX_NUMBER werden jetzt beide ausgegeben,
#   falls beide gesetzt sind (vorher nur die USt-IdNr., Steuernummer
#   wurde dann unterdrückt). USt-IdNr. erfüllt BR-CO-26 direkt über BT-31,
#   zusätzlich weiterhin über die generische Verkäufer-Kennung (BT-29).
# Version 1.5.0 vom 29.12.2026
# - Dieselverbrauchs-Erfassung (diesel.py/diesel_backfill.py/CSV-Protokoll,
#   eingeführt in 1.4.0) wieder entfernt: Die jährliche Dieselstatistik
#   wird jetzt direkt aus einem bestehenden Access-Bericht erzeugt und
#   per separatem Skript (siehe dieselstatistik.py) aufgeteilt und
#   versendet - Access bleibt alleinige Quelle der Wahrheit für diese
#   Statistik, keine parallele CSV-Erfassung mehr nötig.
# Version 1.4.2 vom 27.12.2026
# - BR-CO-26 behoben: ohne USt-IdNr./Handelsregisternummer (z.B.
#   Einzelunternehmer mit nur einer Steuernummer) fehlte eine für die
#   automatische Lieferantenerkennung nötige Verkäufer-Kennung. Die
#   Steuernummer (BT-32, schemeID "FC") erfüllt BR-CO-26 NICHT - jetzt
#   wird zusätzlich eine generische Verkäufer-Kennung (BT-29,
#   SellerTradeParty/ID) gesetzt (USt-IdNr. falls vorhanden, sonst
#   Steuernummer).
# Version 1.4.1 vom 20.12.2026
# - Korrektur: Auftragsposition_Dieselverbrauch ist ein Faktor (Liter je
#   Mengeneinheit), kein Absolutwert. diesel.py berechnet den tatsächlichen
#   Verbrauch jetzt als Menge * Faktor (vorher wurde faelschlich der
#   Faktor selbst als Literwert erfasst, i.d.R. deutlich zu niedrig).
# Version 1.4.0 vom 20.12.2026
# - Grundlage für die jährliche Dieselverbrauchs-Statistik je Kunde: bei
#   jeder erfolgreich verarbeiteten Rechnung werden Dieselverbrauchs-
#   Angaben aus den Positionen zusätzlich in eine CSV-Protokolldatei
#   (DIESEL_CSV_PATH) geschrieben. Siehe diesel.py (Extraktion/Protokoll)
#   und diesel_backfill.py (einmalige Nacherfassung bereits verarbeiteter
#   Rechnungen, z.B. bei einem erneuten Access-Export eines ganzen Jahres).
# Version 1.3.7 vom 02.08.2026
# - _silence_facturx_loggers() setzte bisher das Log-Level der facturx-
#   Logger auf WARNING, wodurch deren INFO-Meldungen (auch bei eigenem,
#   früh gebundenem Handler) komplett verloren gingen statt in die
#   Log-Datei zu wandern. Stattdessen werden jetzt die eigenen Handler
#   dieser Logger entfernt (der "Listener", der direkt auf den Bildschirm
#   schreibt) - Meldungen laufen danach ausschließlich über unsere eigene
#   Root-Logger-Konfiguration und landen weiterhin vollständig in
#   logdatei.log, erscheinen aber nie mehr direkt auf dem Bildschirm.
# Version 1.3.6 vom 02.08.2026
# - Die in 1.3.5 eingeführte Dateideskriptor-Umleitung (os.dup2) führte unter
#   Windows zu "[WinError 6] Das Handle ist ungültig" und blockierte die
#   Verarbeitung. Zurückgenommen und ersetzt durch: factur-x-Logger werden
#   vor jedem Aufruf direkt auf WARNING gesetzt (Quelle statt Ausgabestrom),
#   print()-Ausgaben weiterhin per contextlib.redirect_stdout/stderr
#   abgefangen (reine Python-Objektebene, kein OS-Eingriff mehr).
# Version 1.3.5 vom 02.08.2026
# - factur-x-Ausgaben erschienen trotz stdout/stderr-Redirect (Python-
#   Objektebene) weiterhin auf dem Bildschirm - vermutlich ein
#   logging.StreamHandler, der beim Import bereits eine feste Referenz auf
#   den echten stderr-Stream gebunden hatte. Umleitung jetzt auf
#   Betriebssystem-Dateideskriptor-Ebene (os.dup2), fängt ausnahmslos jede
#   Ausgabe ab, unabhängig vom Ausgabemechanismus. HINWEIS: Dieser Ansatz
#   wurde in 1.3.6 wieder zurückgenommen, siehe dort.
# Version 1.3.4 vom 02.08.2026
# - INFO-Ausgaben von factur-x wurden trotz Logging-Filter weiter auf dem
#   Bildschirm angezeigt, da factur-x offenbar per print() statt über das
#   logging-Modul ausgibt. stdout/stderr werden jetzt während des
#   generate_from_file()-Aufrufs abgefangen und nur in die Log-Datei
#   geschrieben - auch im Fehlerfall, damit die factur-x-Diagnose dort
#   nachvollziehbar bleibt.
# Version 1.3.3 vom 02.08.2026
# - Zugangsdaten, Firmendaten und Schalter (BCC, EMAIL_senden, ZUGFERD_AKTIV,
#   ...) in eigene config.py ausgelagert (siehe config.example.py); config.py
#   wird nicht mehr versioniert, damit keine Zugangs-/Firmendaten auf GitHub
#   landen
# Version 1.3.2 vom 02.08.2026
# - generate_from_file()-Aufruf versionsrobust (Introspektion statt fester
#   Parameternamen)
# - INFO-Meldungen der factur-x-Bibliothek nur noch in der Log-Datei, nicht
#   mehr auf dem Bildschirm
# - Schlägt die PDF/ZUGFeRD-Erzeugung fehl, werden PDF und XML nicht mehr
#   verschoben/gelöscht, sondern bleiben unverändert in SOURCE_DIR liegen
# - SEPA-Lastschrift (Rechnung_SEPAAbbuchung) wird nur noch als Freitext-
#   Hinweis abgebildet, kein strukturiertes Zahlungsmittel mehr (fehlende
#   Mandatsreferenz/Gläubiger-ID in Access führte zu ungültiger ZUGFeRD-XML)
# Version 1.3.0 vom 01.08.2026
# - ZUGFeRD/Factur-X statt einfacher PDFs: Aus dem PDF (Access) und dem
#   Datensatz (XML von Access) wird eine ZUGFeRD-PDF (Profil EN16931 /
#   "COMFORT") erzeugt, bevor die Rechnung gedruckt oder versendet wird.
# Version 1.2.2 vom 08.01.2026
# - server.sendmail entfernt um doppelten Versand zu unterbinden
# Version 1.2.1 vom 05.10.2025
# - Wartezeit zufällig und nicht mehr nach letzter E-Mail
# - Abbruch des E-Mail-Versands, bei SMTP-Fehler
# Version 1.2 vom 22.09.2025
# - EML_Datei_sichern als Konstante
# - Versendete PDFs wie Druck-PDFs in Ablage-Ordner nach Versand ablegen
# - Anrede Du/Sie/Firma korrigiert

import os
import time
import smtplib
import xml.etree.ElementTree as ET
import re
import inspect
import io
import contextlib
from datetime import datetime
from datetime import date
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from pypdf import PdfWriter
from pathlib import Path
from email.message import EmailMessage
import shutil
import logging
import mimetypes
import random

from facturx import generate_from_file

# Zugangsdaten, Firmendaten und Schalter stehen in config.py (siehe
# config.example.py als Vorlage) - diese Datei wird bewusst NICHT versioniert
# (.gitignore), damit keine Zugangsdaten/Firmendaten nach GitHub gelangen.
try:
    from config import *
except ImportError:
    raise SystemExit(
        "config.py nicht gefunden. Bitte config.example.py nach config.py "
        "kopieren und mit den eigenen Zugangs- und Firmendaten befuellen."
    )

RSM_NS = "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
RAM_NS = "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
QDT_NS = "urn:un:unece:uncefact:data:standard:QualifiedDataType:100"
UDT_NS = "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100"

ET.register_namespace('rsm', RSM_NS)
ET.register_namespace('ram', RAM_NS)
ET.register_namespace('qdt', QDT_NS)
ET.register_namespace('udt', UDT_NS)


def rsm(tag):
    return f'{{{RSM_NS}}}{tag}'


def ram(tag):
    return f'{{{RAM_NS}}}{tag}'


def udt(tag):
    return f'{{{UDT_NS}}}{tag}'


# Globale Zähler
iAccess = 0
iDruck = 0
iEMails = 0
iAnhang = 0


# ---------------------------------------------------------------------------
# Hilfsfunktionen für ZUGFeRD-Erzeugung
# ---------------------------------------------------------------------------

def parse_de_decimal(text):
    """Wandelt eine Access-Dezimalzahl ("39,38") in Decimal um."""
    if text is None or text.strip() == '':
        return Decimal('0')
    bereinigt = text.strip().replace('.', '').replace(',', '.')
    try:
        return Decimal(bereinigt)
    except InvalidOperation:
        raise ValueError(f"Ungültige Dezimalzahl in Access-Datensatz: '{text}'")


def parse_de_date(text):
    return datetime.strptime(text.strip(), '%d.%m.%Y').date()


def cii_date(d):
    return d.strftime('%Y%m%d')


def money(amount):
    return str(amount.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def dec_str(amount):
    normal = amount.quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP).normalize()
    text = format(normal, 'f')
    return text


def _find_text(element, path, default=''):
    node = element.find(path)
    if node is None or node.text is None:
        return default
    return node.text


def _add_date(parent_tag, d, qualifier=None):
    date_elem = ET.SubElement(parent_tag, udt('DateTimeString'))
    date_elem.set('format', '102')
    date_elem.text = cii_date(d)
    return date_elem


def build_zugferd_xml(root, rechnung_id):
    """Erzeugt die ZUGFeRD/Factur-X CII-XML (Profil EN16931) aus dem
    Access-Datensatz (bereits als ElementTree-Root von parse_xml() geladen).
    Gibt die XML als bytes zurück."""

    kopf = root.find('.//Kopf')
    if kopf is None:
        raise ValueError("Kein <Kopf>-Element im Access-Datensatz gefunden.")

    positionen = root.findall('.//Position')
    if not positionen:
        raise ValueError("Keine <Position>-Elemente im Access-Datensatz gefunden.")

    vorname = _find_text(kopf, 'Rechnung_Vorname')
    nachname = _find_text(kopf, 'Rechnung_Nachname')
    kaeufername = f"{vorname} {nachname}".strip() or "Kunde"

    adresse = _find_text(kopf, 'Rechnung_Adresse')
    plz = _find_text(kopf, 'Rechnung_Postleitzahl')
    ort = _find_text(kopf, 'Rechnung_Ort')
    kaeufer_ustid = _find_text(kopf, 'Rechnung_UStID')
    vvvo = _find_text(kopf, 'Rechnung_VVVO')

    rechnungsdatum = parse_de_date(_find_text(kopf, 'Rechnung_Rechnungsdatum',
                                               datetime.today().strftime('%d.%m.%Y')))
    faelligkeit_text = _find_text(kopf, 'Rechnung_Faelligkeit')
    faelligkeit = parse_de_date(faelligkeit_text) if faelligkeit_text else None

    bruttosumme_kopf = parse_de_decimal(_find_text(kopf, 'Rechnung_Bruttosumme', '0'))
    sepa_abbuchung = _find_text(kopf, 'Rechnung_SEPAAbbuchung', '0') == '-1'

    # --- Positionen auswerten -------------------------------------------------
    zeilen = []
    lieferdaten = set()
    for i, pos in enumerate(positionen, start=1):
        menge = parse_de_decimal(_find_text(pos, 'Auftragsposition_Menge', '0'))
        einheit_roh = _find_text(pos, 'Auftragsposition_Mengeneinheit').strip().lower()
        einheit_code = UNIT_CODE_MAP.get(einheit_roh)
        if einheit_code is None:
            logging.warning(f"...unbekannte Mengeneinheit '{einheit_roh}', verwende Fallback "
                             f"'{UNIT_CODE_DEFAULT}' (bitte UNIT_CODE_MAP ergänzen).")
            einheit_code = UNIT_CODE_DEFAULT

        netto_je_me = parse_de_decimal(_find_text(pos, 'Auftragsposition_NettopreisJeME', '0'))
        ustsatz = parse_de_decimal(_find_text(pos, 'Auftragsposition_UStSatz', '0')) * 100
        bezeichnung = _find_text(pos, 'Auftragsposition_Bezeichnung', 'Position').strip()
        usttyp = _find_text(pos, 'Auftragsposition_UStTyp').strip()
        lieferschein = _find_text(pos, 'Auftrag_LieferscheinNr')
        lieferdatum_text = _find_text(pos, 'Auftrag_Lieferdatum')
        if lieferdatum_text:
            lieferdaten.add(lieferdatum_text)

        if ustsatz > 0:
            kategorie = 'S'
        else:
            kategorie = USTTYP_ZERO_RATE_CATEGORY_MAP.get(usttyp, USTTYP_ZERO_RATE_DEFAULT)

        zeilennetto = (menge * netto_je_me).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

        zeilen.append({
            'lineid': str(i),
            'bezeichnung': bezeichnung,
            'menge': menge,
            'einheit_code': einheit_code,
            'netto_je_me': netto_je_me,
            'zeilennetto': zeilennetto,
            'ustsatz': ustsatz,
            'kategorie': kategorie,
            'lieferschein': lieferschein,
        })

    if len(lieferdaten) > 1:
        logging.warning(f"...Positionen mit unterschiedlichen Lieferdaten ({lieferdaten}); "
                         f"für ZUGFeRD wird nur ein Lieferdatum je Rechnung unterstützt.")
    lieferdatum = None
    erste_lieferdatum_text = _find_text(positionen[0], 'Auftrag_Lieferdatum')
    if erste_lieferdatum_text:
        lieferdatum = parse_de_date(erste_lieferdatum_text)

    zeilennetto_summe = sum((z['zeilennetto'] for z in zeilen), Decimal('0.00'))

    # Steuer nach (Kategorie, Satz) gruppieren
    steuergruppen = {}
    for z in zeilen:
        key = (z['kategorie'], z['ustsatz'])
        steuergruppen.setdefault(key, Decimal('0.00'))
        steuergruppen[key] += z['zeilennetto']

    steuer_summe = Decimal('0.00')
    steuerzeilen = []
    for (kategorie, satz), basis in steuergruppen.items():
        betrag = (basis * satz / Decimal('100')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
        steuer_summe += betrag
        steuerzeilen.append({'kategorie': kategorie, 'satz': satz, 'basis': basis, 'betrag': betrag})

    gesamtbrutto = zeilennetto_summe + steuer_summe
    if abs(gesamtbrutto - bruttosumme_kopf) > Decimal('0.02'):
        logging.warning(f"...berechnete Bruttosumme ({money(gesamtbrutto)}) weicht von "
                         f"Rechnung_Bruttosumme ({money(bruttosumme_kopf)}) ab - bitte prüfen.")

    # --- XML aufbauen -----------------------------------------------------
    invoice = ET.Element(rsm('CrossIndustryInvoice'))

    ctx = ET.SubElement(invoice, rsm('ExchangedDocumentContext'))
    guideline = ET.SubElement(ctx, ram('GuidelineSpecifiedDocumentContextParameter'))
    ET.SubElement(guideline, ram('ID')).text = ZUGFERD_PROFILE

    doc = ET.SubElement(invoice, rsm('ExchangedDocument'))
    ET.SubElement(doc, ram('ID')).text = rechnung_id
    ET.SubElement(doc, ram('TypeCode')).text = '380'
    issue = ET.SubElement(doc, ram('IssueDateTime'))
    _add_date(issue, rechnungsdatum)
    if vvvo:
        note = ET.SubElement(doc, ram('IncludedNote'))
        ET.SubElement(note, ram('Content')).text = f"Ihre VVVO-Nummer: {vvvo}"
    if sepa_abbuchung:
        # Kein strukturiertes SEPA-Lastschrift-Zahlungsmittel (TypeCode 59):
        # EN16931 verlangt dafür zwingend eine Mandatsreferenz (BT-89) und
        # eine Gläubiger-ID (BT-90), die im Access-Datensatz nicht vorhanden
        # sind. Nur als Freitext-Hinweis, um die Rechnung nicht ungültig zu
        # machen. TODO: bei Bedarf mit SELLER_SEPA_CREDITOR_ID und einer
        # echten Mandatsreferenz zu einem strukturierten Feld ausbauen.
        note = ET.SubElement(doc, ram('IncludedNote'))
        ET.SubElement(note, ram('Content')).text = ("Diese Rechnung wird per SEPA-Lastschrift "
                                                      "von Ihrem Konto eingezogen.")

    transaction = ET.SubElement(invoice, rsm('SupplyChainTradeTransaction'))

    for z in zeilen:
        line = ET.SubElement(transaction, ram('IncludedSupplyChainTradeLineItem'))
        line_doc = ET.SubElement(line, ram('AssociatedDocumentLineDocument'))
        ET.SubElement(line_doc, ram('LineID')).text = z['lineid']

        product = ET.SubElement(line, ram('SpecifiedTradeProduct'))
        ET.SubElement(product, ram('Name')).text = z['bezeichnung']

        agreement = ET.SubElement(line, ram('SpecifiedLineTradeAgreement'))
        net_price = ET.SubElement(agreement, ram('NetPriceProductTradePrice'))
        ET.SubElement(net_price, ram('ChargeAmount')).text = dec_str(z['netto_je_me'])

        delivery = ET.SubElement(line, ram('SpecifiedLineTradeDelivery'))
        qty = ET.SubElement(delivery, ram('BilledQuantity'))
        qty.set('unitCode', z['einheit_code'])
        qty.text = dec_str(z['menge'])

        settlement = ET.SubElement(line, ram('SpecifiedLineTradeSettlement'))
        tax = ET.SubElement(settlement, ram('ApplicableTradeTax'))
        ET.SubElement(tax, ram('TypeCode')).text = 'VAT'
        ET.SubElement(tax, ram('CategoryCode')).text = z['kategorie']
        ET.SubElement(tax, ram('RateApplicablePercent')).text = dec_str(z['ustsatz'])
        summation = ET.SubElement(settlement, ram('SpecifiedTradeSettlementLineMonetarySummation'))
        ET.SubElement(summation, ram('LineTotalAmount')).text = money(z['zeilennetto'])

    agreement = ET.SubElement(transaction, ram('ApplicableHeaderTradeAgreement'))
    seller = ET.SubElement(agreement, ram('SellerTradeParty'))
    # BR-CO-26: Für die automatische Lieferantenerkennung muss eine
    # Verkäufer-Kennung (BT-29), eine Handelsregisternummer (BT-30) oder
    # eine USt-IdNr. (BT-31) vorhanden sein. Die Steuernummer (BT-32,
    # SpecifiedTaxRegistration schemeID "FC" weiter unten) zählt dafür
    # NICHT - ohne USt-IdNr./Handelsregisternummer (z.B. Einzelunternehmer)
    # wird hier zusätzlich eine generische Verkäufer-Kennung (BT-29)
    # gesetzt, damit die Regel in jedem Fall erfüllt ist.
    seller_kennung = SELLER_VAT_ID or SELLER_TAX_NUMBER
    if seller_kennung:
        ET.SubElement(seller, ram('ID')).text = seller_kennung
    else:
        logging.warning("...weder SELLER_VAT_ID noch SELLER_TAX_NUMBER gesetzt - "
                         "ZUGFeRD-Regel BR-CO-26 wird vermutlich verletzt.")
    ET.SubElement(seller, ram('Name')).text = SELLER_NAME
    seller_addr = ET.SubElement(seller, ram('PostalTradeAddress'))
    ET.SubElement(seller_addr, ram('PostcodeCode')).text = SELLER_POSTCODE
    ET.SubElement(seller_addr, ram('LineOne')).text = SELLER_STREET
    ET.SubElement(seller_addr, ram('CityName')).text = SELLER_CITY
    ET.SubElement(seller_addr, ram('CountryID')).text = SELLER_COUNTRY
    if SELLER_VAT_ID:
        tax_reg = ET.SubElement(seller, ram('SpecifiedTaxRegistration'))
        tax_id = ET.SubElement(tax_reg, ram('ID'))
        tax_id.set('schemeID', 'VA')
        tax_id.text = SELLER_VAT_ID
    if SELLER_TAX_NUMBER:
        tax_reg = ET.SubElement(seller, ram('SpecifiedTaxRegistration'))
        tax_id = ET.SubElement(tax_reg, ram('ID'))
        tax_id.set('schemeID', 'FC')
        tax_id.text = SELLER_TAX_NUMBER

    buyer = ET.SubElement(agreement, ram('BuyerTradeParty'))
    ET.SubElement(buyer, ram('Name')).text = kaeufername
    buyer_addr = ET.SubElement(buyer, ram('PostalTradeAddress'))
    if plz:
        ET.SubElement(buyer_addr, ram('PostcodeCode')).text = plz
    if adresse:
        ET.SubElement(buyer_addr, ram('LineOne')).text = adresse
    if ort:
        ET.SubElement(buyer_addr, ram('CityName')).text = ort
    ET.SubElement(buyer_addr, ram('CountryID')).text = DEFAULT_COUNTRY
    if kaeufer_ustid:
        tax_reg = ET.SubElement(buyer, ram('SpecifiedTaxRegistration'))
        tax_id = ET.SubElement(tax_reg, ram('ID'))
        tax_id.set('schemeID', 'VA')
        tax_id.text = kaeufer_ustid

    if lieferdatum:
        delivery_header = ET.SubElement(transaction, ram('ApplicableHeaderTradeDelivery'))
        event = ET.SubElement(delivery_header, ram('ActualDeliverySupplyChainEvent'))
        occurrence = ET.SubElement(event, ram('OccurrenceDateTime'))
        _add_date(occurrence, lieferdatum)
    else:
        ET.SubElement(transaction, ram('ApplicableHeaderTradeDelivery'))

    settlement_header = ET.SubElement(transaction, ram('ApplicableHeaderTradeSettlement'))
    ET.SubElement(settlement_header, ram('InvoiceCurrencyCode')).text = CURRENCY_CODE

    if not sepa_abbuchung and SELLER_IBAN:
        means = ET.SubElement(settlement_header, ram('SpecifiedTradeSettlementPaymentMeans'))
        ET.SubElement(means, ram('TypeCode')).text = '58'  # SEPA-Überweisung
        creditor_account = ET.SubElement(means, ram('PayeePartyCreditorFinancialAccount'))
        ET.SubElement(creditor_account, ram('IBANID')).text = SELLER_IBAN
        if SELLER_BIC:
            creditor_institution = ET.SubElement(means, ram('PayeeSpecifiedCreditorFinancialInstitution'))
            ET.SubElement(creditor_institution, ram('BICID')).text = SELLER_BIC

    for sz in steuerzeilen:
        tax = ET.SubElement(settlement_header, ram('ApplicableTradeTax'))
        ET.SubElement(tax, ram('CalculatedAmount')).text = money(sz['betrag'])
        ET.SubElement(tax, ram('TypeCode')).text = 'VAT'
        ET.SubElement(tax, ram('BasisAmount')).text = money(sz['basis'])
        ET.SubElement(tax, ram('CategoryCode')).text = sz['kategorie']
        ET.SubElement(tax, ram('RateApplicablePercent')).text = dec_str(sz['satz'])

    if faelligkeit:
        terms = ET.SubElement(settlement_header, ram('SpecifiedTradePaymentTerms'))
        due = ET.SubElement(terms, ram('DueDateDateTime'))
        _add_date(due, faelligkeit)

    summation = ET.SubElement(settlement_header, ram('SpecifiedTradeSettlementHeaderMonetarySummation'))
    ET.SubElement(summation, ram('LineTotalAmount')).text = money(zeilennetto_summe)
    ET.SubElement(summation, ram('TaxBasisTotalAmount')).text = money(zeilennetto_summe)
    tax_total = ET.SubElement(summation, ram('TaxTotalAmount'))
    tax_total.set('currencyID', CURRENCY_CODE)
    tax_total.text = money(steuer_summe)
    ET.SubElement(summation, ram('GrandTotalAmount')).text = money(gesamtbrutto)
    ET.SubElement(summation, ram('DuePayableAmount')).text = money(gesamtbrutto)

    return b'<?xml version="1.0" encoding="UTF-8"?>' + ET.tostring(invoice, encoding='utf-8')


def _silence_facturx_loggers():
    """Entfernt alle eigenen Handler von Loggern mit Namenspräfix 'facturx'
    (z.B. einen StreamHandler, der schon beim Import eine feste Referenz auf
    den echten stdout/stderr-Stream gebunden hat - dagegen hilft ein reiner
    Handler-Filter oder contextlib.redirect_stdout allein nicht). Die
    Meldungen laufen danach ausschließlich über unsere eigene
    Root-Logger-Konfiguration (Datei-Handler + gefilterter Konsolen-Handler)
    - landen also weiterhin vollständig in der Log-Datei, aber nie mehr über
    einen eigenen "Listener" von factur-x direkt auf dem Bildschirm. Das
    Level wird bewusst nicht eingeschränkt (NOTSET), damit keine Meldungen
    verloren gehen. Wird vor jedem generate_from_file()-Aufruf erneut
    ausgeführt, da factur-x manche Logger erst beim ersten Gebrauch anlegt."""
    for name, logger in list(logging.root.manager.loggerDict.items()):
        if isinstance(logger, logging.Logger) and name.startswith('facturx'):
            for handler in list(logger.handlers):
                logger.removeHandler(handler)
            logger.propagate = True
            logger.setLevel(logging.NOTSET)


@contextlib.contextmanager
def _suppress_stdout_stderr_to_log(logger_name='facturx'):
    """Fängt print()-Ausgaben während des with-Blocks ab und schreibt sie
    ausschließlich in die Log-Datei, nie auf den Bildschirm. Bewusst nur auf
    Python-Objektebene (contextlib.redirect_stdout/stderr) und NICHT auf
    Betriebssystem-Dateideskriptor-Ebene (os.dup2) - Letzteres hatte unter
    Windows zu einem Hängenbleiben des Skripts geführt. Für über das
    logging-Modul erzeugte Meldungen sorgt stattdessen
    _silence_facturx_loggers() an der Quelle."""
    captured = io.StringIO()
    try:
        with contextlib.redirect_stdout(captured), contextlib.redirect_stderr(captured):
            yield
    finally:
        text = captured.getvalue()
        if text:
            logging.getLogger(logger_name).debug(text)


def _call_generate_from_file(pdf_path, xml_bytes, output_path):
    """Ruft facturx.generate_from_file() auf, ohne die exakten
    Parameternamen der installierten factur-x-Version vorauszusetzen (diese
    haben sich zwischen Versionen bereits geändert, z.B. pdf_file/pdf_invoice
    und outfile/output_pdf_file). Ermittelt die tatsächlich vorhandenen
    Parameter per Introspektion und ruft die Funktion entsprechend auf.

    factur-x gibt ausführliche Meldungen teils über eigene Logger, teils per
    print() aus - Logger werden vor dem Aufruf stummgeschaltet
    (_silence_facturx_loggers), print()-Ausgaben werden abgefangen
    (_suppress_stdout_stderr_to_log). Beides landet ausschließlich in der
    Log-Datei, nie auf dem Bildschirm; im Fehlerfall bleibt die
    factur-x-Diagnose dort trotzdem nachvollziehbar."""

    sig = inspect.signature(generate_from_file)
    param_names = list(sig.parameters.keys())

    kwargs = {}
    for name in ('check_xsd', 'check_xsd_xml', 'xsd_check'):
        if name in param_names:
            kwargs[name] = ZUGFERD_XSD_PRUEFEN
            break

    output_param = None
    for name in ('output_pdf_file', 'outfile', 'output_file', 'out_pdf_file', 'path_output'):
        if name in param_names:
            output_param = name
            break
    if output_param:
        kwargs[output_param] = output_path

    _silence_facturx_loggers()
    with _suppress_stdout_stderr_to_log():
        result = generate_from_file(pdf_path, xml_bytes, **kwargs)

    if output_param:
        if not os.path.exists(output_path):
            raise RuntimeError(
                f"generate_from_file() hat trotz Parameter '{output_param}' keine "
                f"Ausgabedatei {output_path} erzeugt."
            )
        return

    # Manche Versionen schreiben nicht direkt in eine Datei, sondern geben
    # die fertige PDF als bytes zurück.
    if isinstance(result, (bytes, bytearray)):
        with open(output_path, 'wb') as f:
            f.write(result)
        return

    raise RuntimeError(
        "Unbekannte Signatur von facturx.generate_from_file() - weder ein "
        f"Ausgabedatei-Parameter noch ein bytes-Rueckgabewert gefunden "
        f"(vorhandene Parameter: {param_names}). Bitte facturx-Version pruefen."
    )


def embed_zugferd(pdf_path, root, rechnung_id):
    """Erzeugt aus dem vorhandenen Access-PDF und dem Datensatz eine
    ZUGFeRD-PDF (PDF/A-3 mit eingebetteter CII-XML) und ersetzt die Datei an
    Ort und Stelle. Bei Fehlern bleibt die ursprüngliche PDF unverändert
    (Rechnung wird dann als normales PDF weiterverarbeitet)."""

    try:
        xml_bytes = build_zugferd_xml(root, rechnung_id)
    except Exception as e:
        logging.error(f"...Fehler beim Erzeugen der ZUGFeRD-XML fuer Rechnung {rechnung_id}: {e}")
        return False

    tmp_path = pdf_path + '.zugferd.tmp'
    try:
        _call_generate_from_file(pdf_path, xml_bytes, tmp_path)
        os.replace(tmp_path, pdf_path)
        logging.info(f"...ZUGFeRD-XML in {os.path.basename(pdf_path)} eingebettet.")
        return True
    except Exception as e:
        logging.error(f"...Fehler beim Einbetten der ZUGFeRD-XML in {pdf_path}: {e}")
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        return False


# Funktion zum Senden der E-Mail
def send_email(to_address, subject, body, plain, attachments, kundennummer):
    global iAnhang, iEMails

    iAnhangAktuell = 0

    try:
        msg = EmailMessage()
        msg['From'] = GMX_EMAIL
        msg['To'] = to_address
        msg['Subject'] = subject

        # Inhalte
        msg.set_content(plain)
        msg.add_alternative(body, subtype='html')

        # Anhänge
        for file in attachments:
            teile = file.split('Rechnung_', 1)
            if len(teile) > 1:
                nameAnhang = 'Rechnung_' + teile[1]
            else:
                logging.error(f"Achtung: Datei {file} hat ungültigen Namen!")
                continue

            filepath = os.path.join(EMAIL_DIR, file)
            if not os.path.exists(filepath):
                logging.error(f"Achtung: Datei {filepath} nicht gefunden.")
                continue

            mime_type, _ = mimetypes.guess_type(filepath)
            mime_type = mime_type or 'application/octet-stream'
            maintype, subtype = mime_type.split('/', 1)

            with open(filepath, 'rb') as f:
                msg.add_attachment(
                    f.read(),
                    maintype=maintype,
                    subtype=subtype,
                    filename=nameAnhang
                )

            logging.info(f'......{nameAnhang} hinzugefügt.')
            iAnhangAktuell += 1

        # Empfänger (BCC ohne Header)
        recipients = [to_address]
        if BCC:
            recipients.append(GMX_EMAIL)

        if EMAIL_senden:
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
                server.starttls()
                server.login(GMX_EMAIL, GMX_PASSWORD)
                server.send_message(msg, to_addrs=recipients)

            iEMails += 1
            iAnhang += iAnhangAktuell
            logging.info(f'...an {to_address} erfolgreich gesendet.')

        # .eml Sicherung
        if EML_Datei_sichern:
            dateiname = date.today().strftime('%y%m%d') + '_' + kundennummer + '.eml'
            dateiname = get_unique_filename(os.path.join(ABLAGE_DIR, dateiname))
            with open(dateiname, 'wb') as f:
                f.write(msg.as_bytes())
            logging.debug(f'...Kopie unter {dateiname} abgelegt.')

        return True

    except Exception as e:
        logging.error(f'Fehler beim Senden der E-Mail an {to_address}: {e}')
        return False



# Funktion zum Parsen der XML-Datei
def parse_xml(xml_file):
    global iAccess

    try:
        xml_file_path = os.path.join(SOURCE_DIR, xml_file)
        tree = ET.parse(xml_file_path)
        root = tree.getroot()

        # Überprüfen, ob das <Rechnungs>-Element vorhanden ist
        rechnungnr_element = root.find('.//Kopf/Rechnung_ID')
        if rechnungnr_element is not None:
            pdf_file = "Rechnung_" + rechnungnr_element.text + ".pdf"
            pdf_file_path = os.path.join(SOURCE_DIR, pdf_file)
            if not os.path.exists(pdf_file_path):
                logging.error(f"PDF Datei {pdf_file_path} nicht gefunden.")
                return None
        else:
            logging.error("Rechnungselement nicht gefunden.")
            return None

        # ZUGFeRD-XML aus dem Datensatz erzeugen und in das Access-PDF
        # einbetten, bevor die Datei zum Drucken oder Versenden verschoben
        # wird. Schlägt das Einbetten fehl, wird mit dem normalen PDF
        # weitergemacht (kein Abbruch der gesamten Verarbeitung).
        if ZUGFERD_AKTIV:
            logging.debug(f"...erzeuge ZUGFeRD-PDF fuer Rechnung {rechnungnr_element.text}.")
            if not embed_zugferd(pdf_file_path, root, rechnungnr_element.text):
                # Grundprinzip: Schlägt die PDF/ZUGFeRD-Erzeugung fehl, bleiben
                # PDF und XML unverändert in SOURCE_DIR liegen (nicht verschieben,
                # nicht löschen, nicht als verarbeitet zählen). So geht kein Beleg
                # verloren und der Lauf kann nach einer Korrektur wiederholt werden.
                logging.error(f"...Rechnung {rechnungnr_element.text} wird NICHT "
                               f"weiterverarbeitet, Quelldateien bleiben in {SOURCE_DIR} liegen.")
                return None

        kundennummer = root.find('.//Kopf/Rechnung_Kunde_ID')
        if kundennummer is None:
            kundennummer = ''
        else:
            kundennummer = kundennummer.text

        geschlecht = root.find('.//Kopf/Kunde_Geschlecht')
        if geschlecht is None:
            geschlecht = 'Firma'
        else:
            geschlecht = geschlecht.text

        vorname = root.find('.//Kopf/Rechnung_Vorname')
        if vorname is None:
            vorname = ''
        else:
            vorname = vorname.text

        nachname = root.find('.//Kopf/Rechnung_Nachname')
        if nachname is None:
            nachname = ''
        else:
            nachname = nachname.text

        datum = root.find('.//Kopf/Rechnung_Rechnungsdatum')
        if datum is None:
            datum = datetime.today().strftime("%d.%m.%Y")
        else:
            datum = datum.text
        jahr = datum[-4:]

        anrededu = root.find('.//Kopf/Kunde_AnredeDu')
        if anrededu is None:
            anrededu = False
        # Ja == -1; Nein == 0
        elif anrededu.text == '-1':
            anrededu = True
        else:
            anrededu = False

        # Bei Firma immer Sehr geehrte Damen und Herren
        if geschlecht == 'Firma':
            quelle = EMAIL_FIRMA
            quelle_html = EMAIL_FIRMA_HTML
            anrede = 'Sehr geehrte Damen und Herren'
        # Bei Anrede Du
        elif anrededu == True:
            quelle = EMAIL_DU
            quelle_html = EMAIL_DU_HTML
            anrede = 'Liebe' + ( 'r ' if geschlecht == 'Mann' else ' ' ) + vorname
        # Ansonsten Anrede Sie
        else:
            quelle = EMAIL_SIE
            quelle_html = EMAIL_SIE_HTML
            anrede = 'Sehr geehrte' + ( 'r Herr ' if geschlecht == 'Mann' else ' Frau ' ) + nachname

        # Überprüfen, ob das <E-Mail>-Element vorhanden ist
        email_element = root.find('.//Versand/E-Mail')

        if email_element is not None:
            logging.debug("Das Element <E-Mail> wurde gefunden.")

            # PDF verschieben
            move_file_with_unique_name(pdf_file_path, EMAIL_DIR, kundennummer + '_' + jahr + '_')

            # Auf E-Mail-Datei prüfen - XML nur bei erster Rechnung zu diesem Kunden anlegen
            zieldatei = EMAIL_DIR + "\\" + kundennummer + ".xml"

            if not os.path.exists(zieldatei):
                # Ersetzungsfelder festlegen
                values = {
                    'vorname' : vorname,
                    'anrede' : anrede
                }

                # HTML-Datei einlesen
                with open(quelle_html, 'r', encoding='utf-8') as file:
                    htmlcontent = file.read()
                # Plain Text einlesen
                with open(quelle, 'r', encoding='utf-8') as file:
                    textcontent = file.read()

                # Platzhalter ersetzen
                for key, value in values.items():
                    htmlcontent = htmlcontent.replace(f'{{{key}}}', value)
                    textcontent = textcontent.replace(f'{{{key}}}', value)

                root = ET.Element('document')
                empfaenger = ET.SubElement(root, 'empfaenger')
                empfaenger.text = email_element.text
                #subject = ET.SubElement(root, 'subject')
                #subject.text = "Rechnung"
                body = ET.SubElement(root, 'body')
                body.text = htmlcontent
                plain = ET.SubElement(root, 'plain')
                plain.text = textcontent
                tree = ET.ElementTree(root)
                tree.write(zieldatei, encoding='utf-8', xml_declaration=True)

            # Quell-XML muss in jedem Fall gelöscht werden
            os.remove(xml_file_path)


        else:
            # Das <E-Mail>-Element wurde nicht gefunden - Datei nur zum Drucken verschieben
            logging.debug("Das Element <E-Mail> wurde nicht gefunden. Datei Drucken.")
            move_file_with_unique_name(pdf_file_path, DRUCK_DIR, kundennummer + '_' + jahr + '_')
            os.remove(xml_file_path)
            logging.debug(f"XML-Datei {xml_file_path} gelöscht.")

        iAccess += 1


    except Exception as e:
        logging.error(f"Fehler beim Verarbeiten der Datei {xml_file}: {e}")


def move_file_with_unique_name(src, dst_dir, dst_prefix=None, kopie=None):
    os.makedirs(dst_dir, exist_ok=True)

    # Extrahiere den Quell-Dateinamen
    original_name = os.path.basename(src)
    base_name, extension = os.path.splitext(original_name)

    # Falls ein Präfix angegeben ist, füge es hinzu
    if dst_prefix:
        base_name = f"{dst_prefix}{base_name}"

    dst = os.path.join(dst_dir, f"{base_name}{extension}")

    # Prüfen, ob die Zieldatei existiert, und ggf. einen neuen Namen generieren
    counter = 1
    while os.path.exists(dst):
        dst = os.path.join(dst_dir, f"{base_name}_{counter}{extension}")
        counter += 1

    # Verschiebe die Datei
    if kopie:
        shutil.copy2(src, dst)
        logging.debug(f"Datei {src} wurde kopiert nach: {dst}.")
    else:
        shutil.move(src, dst)
        logging.debug(f"Datei {src} wurde verschoben nach: {dst}.")


def send_email_aus_xml(xml_file):
    # E-Mail senden
    try:
       xml_file_path = os.path.join(EMAIL_DIR, xml_file)
       kundennummer = re.sub(r'\.[^.]+$', '', xml_file)
       tree = ET.parse(xml_file_path)
       root = tree.getroot()
       # Überprüfen, ob das <Rechnungs>-Element vorhanden ist
       empfaenger = root.find('.//empfaenger')
       if empfaenger is not None:
           empfaenger = empfaenger.text
       else:
           logging.error("Empfaenger nicht gefunden.")
           return None

       #subject = root.find('.//subject')
       #if subject is not None:
       #    subject = subject.text
       #else:
       #    logging.error("Subject nicht gefunden.")
       #    return None

       body = root.find('.//body')
       if body is not None:
           body = body.text
       else:
           logging.error("Body nicht gefunden.")
           return None

       plain = root.find('.//plain')
       if plain is not None:
           plain = plain.text
       else:
           logging.error("Plain nicht gefunden.")
           return None

       # Rechnungs-PDFs des gleichen Kunden holen
       dateinamen_liste = []
       pdf_files = [f for f in os.listdir(EMAIL_DIR) if f.endswith('.pdf') and f.startswith(kundennummer)]
       for pdf_file in pdf_files:
           dateiname = os.path.basename(pdf_file)
           tmpstrRe = re.search(r'Rechnung_(\d+)', dateiname).group(1)
           dateinamen_liste.append(tmpstrRe)

       aufzaehlung = liste_zu_aufzaehlung(dateinamen_liste, "Rechnung ", "Rechnungen ")
       if len(pdf_files) == 1:
           subject = aufzaehlung
       else:
           subject = "Rechnungen"


       values = {
           'Rechnungen' : aufzaehlung
       }

       # Platzhalter ersetzen
       for key, value in values.items():
           body = body.replace(f'{{{key}}}', value)
           plain = plain.replace(f'{{{key}}}', value)

       # E-Mail versenden und bei Erfolg Quelldateien löschen
       if send_email(empfaenger, subject, body, plain, pdf_files, kundennummer):

           # Versendete Dateien archivieren
           for pdf in pdf_files:
               pdf = os.path.join(EMAIL_DIR, pdf)
               logging.debug(f"verschiebe ins Archiv: {pdf}")
               teile = os.path.basename(pdf).split('_')
               jahr = teile[1]
               try:
                   move_file_with_unique_name(pdf, ABLAGE_DIR + '\\' + jahr)
               except Exception as e:
                   logging.error(f'Fehler beim Verschieben der Datei {pdf}: {e}')


           # Versendete Dateien löschen
           #for file in pdf_files:
           #    file = os.path.join(EMAIL_DIR, file)
           #    if os.path.exists(file):
           #         try:
           #             os.remove(file)
           #         except Exception as e:
           #             logging.error(f'Fehler beim Löschen der Datei {file}: {e}')
           try:
                os.remove(xml_file_path)
           except Exception as e:
                logging.error(f'Fehler beim Löschen der Datei {xml_file_path}: {e}')
           return True
       else:
           return False

    except Exception as e:
         logging.error(f"Fehler beim Verarbeiten der Datei {xml_file}: {e}")


def liste_zu_aufzaehlung(liste, vorwort_einzel, vorwert_mehrere):
    if not liste:
        return ''
    elif len(liste) == 1:
        return vorwort_einzel + liste[0]
    elif len(liste) == 2:
        return vorwert_mehrere + f'{liste[0]} und {liste[1]}'
    else:
        return vorwert_mehrere + ', '.join(liste[:-1]) + f' und {liste[-1]}'


def get_unique_filename(filepath):
    """
    Gibt einen Dateinamen zurück, der noch nicht existiert.
    Falls der Dateiname existiert, wird ein Suffix _1, _2, etc. angehängt.
    """
    base, ext = os.path.splitext(filepath)
    counter = 1
    new_filepath = filepath

    while os.path.exists(new_filepath):
        new_filepath = f"{base}_{counter}{ext}"
        counter += 1

    return new_filepath


# Hauptfunktion für den Job
def main():
    global iDruck

    # Log-Konfiguration
    logging.basicConfig(
        filename = 'logdatei.log',
        #filename = os.path.join(DEST_DIR, 'logdatei.log'),  # Log-Datei, in die geschrieben wird
        level=logging.DEBUG,  # Minimaler Log-Level (alles ab DEBUG wird geloggt)
        format='%(asctime)s - %(levelname)s - %(message)s',  # Format des Log-Eintrags
    )
    console = logging.StreamHandler()
    console.setLevel(logging.INFO)
    # set a format which is simpler for console use
    formatter = logging.Formatter('%(name)-12s: %(levelname)-8s %(message)s')
    # tell the handler to use this format
    console.setFormatter(formatter)
    # INFO-Meldungen der factur-x-Bibliothek (Loggerpräfix "facturx") sind
    # sehr ausführlich - die sollen weiterhin vollständig in der Log-Datei
    # landen (Filter wirkt nur auf den Konsolen-Handler), aber nicht auf dem
    # Bildschirm erscheinen. Warnungen/Fehler von factur-x bleiben sichtbar.
    console.addFilter(lambda record: not (record.name.startswith('facturx')
                                           and record.levelno <= logging.INFO))
    # add the handler to the root logger
    logging.getLogger().addHandler(console)
    logging.info("Starte Verarbeitung.")
    logging.debug(f"Version {VERSION}")

    # Überprüfen, ob die Verzeichnisse existieren
    if not os.path.isdir(SOURCE_DIR):
        logging.critical(f"Das Quellverzeichnis '{SOURCE_DIR}' existiert nicht.")
        return None
    if not os.path.isdir(DRUCK_DIR):
        logging.critical(f"Das Druckverzeichnis '{DRUCK_DIR}' existiert nicht.")
        return None
    if not os.path.isdir(EMAIL_DIR):
        logging.critical(f"Das E-Mail-Verzeichnis '{EMAIL_DIR}' existiert nicht.")
        return None
    if not os.path.isdir(ABLAGE_DIR):
        logging.critical(f"Das Ablageverzeichnis '{ABLAGE_DIR}' existiert nicht.")
        return None


    # Liste der XML-Dateien im Quellverzeichnis
    xml_files = [f for f in os.listdir(SOURCE_DIR) if f.endswith('.xml')]

    # ZUGFeRD erzeugen und PDFs nach Druck oder E-Mail verschieben
    if xml_files:
        logging.info(f"Es sind {len(xml_files)} Dateien aus Access zu verarbeiten.")
        for xml_file in xml_files:
            logging.info(f"...pruefe {xml_file}.")
            parse_xml(xml_file)

    else:
        logging.info("Keine XML-Dateien aus Access, also nichts zu konvertieren.")


    # Zu druckende Rechnungen mergen
    # Hinweis: Beim Zusammenführen mehrerer ZUGFeRD-PDFs zu einer
    # Sammeldruck-Datei bleibt die eingebettete ZUGFeRD-XML jeder einzelnen
    # Rechnung ggf. nicht erhalten - das ist für den reinen Papierausdruck
    # unschädlich, da die maßgeblichen ZUGFeRD-Einzel-PDFs bereits vorher
    # ins Ablage-Archiv verschoben werden.
    pdf_files = sorted([file for file in Path(DRUCK_DIR).iterdir() if file.is_file() and not file.name.startswith('Sammeldruck') and file.suffix == '.pdf'])

    if pdf_files:
        logging.info(f"Es sind {len(pdf_files)} Rechnungen zu drucken.")
        # Merger-Objekt erstellen
        merger = PdfWriter()

        # Alle PDFs anhängen
        for pdf in pdf_files:
            logging.info(f"...füge hinzu: {pdf}")
            merger.append(str(pdf))
            iDruck += 1

        # Zusammengeführte Datei speichern
        output_path = os.path.join(DRUCK_DIR, 'Sammeldruck.pdf')
        ausgabedatei = get_unique_filename(output_path)
        merger.write(ausgabedatei)
        merger.close()

        # Alle PDFs verschieben
        for pdf in pdf_files:
            logging.debug(f"verschiebe ins Archiv: {pdf}")
            teile = os.path.basename(pdf).split('_')
            jahr = teile[1]
            move_file_with_unique_name(pdf, ABLAGE_DIR + '\\' + jahr)

        logging.info(f"Sammeldruckdatei {ausgabedatei} erzeugt.")

    else:
        logging.info("Keine Rechnungen zu drucken.")


    # Liste der XML-Dateien im E-Mail-Verzeichnis
    xml_files = [f for f in os.listdir(EMAIL_DIR) if f.endswith('.xml')]

    # E-Mails erzeugen
    if xml_files:
        logging.info(f"Es sind {len(xml_files)} E-Mails zu versenden.")
        durchlauf = 0
        for xml_file in xml_files:
            if durchlauf > 0:
                # Pause zwischen den E-Mails (zufällig zwischen 3 und 7 Minuten)
                wartezeit = random.randint(180, 420) # 180 - 420 Sekunden
                logging.info(f"...warte {wartezeit} Sekunden...")
                time.sleep(wartezeit)  # Pause
            durchlauf += 1

            logging.info(f"...erzeugt E-Mail zu {xml_file}.")
            # Gibt True, wenn alles gut; None, wenn Problem in der Datei
            # False, wenn Problem bei der SMTP Kommunikation
            if send_email_aus_xml(xml_file) == False:
                # Problem mit dem Versand der E-Mail über SMTP -> Abbruch
                logging.info("Problem beim eigentlichen E-Mail-Versand. Abbruch Versand.")
                break # Schleife verlassen, kein weiterer E-Mail-Versand

        logging.info("Ende E-Mail-Versand.")
    else:
        logging.info("Keine XML-Dateien, also keine E-Mails zu versenden.")

    logging.info(f"Ende Verarbeitung. Es wurden {iAccess} Dateien aus Access verarbeitet.")
    logging.info(f"Es wurden {iDruck} Drucke und {iEMails} E-Mails mit {iAnhang} Anhängen erstellt.")

if __name__ == '__main__':
    main()
