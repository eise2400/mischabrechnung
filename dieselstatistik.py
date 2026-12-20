# Jährliche Dieselverbrauchs-Statistik je Kunde.
#
# Liest das CSV-Protokoll (DIESEL_CSV_PATH, siehe diesel.py), summiert den
# Dieselverbrauch je Kunde für ein Jahr, erzeugt je Kunde ein PDF im
# optischen Layout der echten Rechnungsvorlage (gleicher Briefkopf und
# gleiche Fußzeile - siehe assets/) und versendet es per E-Mail.
#
# Aufruf: python dieselstatistik.py [JAHR]
# Ohne Jahresangabe wird das Vorjahr verwendet (die Statistik für ein Jahr
# wird üblicherweise erst nach dessen Abschluss erstellt).
#
# Kunden ohne hinterlegte E-Mail-Adresse werden NICHT automatisch per Post
# bedient - das PDF wird trotzdem erzeugt und archiviert, der Versand aber
# übersprungen und am Ende aufgelistet, damit nichts unbemerkt untergeht.

import os
import sys
import csv
import smtplib
import logging
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime, date
from email.message import EmailMessage

from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

try:
    from config import (
        DIESEL_CSV_PATH, SMTP_SERVER, SMTP_PORT, GMX_EMAIL, GMX_PASSWORD, BCC,
        EMAIL_senden, SELLER_NAME_TITLE, SELLER_NAME_SUBTITLE, SELLER_STREET,
        SELLER_POSTCODE, SELLER_CITY, SELLER_PHONE, SELLER_MOBILE, SELLER_EMAIL,
        SELLER_KFZ, SELLER_TAX_NUMBER, SELLER_BANK_NAME, SELLER_BIC, SELLER_IBAN,
    )
except ImportError:
    raise SystemExit(
        "config.py nicht gefunden. Bitte config.example.py nach config.py "
        "kopieren und mit den eigenen Zugangs- und Firmendaten befuellen."
    )

try:
    from config import DIESEL_STATEMENT_DIR
except ImportError:
    DIESEL_STATEMENT_DIR = "C:\\Mischabrechnung\\Dieselstatistik\\Versendet"

# ---------------------------------------------------------------------------
# Layout-Konstanten - aus einer echten Rechnungs-PDF vermessen (siehe
# Entwicklungs-Chat), damit Briefkopf/Fußzeile optisch exakt übereinstimmen.
# ---------------------------------------------------------------------------

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets')
LOGO_PATH = os.path.join(ASSETS_DIR, 'logo.png')
FONT_DEMIBOLD_PATH = os.path.join(ASSETS_DIR, 'sunset_demibold.ttf')
FONT_LIGHT_PATH = os.path.join(ASSETS_DIR, 'sunset_light.ttf')
FONT_DEMIBOLD = 'SunsetDemiBold'
FONT_LIGHT = 'SunsetLight'

PAGE_W, PAGE_H = 595.34, 842.06

LOGO_RECT = (353.18, 728.06, 211.11, 77.786)  # x, y, w, h

HEADER_DIVIDER_Y = 562.8
TITLE_DIVIDER_Y = 503.1
TABLE_HEADER_DIVIDER_Y = 480.4
FOOTER_DIVIDER_Y = 82.1
DIVIDER_X0, DIVIDER_X1 = 42.6, 567.0

# Spalten der Lieferungstabelle (x-Koordinaten)
COL_RECHNUNG_X = 50
COL_LIEFERSCHEIN_X = 118
COL_DATUM_X = 186
COL_BEZEICHNUNG_X = 250
COL_MENGE_X = 390
COL_DIESEL_X = 567  # rechtsbündig

ROW_HEIGHT = 18.5
FIRST_ROW_Y = 467.0
MIN_ROW_Y = 110.0  # unterhalb dieser Höhe beginnt eine neue Seite (Platz für Gesamt-Zeile bleibt)

_fonts_registered = False


def _register_fonts():
    global _fonts_registered
    if _fonts_registered:
        return
    pdfmetrics.registerFont(TTFont(FONT_DEMIBOLD, FONT_DEMIBOLD_PATH))
    pdfmetrics.registerFont(TTFont(FONT_LIGHT, FONT_LIGHT_PATH))
    _fonts_registered = True


def format_de(amount):
    """Decimal -> deutsches Dezimalformat, z.B. Decimal('12.3') -> '12,30'."""
    q = amount.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    return f"{q:.2f}".replace('.', ',')


def format_iban(iban):
    """IBAN ohne Leerzeichen -> in 4er-Gruppen, wie auf der Rechnungsvorlage."""
    iban = (iban or '').replace(' ', '')
    return ' '.join(iban[i:i + 4] for i in range(0, len(iban), 4))


def draw_letterhead(c):
    """Zeichnet den Briefkopf (Logo, Absenderzeile, Verkäuferblock) exakt wie
    auf der echten Rechnungsvorlage."""
    c.drawImage(LOGO_PATH, *LOGO_RECT, mask='auto')

    c.setFont(FONT_LIGHT, 9.05)
    absenderzeile = f"{SELLER_NAME_TITLE} - {SELLER_STREET} - {SELLER_POSTCODE} {SELLER_CITY}"
    c.drawString(49.2, 710.0, absenderzeile)
    breite = c.stringWidth(absenderzeile, FONT_LIGHT, 9.05)
    c.line(48.3, 705.1, 48.3 + breite, 705.1)

    c.setFont(FONT_DEMIBOLD, 19.08)
    c.drawString(393.6, 699.8, SELLER_NAME_TITLE)
    if SELLER_NAME_SUBTITLE:
        c.setFont(FONT_DEMIBOLD, 14.08)
        c.drawString(399.2, 679.1, SELLER_NAME_SUBTITLE)

    kontakt_rows = [
        ('Tel.:', SELLER_PHONE, 660.8),
        ('Mobil:', SELLER_MOBILE, 646.5),
        ('Mail:', SELLER_EMAIL, 632.3),
        ('KfZ:', SELLER_KFZ, 618.0),
    ]
    c.setFont(FONT_LIGHT, 10.06)
    for label, value, y in kontakt_rows:
        if not value:
            continue
        c.drawRightString(436, y, label)
        c.drawString(439, y, value)

    c.line(DIVIDER_X0, HEADER_DIVIDER_Y, DIVIDER_X1, HEADER_DIVIDER_Y)


def draw_footer(c):
    """Zeichnet die Fußzeile (gleicher Text wie auf der Rechnungsvorlage)."""
    c.line(DIVIDER_X0, FOOTER_DIVIDER_Y, DIVIDER_X1, FOOTER_DIVIDER_Y)

    c.setFont(FONT_LIGHT, 9.05)
    c.drawString(46.0, 69.6, "Die gelieferte Ware bleibt bis zur vollständigen Zahlung")
    c.drawString(46.0, 58.4, "Eigentum des Rechnungsstellers. Gerichtsstand ist Kelheim.")

    footer_rows = [
        ('Steuernummer:', SELLER_TAX_NUMBER, 70.0),
        ('Bankverbindung:', SELLER_BANK_NAME, 58.8),
        ('BIC:', SELLER_BIC, 47.5),
        ('IBAN:', format_iban(SELLER_IBAN), 36.3),
    ]
    for label, value, y in footer_rows:
        if not value:
            continue
        c.drawRightString(406, y, label)
        c.drawString(408, y, value)


def draw_buyer_address(c, name, adresse, postleitzahl, ort):
    c.setFont(FONT_DEMIBOLD, 12)
    c.drawString(49, 687, name)
    c.setFont(FONT_LIGHT, 12)
    if adresse:
        c.drawString(49, 669, adresse)
    if postleitzahl or ort:
        c.drawString(49, 638, f"{postleitzahl} {ort}".strip())


def draw_title_row(c, jahr, kunde_id):
    c.setFont(FONT_DEMIBOLD, 12)
    c.drawString(43, 524.4, f"Dieselverbrauchs-Statistik {jahr}")
    c.drawRightString(567, 524.4, f"Kunden-Nr.: {kunde_id}")
    c.line(DIVIDER_X0, TITLE_DIVIDER_Y, DIVIDER_X1, TITLE_DIVIDER_Y)


def draw_table_header(c):
    y = 490
    c.setFont(FONT_DEMIBOLD, 9.5)
    c.drawString(COL_RECHNUNG_X, y, "Rechnung-Nr.")
    c.drawString(COL_LIEFERSCHEIN_X, y, "Lieferschein")
    c.drawString(COL_DATUM_X, y, "Datum")
    c.drawString(COL_BEZEICHNUNG_X, y, "Bezeichnung")
    c.drawString(COL_MENGE_X, y, "Menge")
    c.drawRightString(COL_DIESEL_X, y, "Diesel (l)")
    c.line(45.4, TABLE_HEADER_DIVIDER_Y, DIVIDER_X1, TABLE_HEADER_DIVIDER_Y)


def _sort_key(row):
    try:
        return datetime.strptime(row['lieferdatum'], '%d.%m.%Y')
    except (ValueError, KeyError):
        return datetime.min


def build_statement_pdf(output_path, kunde_id, name, adresse, postleitzahl, ort,
                         jahr, lieferungen):
    """Erzeugt das Dieselstatistik-PDF für einen Kunden (ggf. mehrseitig,
    falls mehr Lieferungen als auf eine Seite passen)."""
    _register_fonts()

    lieferungen = sorted(lieferungen, key=_sort_key)
    gesamt = sum((Decimal(r['diesel_liter']) for r in lieferungen), Decimal('0'))

    c = canvas.Canvas(output_path, pagesize=(PAGE_W, PAGE_H))

    def neue_seite():
        draw_letterhead(c)
        draw_buyer_address(c, name, adresse, postleitzahl, ort)
        draw_title_row(c, jahr, kunde_id)
        draw_table_header(c)
        draw_footer(c)
        return FIRST_ROW_Y

    y = neue_seite()
    c.setFont(FONT_LIGHT, 10.04)
    for row in lieferungen:
        if y < MIN_ROW_Y:
            c.showPage()
            y = neue_seite()
            c.setFont(FONT_LIGHT, 10.04)

        menge_text = f"{row['menge']} {row['mengeneinheit']}".strip()
        c.drawString(COL_RECHNUNG_X, y, row['rechnung_id'])
        c.drawString(COL_LIEFERSCHEIN_X, y, row.get('lieferschein', ''))
        c.drawString(COL_DATUM_X, y, row['lieferdatum'])
        c.drawString(COL_BEZEICHNUNG_X, y, row['bezeichnung'])
        c.drawString(COL_MENGE_X, y, menge_text)
        c.drawRightString(COL_DIESEL_X, y, format_de(Decimal(row['diesel_liter'])))
        y -= ROW_HEIGHT

    y -= 6
    c.line(DIVIDER_X0, y, DIVIDER_X1, y)
    y -= 20
    c.setFont(FONT_DEMIBOLD, 11)
    c.drawString(408, y, f"Gesamt {jahr}")
    c.drawRightString(567, y, f"{format_de(gesamt)} l")

    c.save()
    return gesamt


# ---------------------------------------------------------------------------
# Datenaufbereitung
# ---------------------------------------------------------------------------

def load_rows_for_year(csv_path, jahr):
    """Liest DIESEL_CSV_PATH und gruppiert die Zeilen des angegebenen Jahres
    (nach Lieferdatum) je Kunde."""
    if not os.path.exists(csv_path):
        logging.critical(f"CSV-Protokoll '{csv_path}' nicht gefunden.")
        return {}

    jahr_str = str(jahr)
    kunden = defaultdict(lambda: {'rows': [], 'stamm': None})

    with open(csv_path, 'r', encoding='utf-8', newline='') as f:
        reader = csv.DictReader(f, delimiter=';')
        for row in reader:
            lieferdatum = row.get('lieferdatum', '')
            if lieferdatum[-4:] != jahr_str:
                continue
            kunde_id = row.get('kunde_id', '')
            kunden[kunde_id]['rows'].append(row)
            # Stammdaten (Name/Adresse/E-Mail) von der jeweils neuesten Zeile
            # übernehmen, falls sich z.B. die Adresse im Jahresverlauf geändert hat.
            kunden[kunde_id]['stamm'] = row

    return kunden


def kundenname(stamm):
    vorname = stamm.get('vorname', '')
    nachname = stamm.get('nachname', '')
    name = f"{vorname} {nachname}".strip()
    return name or f"Kunde {stamm.get('kunde_id', '')}"


# ---------------------------------------------------------------------------
# E-Mail-Versand
# ---------------------------------------------------------------------------

def send_statement_email(empfaenger, name, jahr, pdf_path):
    msg = EmailMessage()
    msg['From'] = GMX_EMAIL
    msg['To'] = empfaenger
    msg['Subject'] = f"Dieselverbrauchs-Statistik {jahr}"
    msg.set_content(
        f"Guten Tag,\n\n"
        f"anbei die Dieselverbrauchs-Statistik für das Jahr {jahr}.\n\n"
        f"Freundliche Grüße\n{SELLER_NAME_TITLE}"
    )
    with open(pdf_path, 'rb') as f:
        msg.add_attachment(
            f.read(), maintype='application', subtype='pdf',
            filename=os.path.basename(pdf_path)
        )

    recipients = [empfaenger]
    if BCC:
        recipients.append(GMX_EMAIL)

    if not EMAIL_senden:
        logging.info(f"...EMAIL_senden=False, Versand an {empfaenger} uebersprungen (Testlauf).")
        return True

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(GMX_EMAIL, GMX_PASSWORD)
        server.send_message(msg, to_addrs=recipients)
    return True


# ---------------------------------------------------------------------------
# Hauptprogramm
# ---------------------------------------------------------------------------

def main():
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

    if len(sys.argv) > 1:
        jahr = int(sys.argv[1])
    else:
        jahr = date.today().year - 1

    logging.info(f"Erstelle Dieselverbrauchs-Statistik fuer {jahr}.")

    kunden = load_rows_for_year(DIESEL_CSV_PATH, jahr)
    if not kunden:
        logging.info(f"Keine Dieselverbrauchs-Daten fuer {jahr} gefunden.")
        return

    ausgabe_dir = os.path.join(DIESEL_STATEMENT_DIR, str(jahr))
    os.makedirs(ausgabe_dir, exist_ok=True)

    ohne_email = []
    versendet = 0
    fehler = 0

    for kunde_id, daten in sorted(kunden.items()):
        stamm = daten['stamm']
        name = kundenname(stamm)
        pdf_path = os.path.join(ausgabe_dir, f"Diesel_{jahr}_{kunde_id}.pdf")

        try:
            gesamt = build_statement_pdf(
                pdf_path, kunde_id, name,
                stamm.get('adresse', ''), stamm.get('postleitzahl', ''), stamm.get('ort', ''),
                jahr, daten['rows'],
            )
            logging.info(f"...{name} (Kunde {kunde_id}): {format_de(gesamt)} l, "
                         f"PDF erzeugt: {pdf_path}")
        except Exception as e:
            logging.error(f"...Fehler beim Erzeugen des PDF fuer Kunde {kunde_id}: {e}")
            fehler += 1
            continue

        empfaenger = stamm.get('email', '')
        if not empfaenger:
            logging.warning(f"...{name} (Kunde {kunde_id}) hat keine E-Mail-Adresse "
                             f"hinterlegt - PDF liegt in {pdf_path}, kein Versand.")
            ohne_email.append((kunde_id, name))
            continue

        try:
            send_statement_email(empfaenger, name, jahr, pdf_path)
            logging.info(f"...an {empfaenger} gesendet.")
            versendet += 1
        except Exception as e:
            logging.error(f"...Fehler beim E-Mail-Versand an {empfaenger}: {e}")
            fehler += 1

    logging.info(f"Fertig. {versendet} E-Mail(s) versendet, {fehler} Fehler, "
                 f"{len(ohne_email)} Kunde(n) ohne E-Mail-Adresse.")
    if ohne_email:
        logging.info("Kunden ohne E-Mail-Adresse (PDF liegt im Ausgabeverzeichnis, "
                      "manueller Versand/Postweg noetig):")
        for kunde_id, name in ohne_email:
            logging.info(f"  - {name} (Kunde {kunde_id})")


if __name__ == '__main__':
    main()
