# Dieselverbrauchs-Statistik: aus einem bestehenden Access-Bericht (einer
# PDF-Datei für alle Kunden) Einzel-PDFs je Kunde aufteilen und per E-Mail
# versenden.
#
# Access bleibt alleinige Quelle der Wahrheit für die Statistik selbst
# (eigener Bericht, gruppiert je Kunde). Im Kopfbereich jedes
# Kunden-Abschnitts ist dafür unsichtbar (weiße Schriftfarbe) folgende
# Markierung als berechnetes Textfeld eingebettet:
#
#   ="<Dokumentart>Dieselstatistik</Dokumentart>" &
#   "<Kunde_ID>" & [Kunde_ID] & "</Kunde_ID>" &
#   "<Kunde_Vorname>" & [Kunde_Vorname] & "</Kunde_Vorname>" &
#   "<Kunde_Nachname>" & [Kunde_Nachname] & "</Kunde_Nachname>" &
#   "<Kunde_Geschlecht>" & [Kunde_Geschlecht] & "</Kunde_Geschlecht>" &
#   "<Kunde_AnredeDu>" & [Kunde_AnredeDu] & "</Kunde_AnredeDu>" &
#   "<Kunde_EmailAdresse>" & [Kunde_EmailAdresse] & "</Kunde_EmailAdresse>"
#
# (Kunde_ID und Kunde_Vorname/Kunde_Nachname zusätzlich zur ursprünglich
# genannten Fassung - werden für Dateinamen bzw. die Anrede benötigt.)
#
# Dieses Skript erkennt "<Dokumentart>Dieselstatistik</Dokumentart>" als
# Beginn eines Kunden-Abschnitts, teilt die Gesamt-PDF entsprechend auf
# (ein Abschnitt kann mehrere Seiten umfassen) und versendet jede Einzel-PDF
# per E-Mail - mit derselben Anrede-Logik (Firma/Du/Sie) wie beim
# Rechnungsversand.
#
# Zwei getrennte Schritte, damit vor dem tatsächlichen Versand eine
# Kontrolle möglich ist (ob das Skript korrekt gelaufen ist, ob die Anrede
# je Kunde richtig ermittelt wurde):
#
#   python dieselstatistik.py split [JAHR]
#       Teilt den Access-Bericht auf (DIESEL_VERSAND_DIR) und schreibt eine
#       Übersichtsdatei (Uebersicht_<Jahr>.csv) mit Kunde/E-Mail/Anrede je
#       PDF - versendet noch NICHTS. Vor dem nächsten Schritt prüfen:
#       Übersicht durchsehen, stichprobenartig einzelne PDFs öffnen.
#
#   python dieselstatistik.py send [JAHR]
#       Versendet die bereits aufgeteilten PDFs aus DIESEL_VERSAND_DIR per
#       E-Mail (mit Pause zwischen den E-Mails, wie beim Rechnungsversand)
#       und archiviert sie anschließend nach DIESEL_ABLAGE_DIR.
#
# Ohne Jahresangabe wird jeweils das Vorjahr verwendet.

import os
import sys
import re
import csv
import time
import random
import logging
import smtplib
from datetime import date
from email.message import EmailMessage

from pypdf import PdfReader, PdfWriter

try:
    from config import (
        DIESEL_REPORT_PDF, DIESEL_VERSAND_DIR, DIESEL_ABLAGE_DIR,
        DIESEL_EMAIL_DU, DIESEL_EMAIL_SIE, DIESEL_EMAIL_FIRMA,
        DIESEL_EMAIL_DU_HTML, DIESEL_EMAIL_SIE_HTML, DIESEL_EMAIL_FIRMA_HTML,
        SMTP_SERVER, SMTP_PORT, GMX_EMAIL, GMX_PASSWORD, BCC, EMAIL_senden,
    )
except ImportError:
    raise SystemExit(
        "config.py nicht gefunden. Bitte config.example.py nach config.py "
        "kopieren und mit den eigenen Zugangs- und Firmendaten befuellen."
    )

MARKER_START = '<Dokumentart>Dieselstatistik</Dokumentart>'


def _extract_tag(text, tag):
    m = re.search(rf'<{tag}>(.*?)</{tag}>', text)
    return m.group(1) if m else ''


def _extract_metadata(text):
    return {
        'kunde_id': _extract_tag(text, 'Kunde_ID'),
        'vorname': _extract_tag(text, 'Kunde_Vorname'),
        'nachname': _extract_tag(text, 'Kunde_Nachname'),
        'geschlecht': _extract_tag(text, 'Kunde_Geschlecht') or 'Firma',
        'anrededu': _extract_tag(text, 'Kunde_AnredeDu') or '0',
        'email': _extract_tag(text, 'Kunde_EmailAdresse'),
    }


def find_customer_sections(reader):
    """Liefert eine Liste von (start_seite, metadata-dict) für jeden
    gefundenen Kunden-Abschnitt, in Seitenreihenfolge. Mehrere
    aufeinanderfolgende Seiten mit derselben Kunde_ID gelten als ein
    Abschnitt (falls Access die Gruppenkopfzeile auf jeder Seite
    wiederholt, statt nur auf der ersten Seite des Abschnitts)."""
    sections = []
    last_kunde_id = None
    for i, page in enumerate(reader.pages):
        text = page.extract_text() or ''
        if MARKER_START not in text:
            continue

        kunde_id = _extract_tag(text, 'Kunde_ID')
        if kunde_id and kunde_id == last_kunde_id:
            continue  # Fortsetzungsseite desselben Kunden

        metadata = _extract_metadata(text)
        sections.append((i, metadata))
        last_kunde_id = kunde_id

    return sections


def split_report(report_pdf_path, output_dir, jahr):
    """Teilt die Gesamt-PDF anhand der Markierungen in Einzel-PDFs auf.
    Gibt eine Liste von (pdf_path, metadata) zurück."""
    reader = PdfReader(report_pdf_path)
    sections = find_customer_sections(reader)
    if not sections:
        logging.critical(f"Keine Kunden-Markierungen ('{MARKER_START}') in "
                          f"{report_pdf_path} gefunden - falsches PDF, oder "
                          f"Markierung im Access-Bericht nicht korrekt "
                          f"eingerichtet?")
        return []

    os.makedirs(output_dir, exist_ok=True)
    ergebnisse = []
    for idx, (start, metadata) in enumerate(sections):
        ende = sections[idx + 1][0] if idx + 1 < len(sections) else len(reader.pages)
        if not metadata['kunde_id']:
            logging.warning(f"...Abschnitt ab Seite {start + 1} hat keine Kunde_ID "
                             f"in der Markierung, wird uebersprungen (Access-Formel "
                             f"pruefen).")
            continue

        writer = PdfWriter()
        for p in range(start, ende):
            writer.add_page(reader.pages[p])

        pdf_path = os.path.join(output_dir, f"Diesel_{jahr}_{metadata['kunde_id']}.pdf")
        with open(pdf_path, 'wb') as f:
            writer.write(f)

        logging.info(f"...Kunde {metadata['kunde_id']}: Seiten {start + 1}-{ende} "
                     f"-> {pdf_path}")
        ergebnisse.append((pdf_path, metadata))

    return ergebnisse


def write_overview(abschnitte, path):
    """Schreibt eine CSV-Übersicht (Kunde, E-Mail, ermittelte Anrede, Status,
    Dateiname) zur Kontrolle vor dem eigentlichen Versand - insbesondere ob
    die Anrede (Firma/Du/Sie) je Kunde korrekt ermittelt wurde."""
    with open(path, 'w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f, delimiter=';')
        writer.writerow(['kunde_id', 'name', 'email', 'anrede', 'status', 'pdf_datei'])
        for pdf_path, metadata in abschnitte:
            name = f"{metadata['vorname']} {metadata['nachname']}".strip()
            _, _, anrede = bestimme_anrede(metadata)
            status = 'OK' if metadata['email'] else 'FEHLT E-Mail-Adresse'
            writer.writerow([metadata['kunde_id'], name, metadata['email'], anrede,
                              status, os.path.basename(pdf_path)])


# ---------------------------------------------------------------------------
# Anrede (identische Logik wie im Rechnungsversand: Firma/Du/Sie)
# ---------------------------------------------------------------------------

def bestimme_anrede(metadata):
    geschlecht = metadata['geschlecht']
    anrededu = metadata['anrededu'] == '-1'
    vorname = metadata['vorname']
    nachname = metadata['nachname']

    if geschlecht == 'Firma':
        return DIESEL_EMAIL_FIRMA, DIESEL_EMAIL_FIRMA_HTML, 'Sehr geehrte Damen und Herren'
    elif anrededu:
        anrede = 'Liebe' + ('r ' if geschlecht == 'Mann' else ' ') + vorname
        return DIESEL_EMAIL_DU, DIESEL_EMAIL_DU_HTML, anrede
    else:
        anrede = 'Sehr geehrte' + ('r Herr ' if geschlecht == 'Mann' else ' Frau ') + nachname
        return DIESEL_EMAIL_SIE, DIESEL_EMAIL_SIE_HTML, anrede


def baue_email_inhalte(metadata, jahr):
    quelle, quelle_html, anrede = bestimme_anrede(metadata)
    with open(quelle, 'r', encoding='utf-8') as f:
        text = f.read()
    with open(quelle_html, 'r', encoding='utf-8') as f:
        html = f.read()

    werte = {'anrede': anrede, 'vorname': metadata['vorname'], 'jahr': str(jahr)}
    for key, value in werte.items():
        text = text.replace(f'{{{key}}}', value)
        html = html.replace(f'{{{key}}}', value)
    return text, html


def send_statement_email(empfaenger, text, html, jahr, pdf_path):
    msg = EmailMessage()
    msg['From'] = GMX_EMAIL
    msg['To'] = empfaenger
    msg['Subject'] = f"Ihre Dieselverbrauchs-Statistik {jahr}"
    msg.set_content(text)
    msg.add_alternative(html, subtype='html')
    with open(pdf_path, 'rb') as f:
        msg.add_attachment(f.read(), maintype='application', subtype='pdf',
                            filename=os.path.basename(pdf_path))

    recipients = [empfaenger]
    if BCC:
        recipients.append(GMX_EMAIL)

    if not EMAIL_senden:
        logging.info(f"...EMAIL_senden=False, Versand an {empfaenger} uebersprungen (Testlauf).")
        return

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(GMX_EMAIL, GMX_PASSWORD)
        server.send_message(msg, to_addrs=recipients)


def tue_split(jahr):
    """Teilt den Access-Bericht auf und schreibt die Kontroll-Übersicht.
    Versendet NICHTS."""
    logging.info(f"Dieselverbrauchs-Statistik {jahr}: teile {DIESEL_REPORT_PDF} auf.")

    if not os.path.exists(DIESEL_REPORT_PDF):
        logging.critical(f"Bericht-PDF '{DIESEL_REPORT_PDF}' nicht gefunden.")
        return

    abschnitte = split_report(DIESEL_REPORT_PDF, DIESEL_VERSAND_DIR, jahr)
    if not abschnitte:
        return

    uebersicht_path = os.path.join(DIESEL_VERSAND_DIR, f"Uebersicht_{jahr}.csv")
    write_overview(abschnitte, uebersicht_path)

    logging.info(f"{len(abschnitte)} Kunden-PDF(s) erzeugt in {DIESEL_VERSAND_DIR}.")
    logging.info(f"Vor dem Versand pruefen: {uebersicht_path} (Anrede je Kunde) "
                 f"sowie stichprobenartig einzelne PDFs oeffnen.")
    logging.info(f"Danach Versand starten mit: python dieselstatistik.py send {jahr}")


def tue_send(jahr):
    """Versendet die bereits aufgeteilten PDFs aus DIESEL_VERSAND_DIR per
    E-Mail, mit Pause zwischen den E-Mails (wie beim Rechnungsversand), und
    archiviert sie anschließend. Liest die Kunden-Metadaten erneut aus der
    jeweiligen Einzel-PDF (gleiche Markierung wie beim Aufteilen) - unabhängig
    von der Übersichtsdatei, die nur zur menschlichen Kontrolle dient."""
    logging.info(f"Dieselverbrauchs-Statistik {jahr}: Versand aus {DIESEL_VERSAND_DIR}.")

    praefix = f"Diesel_{jahr}_"
    dateien = sorted(
        f for f in os.listdir(DIESEL_VERSAND_DIR)
        if f.startswith(praefix) and f.endswith('.pdf')
    ) if os.path.isdir(DIESEL_VERSAND_DIR) else []

    if not dateien:
        logging.info(f"Keine ausstehenden Dieselstatistik-PDFs fuer {jahr} in "
                     f"{DIESEL_VERSAND_DIR} gefunden (vorher 'split' ausfuehren?).")
        return

    ablage_jahr_dir = os.path.join(DIESEL_ABLAGE_DIR, str(jahr))
    os.makedirs(ablage_jahr_dir, exist_ok=True)

    versendet = 0
    fehler = 0
    ohne_email = []
    durchlauf = 0

    for dateiname in dateien:
        pdf_path = os.path.join(DIESEL_VERSAND_DIR, dateiname)
        text = PdfReader(pdf_path).pages[0].extract_text() or ''
        if MARKER_START not in text:
            logging.error(f"...{dateiname}: keine Markierung gefunden, uebersprungen.")
            fehler += 1
            continue
        metadata = _extract_metadata(text)

        name = f"{metadata['vorname']} {metadata['nachname']}".strip() or metadata['kunde_id']
        empfaenger = metadata['email']
        if not empfaenger:
            logging.warning(f"...{name} (Kunde {metadata['kunde_id']}) hat keine "
                             f"E-Mail-Adresse - PDF bleibt in {pdf_path} liegen.")
            ohne_email.append((metadata['kunde_id'], name))
            continue

        if durchlauf > 0:
            # Pause zwischen den E-Mails (zufaellig zwischen 3 und 7 Minuten),
            # wie beim Rechnungsversand.
            wartezeit = random.randint(180, 420)
            logging.info(f"...warte {wartezeit} Sekunden...")
            time.sleep(wartezeit)
        durchlauf += 1

        try:
            text_inhalt, html_inhalt = baue_email_inhalte(metadata, jahr)
            send_statement_email(empfaenger, text_inhalt, html_inhalt, jahr, pdf_path)
            logging.info(f"...{name} (Kunde {metadata['kunde_id']}): an {empfaenger} gesendet.")
            versendet += 1
        except (smtplib.SMTPException, OSError) as e:
            logging.error(f"...Problem beim eigentlichen E-Mail-Versand an {empfaenger}: "
                           f"{e}. Abbruch des weiteren Versands.")
            fehler += 1
            break
        except Exception as e:
            logging.error(f"...Fehler bei {name} (Kunde {metadata['kunde_id']}): {e}")
            fehler += 1
            continue

        ziel = os.path.join(ablage_jahr_dir, dateiname)
        try:
            os.replace(pdf_path, ziel)
        except OSError as e:
            logging.error(f"...Fehler beim Archivieren von {pdf_path}: {e}")

    logging.info(f"Fertig. {versendet} E-Mail(s) versendet, {fehler} Fehler, "
                 f"{len(ohne_email)} Kunde(n) ohne E-Mail-Adresse.")
    if ohne_email:
        logging.info("Kunden ohne E-Mail-Adresse (PDF liegt weiterhin im Versand-Ordner, "
                      "manueller Versand/Postweg noetig):")
        for kunde_id, name in ohne_email:
            logging.info(f"  - {name} (Kunde {kunde_id})")


def main():
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

    if len(sys.argv) < 2 or sys.argv[1] not in ('split', 'send'):
        print("Aufruf: python dieselstatistik.py split|send [JAHR]")
        print("  split - Access-Bericht aufteilen, Kontroll-Uebersicht erzeugen (versendet nichts)")
        print("  send  - bereits aufgeteilte PDFs aus DIESEL_VERSAND_DIR per E-Mail versenden")
        return

    modus = sys.argv[1]
    jahr = int(sys.argv[2]) if len(sys.argv) > 2 else date.today().year - 1

    if modus == 'split':
        tue_split(jahr)
    else:
        tue_send(jahr)


if __name__ == '__main__':
    main()

