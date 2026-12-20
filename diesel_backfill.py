# Einmalige Nacherfassung der Dieselverbrauchs-Daten aus erneut von Access
# exportierten Rechnungsdatensätzen (z.B. allen Rechnungen eines Jahres,
# falls die laufende Erfassung über rechnungsversand.py erst später
# eingeführt wurde).
#
# Liest nur die XML-Dateien aus DIESEL_BACKFILL_DIR (siehe config.py) und
# trägt die gefundenen Dieselverbrauchs-Angaben in dieselverbrauch.csv ein.
# Rührt die zugehörigen PDFs nicht an und löst keinen Druck- oder
# E-Mail-Versand aus - reine, wiederholbare Datenerfassung (bereits
# erfasste Rechnung-IDs werden übersprungen, siehe diesel.append_diesel_rows).
#
# Aufruf: python diesel_backfill.py

import os
import logging
import xml.etree.ElementTree as ET

try:
    from config import DIESEL_BACKFILL_DIR, DIESEL_CSV_PATH
except ImportError:
    raise SystemExit(
        "config.py nicht gefunden. Bitte config.example.py nach config.py "
        "kopieren und mit den eigenen Zugangs- und Firmendaten befuellen."
    )

from diesel import extract_diesel_rows, append_diesel_rows


def main():
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

    if not os.path.isdir(DIESEL_BACKFILL_DIR):
        logging.critical(f"Das Nacherfassungs-Verzeichnis '{DIESEL_BACKFILL_DIR}' "
                          f"existiert nicht.")
        return

    xml_files = [f for f in os.listdir(DIESEL_BACKFILL_DIR) if f.lower().endswith('.xml')]
    logging.info(f"{len(xml_files)} XML-Dateien zur Nacherfassung gefunden.")

    gesamt_zeilen = 0
    for xml_file in xml_files:
        path = os.path.join(DIESEL_BACKFILL_DIR, xml_file)
        try:
            tree = ET.parse(path)
            root = tree.getroot()
            rechnungnr_element = root.find('.//Kopf/Rechnung_ID')
            if rechnungnr_element is None:
                logging.warning(f"...{xml_file}: kein Rechnung_ID gefunden, uebersprungen.")
                continue

            rows = extract_diesel_rows(root, rechnungnr_element.text)
            if rows:
                append_diesel_rows(rows, DIESEL_CSV_PATH)
                gesamt_zeilen += len(rows)
                logging.info(f"...{xml_file}: {len(rows)} Dieselwert(e) erfasst.")
        except Exception as e:
            logging.error(f"Fehler beim Verarbeiten von {xml_file}: {e}")

    logging.info(f"Fertig. {gesamt_zeilen} Dieselwert(e) aus {len(xml_files)} Dateien "
                 f"erfasst (bereits vorhandene Rechnung-IDs wurden uebersprungen).")


if __name__ == '__main__':
    main()
