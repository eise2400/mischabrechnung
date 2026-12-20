# Dieselverbrauchs-Protokoll für die jährliche Dieselstatistik je Kunde.
#
# Eigenständiges Modul ohne Abhängigkeit von factur-x/pypdf, damit es sowohl
# von rechnungsversand.py (laufende Erfassung bei jeder neuen Rechnung) als
# auch von diesel_backfill.py (einmalige Nacherfassung bereits verarbeiteter
# Rechnungen) genutzt werden kann, ohne die schwereren Abhängigkeiten der
# ZUGFeRD-Erzeugung zu benötigen.

import os
import csv
import logging
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

DIESEL_CSV_FIELDS = [
    'rechnung_id', 'kunde_id', 'vorname', 'nachname', 'geschlecht',
    'anrededu', 'email', 'adresse', 'postleitzahl', 'ort',
    'lieferschein', 'lieferdatum', 'rechnungsdatum', 'bezeichnung',
    'menge', 'mengeneinheit', 'diesel_faktor', 'diesel_liter',
]


def parse_de_decimal(text):
    """Wandelt eine Access-Dezimalzahl ("0,4") in Decimal um."""
    if text is None or text.strip() == '':
        return None
    bereinigt = text.strip().replace('.', '').replace(',', '.')
    try:
        return Decimal(bereinigt)
    except InvalidOperation:
        return None


def _find_text(element, path, default=''):
    node = element.find(path)
    if node is None or node.text is None:
        return default
    return node.text


def extract_diesel_rows(root, rechnung_id):
    """Extrahiert Dieselverbrauchs-Angaben aus den Positionen eines
    Access-Rechnungsdatensatzes (ElementTree-Root). Liefert meist eine
    einzelne Zeile je Rechnung (der Dieselverbrauch wird bisher nur bei der
    Anfahrt/dem Mahl-und-Mischdienst-Termin angegeben, nicht je Artikel),
    kann aber bei Bedarf auch mehrere Positionen mit Dieselverbrauch
    innerhalb derselben Rechnung liefern.

    Wichtig: Auftragsposition_Dieselverbrauch ist KEIN Absolutwert, sondern
    ein Faktor in Litern je Mengeneinheit der Position. Der tatsächliche
    Dieselverbrauch der Position ist Menge * Faktor."""
    kopf = root.find('.//Kopf')
    if kopf is None:
        return []

    kunde_id = _find_text(kopf, 'Rechnung_Kunde_ID')
    vorname = _find_text(kopf, 'Rechnung_Vorname')
    nachname = _find_text(kopf, 'Rechnung_Nachname')
    geschlecht = _find_text(kopf, 'Kunde_Geschlecht', 'Firma')
    anrededu = _find_text(kopf, 'Kunde_AnredeDu', '0')
    adresse = _find_text(kopf, 'Rechnung_Adresse')
    postleitzahl = _find_text(kopf, 'Rechnung_Postleitzahl')
    ort = _find_text(kopf, 'Rechnung_Ort')
    rechnungsdatum = _find_text(kopf, 'Rechnung_Rechnungsdatum')
    email_element = root.find('.//Versand/E-Mail')
    email = email_element.text if email_element is not None and email_element.text else ''

    rows = []
    for pos in root.findall('.//Position'):
        faktor_text = _find_text(pos, 'Auftragsposition_Dieselverbrauch')
        if not faktor_text:
            continue
        faktor = parse_de_decimal(faktor_text)
        if faktor is None:
            logging.warning(f"...ungueltiger Dieselverbrauch-Faktor '{faktor_text}' in "
                             f"Rechnung {rechnung_id}, wird ignoriert.")
            continue

        menge_text = _find_text(pos, 'Auftragsposition_Menge')
        menge = parse_de_decimal(menge_text)
        if menge is None:
            logging.warning(f"...ungueltige Menge '{menge_text}' in Rechnung "
                             f"{rechnung_id}, Dieselverbrauch wird ignoriert.")
            continue

        diesel_liter = (menge * faktor).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
        lieferdatum = _find_text(pos, 'Auftrag_Lieferdatum', rechnungsdatum)
        lieferschein = _find_text(pos, 'Auftrag_LieferscheinNr')
        bezeichnung = _find_text(pos, 'Auftragsposition_Bezeichnung')
        mengeneinheit = _find_text(pos, 'Auftragsposition_Mengeneinheit')
        rows.append({
            'rechnung_id': rechnung_id,
            'kunde_id': kunde_id,
            'vorname': vorname,
            'nachname': nachname,
            'geschlecht': geschlecht,
            'anrededu': anrededu,
            'email': email,
            'adresse': adresse,
            'postleitzahl': postleitzahl,
            'ort': ort,
            'lieferschein': lieferschein,
            'lieferdatum': lieferdatum,
            'rechnungsdatum': rechnungsdatum,
            'bezeichnung': bezeichnung,
            'menge': str(menge),
            'mengeneinheit': mengeneinheit,
            'diesel_faktor': str(faktor),
            'diesel_liter': str(diesel_liter),
        })
    return rows


def append_diesel_rows(rows, csv_path):
    """Hängt Dieselverbrauchs-Zeilen an die Protokoll-CSV an (legt sie mit
    Header an, falls sie noch nicht existiert). Überspringt Rechnung-IDs,
    die bereits in der CSV stehen - verhindert Doppelzählung, wenn eine
    Rechnung mehrfach verarbeitet wird (z.B. bei der Nacherfassung oder
    einem Wiederholungslauf)."""
    if not rows:
        return

    existing_ids = set()
    file_exists = os.path.exists(csv_path)
    if file_exists:
        with open(csv_path, 'r', encoding='utf-8', newline='') as f:
            reader = csv.DictReader(f, delimiter=';')
            for r in reader:
                existing_ids.add(r.get('rechnung_id'))

    neue_zeilen = [r for r in rows if r['rechnung_id'] not in existing_ids]
    if not neue_zeilen:
        logging.debug(f"...Dieselverbrauch fuer Rechnung(en) "
                       f"{sorted({r['rechnung_id'] for r in rows})} bereits erfasst, "
                       f"ueberspringe.")
        return

    os.makedirs(os.path.dirname(csv_path), exist_ok=True)
    with open(csv_path, 'a', encoding='utf-8', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=DIESEL_CSV_FIELDS, delimiter=';')
        if not file_exists or os.path.getsize(csv_path) == 0:
            writer.writeheader()
        for r in neue_zeilen:
            writer.writerow(r)

    logging.info(f"...{len(neue_zeilen)} Dieselverbrauchs-Zeile(n) in {csv_path} erfasst.")
