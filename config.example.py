# Konfiguration für rechnungsversand.py
#
# Diese Datei nach config.py kopieren und mit den echten Werten befüllen.
# config.py enthält Zugangsdaten und Firmendaten und wird NICHT nach GitHub
# übertragen (siehe .gitignore) - config.example.py dagegen schon, als
# Vorlage/Dokumentation, welche Werte benötigt werden.

# --- GMX Mail Server Setup ---------------------------------------------
SMTP_SERVER = 'mail.gmx.net'
SMTP_PORT = 587
GMX_EMAIL = 'xy@gmx.de'
GMX_PASSWORD = 'CHANGE_ME'

BCC = True  # False - Blindkopie an den Versenden schicken?
EML_Datei_sichern = False  # True - Die versendete E-Mail als .eml Datei sichern?
EMAIL_senden = True  # False - E-Mail tatsächlich versenden oder (zu Testzwecken) nicht?

# --- Verzeichnisse -------------------------------------------------------
SOURCE_DIR = "C:\\Mischabrechnung\\Rechnungen\\VonAccess"
DRUCK_DIR = "C:\\Mischabrechnung\\Rechnungen\\Drucken"
EMAIL_DIR = "C:\\Mischabrechnung\\Rechnungen\\Versenden"
ABLAGE_DIR = "C:\\Mischabrechnung\\Rechnungen\\Ablage"

# --- E-Mail-Vorlagen -------------------------------------------------------
EMAIL_DU = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Du.txt"
EMAIL_SIE = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Sie.txt"
EMAIL_FIRMA = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Sie.txt"
EMAIL_DU_HTML = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Du.html"
EMAIL_SIE_HTML = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Sie.html"
EMAIL_FIRMA_HTML = "C:\\Mischabrechnung\\Rechnungen\\Vorlage-Sie.html"

# --- ZUGFeRD / Factur-X Einstellungen ---------------------------------

# Master-Schalter: bei False verhält sich das Skript wie vor der
# ZUGFeRD-Umstellung (reines PDF aus Access, ohne eingebettete
# E-Rechnungsdaten). Für den Rollback im Notfall auf False setzen.
ZUGFERD_AKTIV = True

# Genutztes Profil. EN16931 ("COMFORT") ist der in Deutschland gebräuchliche
# Mindeststandard für B2B-E-Rechnungen.
ZUGFERD_PROFILE = "urn:cen.eu:en16931:2017"

# XSD-Validierung der erzeugten XML vor dem Einbetten. Empfehlenswert=True,
# sobald das Skript einmal erfolgreich gegen echte Access-Exporte gelaufen
# ist. Bis dahin ggf. auf False stellen, falls die factur-x-Installation die
# XSD-Dateien nicht mitgebracht hat.
ZUGFERD_XSD_PRUEFEN = True

# --- Eigene Firmendaten (Verkäufer) -------------------------------------
SELLER_NAME = "Musterfirma GmbH"
SELLER_STREET = "Musterstraße 1"
SELLER_POSTCODE = "12345"
SELLER_CITY = "Musterstadt"
SELLER_COUNTRY = "DE"
SELLER_PHONE = "0000 000000"
SELLER_EMAIL = GMX_EMAIL
SELLER_VAT_ID = ""              # USt-IdNr. (schemeID "VA"), falls vorhanden
SELLER_TAX_NUMBER = ""          # Steuernummer (schemeID "FC"), falls keine USt-IdNr.
SELLER_IBAN = "DE00000000000000000000"
SELLER_BIC = "XXXXXXXXXXX"
SELLER_BANK_NAME = "Musterbank"

DEFAULT_COUNTRY = "DE"   # Access liefert kein Länderfeld für den Kunden
CURRENCY_CODE = "EUR"

# Access liefert Mengeneinheiten als freien Text (z.B. "l", "kg", "dt").
# ZUGFeRD/CII verlangt UN/ECE-Rec.-20-Codes. Bei Bedarf ergänzen, sobald in
# Access weitere Einheiten vorkommen.
UNIT_CODE_MAP = {
    'l': 'LTR', 'ltr': 'LTR', 'liter': 'LTR',
    'kg': 'KGM', 'kilogramm': 'KGM',
    'dt': 'DTN', 'dezitonne': 'DTN',
    'g': 'GRM',
    't': 'TNE', 'tonne': 'TNE',
    'stk': 'C62', 'stück': 'C62', 'st': 'C62',
    'h': 'HUR', 'std': 'HUR', 'stunde': 'HUR',
    'm': 'MTR', 'm2': 'MTK', 'm3': 'MTQ',
    'pausch': 'C62', 'pauschal': 'C62',
}
UNIT_CODE_DEFAULT = 'C62'  # "Stück" als Fallback

# Auftragsposition_UStTyp aus Access (bisher beobachtet: "N" = Normalsatz,
# "E" = ermäßigter Satz) wird nur zur Unterscheidung bei 0% Steuersatz
# herangezogen; solange der Steuersatz > 0 ist, wird ohnehin die
# EN16931-Kategorie "S" (Regelbesteuerung, unabhängig vom Satz) verwendet.
# TODO: an tatsächlich vorkommende UStTyp-Codes anpassen, sobald bekannt.
USTTYP_ZERO_RATE_CATEGORY_MAP = {
    'E': 'E',   # steuerbefreit
    '0': 'Z',   # 0%, aber steuerbar
}
USTTYP_ZERO_RATE_DEFAULT = 'E'

# --- Dieselverbrauchs-Statistik ------------------------------------------
#
# Die Statistik kommt direkt aus einem bestehenden Access-Bericht (Access
# bleibt alleinige Quelle der Wahrheit). Access exportiert den Bericht für
# alle Kunden als eine große PDF-Datei; dieselstatistik.py teilt sie anhand
# einer je Kunde unsichtbar (weiße Schrift) eingebetteten Markierung in
# Einzel-PDFs auf und versendet sie per E-Mail. Siehe README für das
# genaue Format der Markierung.

# Vom Access-Bericht exportierte Gesamt-PDF (ein Kunde je Abschnitt/Seite).
DIESEL_REPORT_PDF = "C:\\Mischabrechnung\\Dieselstatistik\\Bericht.pdf"

# Verzeichnis für die aufgeteilten Einzel-PDFs vor dem Versand.
DIESEL_VERSAND_DIR = "C:\\Mischabrechnung\\Dieselstatistik\\Versenden"

# Archiv der versendeten Einzel-PDFs (Unterordner je Jahr).
DIESEL_ABLAGE_DIR = "C:\\Mischabrechnung\\Dieselstatistik\\Ablage"

# E-Mail-Vorlagen für den Dieselstatistik-Versand (eigene Texte, getrennt
# von den Rechnungs-Vorlagen oben - gleiche Platzhalter {anrede}/{vorname},
# zusätzlich {jahr}).
DIESEL_EMAIL_DU = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Du.txt"
DIESEL_EMAIL_SIE = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Sie.txt"
DIESEL_EMAIL_FIRMA = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Sie.txt"
DIESEL_EMAIL_DU_HTML = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Du.html"
DIESEL_EMAIL_SIE_HTML = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Sie.html"
DIESEL_EMAIL_FIRMA_HTML = "C:\\Mischabrechnung\\Dieselstatistik\\Vorlage-Diesel-Sie.html"

