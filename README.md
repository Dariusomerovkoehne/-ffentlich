# Rechnungs-Extraktor — PDF-Rechnungen automatisch in Excel

Ein Ordner voller PDF-Rechnungen wird mit einem Befehl zu einer sauberen Excel-Übersicht: Lieferant, Rechnungsnummer, Datum, Netto/MwSt/Brutto — inklusive Summenzeile, fertig für die Buchhaltung.

**Statt 2–3 Stunden Abtippen pro Woche: 10 Sekunden.**

## Demo ansehen

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt

python generate_samples.py        # erzeugt 3 Beispiel-Rechnungen
python extractor.py beispiel_rechnungen
open beispiel_rechnungen/rechnungsuebersicht.xlsx
```

## Eigene Rechnungen verarbeiten

```bash
python extractor.py /pfad/zu/ihren/rechnungen ausgabe.xlsx
```

## Was das Tool kann

- Erkennt Rechnungsnummer, Datum, Netto-, MwSt- und Bruttobetrag in deutschen und englischen Rechnungslayouts
- Deutsche (1.234,56) und internationale (1,234.56) Zahlenformate
- Formatierte Excel-Ausgabe mit Summenzeile
- Läuft komplett lokal — **keine Daten verlassen Ihren Rechner** (DSGVO-freundlich)

## Grenzen & Ausbau

Dies ist eine Demo mit Mustererkennung für gängige Layouts. Für den Produktiveinsatz passe ich das Tool an Ihre konkreten Rechnungen an — auf Wunsch auch mit:

- Erkennung gescannter Rechnungen (OCR)
- KI-gestützter Extraktion für beliebige Layouts
- DATEV-tauglichem CSV-Export für den Steuerberater
- Automatischer Überwachung eines E-Mail-Postfachs oder Ordners

**Kontakt:** d.omerovkoehne@gmail.com
