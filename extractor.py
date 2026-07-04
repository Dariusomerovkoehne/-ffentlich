#!/usr/bin/env python3
"""Rechnungs-Extraktor: liest PDF-Rechnungen aus einem Ordner und
erstellt eine Excel-Übersicht mit Rechnungsnummer, Datum, Lieferant und Beträgen.

Verwendung:
    python extractor.py <ordner-mit-pdfs> [ausgabe.xlsx]
"""

import re
import sys
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DATE_PATTERNS = [
    (r"(\d{1,2})\.(\d{1,2})\.(\d{4})", "%d.%m.%Y"),
    (r"(\d{4})-(\d{2})-(\d{2})", "%Y-%m-%d"),
]

FIELD_PATTERNS = {
    "rechnungsnummer": re.compile(
        r"(?:Rechnungs?(?:-?\s?(?:Nr|Nummer)\.?)|Invoice\s+(?:No|Number)\.?)\s*:?\s*([A-Za-z0-9\-/]+)",
        re.IGNORECASE,
    ),
    "datum": re.compile(
        r"(?:Rechnungsdatum|Datum|Invoice\s+Date|Date)\s*:?\s*(\d{1,2}\.\d{1,2}\.\d{4}|\d{4}-\d{2}-\d{2})",
        re.IGNORECASE,
    ),
    "netto": re.compile(
        r"(?:Netto(?:betrag|summe)?|Zwischensumme|Subtotal)\s*:?\s*([\d.,]+)\s*(?:€|EUR)?",
        re.IGNORECASE,
    ),
    "mwst": re.compile(
        r"(?:MwSt\.?|USt\.?|Umsatzsteuer|VAT|Mehrwertsteuer)[^\n€]*?([\d.,]+)\s*(?:€|EUR)?\s*$",
        re.IGNORECASE | re.MULTILINE,
    ),
    "brutto": re.compile(
        r"(?:Gesamt(?:betrag|summe)?|Rechnungsbetrag|Total|Endbetrag)\s*:?\s*([\d.,]+)\s*(?:€|EUR)?",
        re.IGNORECASE,
    ),
}


def parse_amount(raw: str):
    """'1.234,56' oder '1,234.56' → float."""
    raw = raw.strip()
    if not raw:
        return None
    if "," in raw and "." in raw:
        if raw.rfind(",") > raw.rfind("."):
            raw = raw.replace(".", "").replace(",", ".")
        else:
            raw = raw.replace(",", "")
    elif "," in raw:
        raw = raw.replace(",", ".")
    try:
        return round(float(raw), 2)
    except ValueError:
        return None


def parse_date(raw: str):
    for pattern, fmt in DATE_PATTERNS:
        if re.fullmatch(pattern, raw):
            try:
                return datetime.strptime(raw, fmt).date()
            except ValueError:
                pass
    return None


def guess_vendor(text: str) -> str:
    """Erster nicht-leerer Textblock oben im Dokument ist meist der Absender."""
    for line in text.splitlines():
        line = line.strip()
        if line and not re.match(r"(?i)^(rechnung|invoice)", line):
            return line[:80]
    return ""


def extract_invoice(pdf_path: Path) -> dict:
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)

    row = {"datei": pdf_path.name, "lieferant": guess_vendor(text)}
    for field, pattern in FIELD_PATTERNS.items():
        match = pattern.search(text)
        row[field] = match.group(1).strip() if match else None

    row["datum"] = parse_date(row["datum"]) if row["datum"] else None
    for amount_field in ("netto", "mwst", "brutto"):
        if row[amount_field]:
            row[amount_field] = parse_amount(row[amount_field])
    return row


HEADERS = ["Datei", "Lieferant", "Rechnungsnr.", "Datum", "Netto €", "MwSt €", "Brutto €"]
KEYS = ["datei", "lieferant", "rechnungsnummer", "datum", "netto", "mwst", "brutto"]


def write_excel(rows: list, out_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Rechnungen"

    header_fill = PatternFill("solid", fgColor="1F4E79")
    for col, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    for row_idx, row in enumerate(rows, start=2):
        for col, key in enumerate(KEYS, start=1):
            cell = ws.cell(row=row_idx, column=col, value=row.get(key))
            if key == "datum" and row.get(key):
                cell.number_format = "DD.MM.YYYY"
            if key in ("netto", "mwst", "brutto"):
                cell.number_format = "#,##0.00"

    total_row = len(rows) + 2
    ws.cell(row=total_row, column=4, value="Summe:").font = Font(bold=True)
    for col in (5, 6, 7):
        letter = get_column_letter(col)
        cell = ws.cell(row=total_row, column=col, value=f"=SUM({letter}2:{letter}{total_row - 1})")
        cell.font = Font(bold=True)
        cell.number_format = "#,##0.00"

    for col in range(1, len(HEADERS) + 1):
        width = max(
            len(str(ws.cell(row=r, column=col).value or "")) for r in range(1, total_row + 1)
        )
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 2, 12), 40)

    ws.freeze_panes = "A2"
    wb.save(out_path)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    folder = Path(sys.argv[1])
    out_path = Path(sys.argv[2]) if len(sys.argv) > 2 else folder / "rechnungsuebersicht.xlsx"

    pdfs = sorted(folder.glob("*.pdf"))
    if not pdfs:
        print(f"Keine PDFs in {folder} gefunden.")
        sys.exit(1)

    rows = []
    for pdf_path in pdfs:
        try:
            row = extract_invoice(pdf_path)
            rows.append(row)
            print(f"  ✓ {pdf_path.name}: {row['rechnungsnummer'] or '?'} · {row['brutto'] or '?'} €")
        except Exception as exc:
            print(f"  ✗ {pdf_path.name}: {exc}")
            rows.append({"datei": pdf_path.name})

    write_excel(rows, out_path)
    print(f"\n{len(rows)} Rechnungen verarbeitet → {out_path}")


if __name__ == "__main__":
    main()
