#!/usr/bin/env python3
"""Erzeugt Beispiel-PDF-Rechnungen zum Testen des Extraktors."""

from pathlib import Path

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas

SAMPLES = [
    {
        "vendor": "Müller Bürobedarf GmbH",
        "address": "Industriestr. 12, 44263 Dortmund",
        "nr": "RE-2026-0417",
        "datum": "12.06.2026",
        "positionen": [("Kopierpapier A4, 10 Kartons", 249.00), ("Toner-Set schwarz", 189.90)],
    },
    {
        "vendor": "Weber IT-Service",
        "address": "Hauptstr. 88, 50667 Köln",
        "nr": "2026/0342",
        "datum": "18.06.2026",
        "positionen": [("Wartung Server Juni", 320.00), ("Backup-Lizenz (12 Monate)", 144.00)],
    },
    {
        "vendor": "Baustoffhandel Krause KG",
        "address": "Am Hafen 3, 28195 Bremen",
        "nr": "K-88123",
        "datum": "25.06.2026",
        "positionen": [("Zement 25kg, 40 Sack", 312.00), ("Lieferung", 45.00)],
    },
]


def build_pdf(sample: dict, out_path: Path):
    c = canvas.Canvas(str(out_path), pagesize=A4)
    _, height = A4
    y = height - 30 * mm

    c.setFont("Helvetica-Bold", 14)
    c.drawString(25 * mm, y, sample["vendor"])
    c.setFont("Helvetica", 9)
    c.drawString(25 * mm, y - 5 * mm, sample["address"])

    y -= 25 * mm
    c.setFont("Helvetica-Bold", 12)
    c.drawString(25 * mm, y, "Rechnung")
    c.setFont("Helvetica", 10)
    c.drawString(25 * mm, y - 7 * mm, f"Rechnungsnummer: {sample['nr']}")
    c.drawString(25 * mm, y - 13 * mm, f"Rechnungsdatum: {sample['datum']}")

    y -= 30 * mm
    netto = 0.0
    for text, preis in sample["positionen"]:
        c.drawString(25 * mm, y, text)
        c.drawRightString(180 * mm, y, f"{preis:,.2f} €".replace(",", "X").replace(".", ",").replace("X", "."))
        netto += preis
        y -= 6 * mm

    mwst = round(netto * 0.19, 2)
    brutto = round(netto + mwst, 2)

    def fmt(value: float) -> str:
        return f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    y -= 8 * mm
    c.line(120 * mm, y + 4 * mm, 180 * mm, y + 4 * mm)
    c.drawString(120 * mm, y, "Nettobetrag:")
    c.drawRightString(180 * mm, y, f"{fmt(netto)} €")
    y -= 6 * mm
    c.drawString(120 * mm, y, "MwSt. 19%:")
    c.drawRightString(180 * mm, y, f"{fmt(mwst)} €")
    y -= 6 * mm
    c.setFont("Helvetica-Bold", 10)
    c.drawString(120 * mm, y, "Gesamtbetrag:")
    c.drawRightString(180 * mm, y, f"{fmt(brutto)} €")

    c.save()


def main():
    out_dir = Path(__file__).parent / "beispiel_rechnungen"
    out_dir.mkdir(exist_ok=True)
    for i, sample in enumerate(SAMPLES, start=1):
        out_path = out_dir / f"rechnung_{i:02d}.pdf"
        build_pdf(sample, out_path)
        print(f"  ✓ {out_path.name} ({sample['vendor']})")
    print(f"\n{len(SAMPLES)} Beispielrechnungen in {out_dir}")


if __name__ == "__main__":
    main()
