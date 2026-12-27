"""Synthetic PDFs covering intake text, tables, scans and mixed sources."""
import io
import shutil
import unittest
from unittest.mock import patch
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook, load_workbook
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from modules.universal_intake import (
    DOLPHIN_HEADERS, collect_intake, export_dolphin_template,
)


def pdf_bytes(pages):
    """Create searchable text/ruled tables without an external service."""
    writer = PdfWriter()
    for page_commands in pages:
        page = writer.add_blank_page(width=650, height=850)
        font = DictionaryObject({
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        })
        page[NameObject("/Resources")] = DictionaryObject({
            NameObject("/Font"): DictionaryObject({NameObject("/F1"): font}),
        })
        stream = DecodedStreamObject()
        stream.set_data("\n".join(page_commands).encode("ascii"))
        page[NameObject("/Contents")] = writer._add_object(stream)
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def text_at(x, y, text, size=13):
    text = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    return f"BT /F1 {size} Tf 1 0 0 1 {x} {y} Tm ({text}) Tj ET"


def form(name, passport):
    labels = [
        "PASSENGER FORM",
        f"Name: {name}",
        f"Passport No: {passport}",
        "DOB: 01/01/1990",
        "Start Date: 10/01/2027",
        "End Date: 24/01/2027",
        "Country: India",
        "Email: synthetic@example.com",
    ]
    return [text_at(40, 800 - i * 35, line) for i, line in enumerate(labels)]


def table():
    xs = [35, 210, 335, 450, 610]
    ys = [805, 760, 715, 670]
    commands = ["0.7 w"]
    for x in xs:
        commands.append(f"{x} {ys[-1]} m {x} {ys[0]} l S")
    for y in ys:
        commands.append(f"{xs[0]} {y} m {xs[-1]} {y} l S")
    for i, row in enumerate([
        ["Name", "Passport No", "DOB", "Mobile"],
        ["MR Synthetic Alpha", "A1234567", "01/01/1990", "0123456789"],
        ["MS Synthetic Beta", "B1234567", "02/02/1991", "0234567890"],
    ]):
        for j, val in enumerate(row):
            commands.append(text_at(xs[j]+6, ys[i]-28, val))
    return commands


def spreadsheet_bytes():
    wb = Workbook()
    s = wb.active
    s.append(["Name", "Passport No", "DOB"])
    s.append(["Mr Synthetic Excel", "X1234567", "03/03/1992"])
    data = io.BytesIO()
    wb.save(data)
    return data.getvalue()


def scanned_form():
    image = Image.new("RGB", (1500, 1900), "white")
    draw = ImageDraw.Draw(image)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 48)
    except OSError:
        font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 48)
    lines = [
        "PASSENGER FORM",
        "Name: MR SYNTHETIC GAMMA",
        "Passport No: C1234567",
        "DOB: 03/03/1992",
        "Start Date: 10/01/2027",
        "End Date: 24/01/2027",
        "Country: INDIA",
    ]
    for i, line in enumerate(lines):
        draw.text((75, 75+i*100), line, font=font, fill="black")
    out = io.BytesIO()
    image.save(out, format="PDF", resolution=180)
    return out.getvalue()


class TestPDFIntake(unittest.TestCase):
    def test_multiple_pdfs_recurring_forms_and_mixed_excel(self):
        f1 = pdf_bytes([form("Mr Synthetic One", "D1234567"), form("Ms Synthetic Two", "E1234567")])
        f2 = pdf_bytes([form("Mr Synthetic Three", "F1234567")])
        df, issues = collect_intake([("first.pdf", f1), ("second.pdf", f2), ("input.xlsx", spreadsheet_bytes())])
        self.assertEqual(len(df), 4, issues.to_dict("records"))
        self.assertEqual(list(df.passport_number), ["D1234567", "E1234567", "F1234567", "X1234567"])
        self.assertEqual(df.iloc[1].source_file, "first.pdf")
        self.assertIn("Page 2", df.iloc[1].source_sheet_name)
        self.assertEqual(df.iloc[0].start_date, "10/01/2027")
        self.assertEqual(df.iloc[0].end_date, "24/01/2027")

    def test_ruled_table_not_double_parsed(self):
        data = pdf_bytes([table()])
        df, issues = collect_intake([("table.pdf", data)])
        self.assertEqual(len(df), 2, issues.to_dict("records"))
        self.assertEqual(list(df.passport_number), ["A1234567", "B1234567"])
        self.assertEqual(df.iloc[0].mobile_number, "0123456789")
        self.assertIn("Page 1", df.iloc[0].source_sheet_name)
        self.assertIn("Table", df.iloc[0].source_sheet_name)

    def test_unparsed_page_notice(self):
        data = pdf_bytes([form("Mr Synthetic One", "D1234567"), [text_at(40, 800, "An unrelated page with no labeled passenger information")]])
        df, issues = collect_intake([("mixed.pdf", data)])
        self.assertEqual(len(df), 1)
        self.assertTrue(any("Page 2" in r.source_sheet_name and "no recognizable" in r.issue for _, r in issues.iterrows()))

    @unittest.skipUnless(shutil.which("tesseract"), "Local Tesseract OCR unavailable")
    def test_scanned_page_local_ocr_and_draft_export(self):
        df, issues = collect_intake([("scan.pdf", scanned_form()), ("text.pdf", pdf_bytes([form("Ms Synthetic Text", "Y1234567")]))])
        self.assertEqual(len(df), 2, issues.to_dict("records"))
        self.assertEqual(df.iloc[0].passport_number, "C1234567")
        self.assertEqual(df.iloc[0].full_name, "SYNTHETIC GAMMA")
        self.assertIn("OCR", df.iloc[0].source_sheet_name)
        self.assertTrue(any("OCR" in row.issue and row.severity == "warning" for _, row in issues.iterrows()))
        template = Path("assets/dolphin-template.xlsx")
        data = export_dolphin_template(df, template)
        wb = load_workbook(io.BytesIO(data))
        ws = wb["Sheet1"]
        self.assertEqual([c.value for c in ws[1]], DOLPHIN_HEADERS)
        self.assertEqual(ws.max_column, 37)
        self.assertEqual(ws.max_row, 3)
        self.assertEqual(ws["C2"].value, "C1234567")

    def test_missing_ocr_engine_notice(self):
        with patch("modules.universal_intake.shutil.which", return_value=None):
            df, issues = collect_intake([("scan.pdf", scanned_form())])
        self.assertTrue(df.empty)
        self.assertTrue(any("unavailable" in text for text in issues.issue))


if __name__ == "__main__":
    unittest.main()
