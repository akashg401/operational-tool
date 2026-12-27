"""Synthetic test data only."""
import io
import unittest
import zipfile
from datetime import date
from pathlib import Path

import pandas as pd
from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from modules.universal_intake import (DOLPHIN_FIELDS, DOLPHIN_HEADERS, collect_intake,
                                      export_dolphin_template, export_global_csv, validate_intake)


def workbook_bytes(sheets):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for sheet, matrix in sheets.items():
            pd.DataFrame(matrix).to_excel(w, sheet_name=sheet, header=False, index=False)
    return b.getvalue()


def template_bytes():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(DOLPHIN_HEADERS)
    ws.append(["SAMPLE SHOULD NEVER SURVIVE"] * 37)
    ws["A1"].font = Font(bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="123456")
    ws["A2"].number_format = "dd/mm/yyyy"
    ws.column_dimensions["A"].width = 24
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def payload(name="MR Alpha Test", passport="A1234567"):
    return ["10/01/2027", "24/01/2027", passport, name, "01/01/1990", "0123456789", "000009999"]


HEAD = ["Start Date", "End Date", "Passport No", "Name as per passport", "DOB", "Mobile", "Account Number"]


class UniversalIntakeTests(unittest.TestCase):
    def test_multiple_files_and_sheets_keep_provenance(self):
        f1 = workbook_bytes({"Group": [["Preamble"], HEAD, payload()], "Individual": [HEAD, payload("MS Beta Test", "B1234567")]})
        f2 = workbook_bytes({"Other": [HEAD, payload("MR Gamma Test", "C1234567")]})
        df, issues = collect_intake([("first.xlsx", f1), ("second.xlsx", f2)])
        self.assertEqual(len(df), 3)
        self.assertEqual(df.iloc[0]["source_row"], "3")
        self.assertEqual(df.iloc[0]["source_sheet_name"], "Group")
        self.assertEqual(df.iloc[0]["mobile_number"], "0123456789")
        self.assertEqual(df.iloc[0]["account_number"], "000009999")
        self.assertEqual(df.iloc[1]["gender"], "FEMALE")
        self.assertEqual(df.iloc[2]["source_file"], "second.xlsx")

    def test_docx_and_email(self):
        doc = Document()
        tab = doc.add_table(rows=0, cols=2)
        for label, value in [("Name", "Mrs Delta Test"), ("Passport Number", "D1234567"), ("DOB", "01/02/1990")]:
            cells = tab.add_row().cells
            cells[0].text, cells[1].text = label, value
        doc.add_paragraph("PAX - 2")
        doc.add_paragraph("Name: Mr Epsilon Test")
        doc.add_paragraph("Passport No: E1234567")
        raw = io.BytesIO()
        doc.save(raw)
        text = "Pax - 1\nName: MR Zeta Test\nPassport No: Z1234567\nTravel Start Date: 10 JAN 27 - 24 JAN 27\nDestination: Nepal\nCountry of residence: India\nAddress And Pin Code: Test Street 110001"
        df, issues = collect_intake([("intake.docx", raw.getvalue())], text)
        self.assertEqual(len(df), 3)
        self.assertEqual(df.iloc[2]["start_date"], "10/01/2027")
        self.assertEqual(df.iloc[2]["end_date"], "24/01/2027")
        self.assertEqual(df.iloc[2]["country"], "INDIA")
        self.assertEqual(df.iloc[2]["pincode"], "110001")
        self.assertIn("Destination: Nepal", df.iloc[2]["remarks"])

    def test_markdown_and_numbered_vertical(self):
        text = "| Name | Passport No | Email |\n|---|---|---|\n| MR Tau Test | T1234567 | test@example.com |"
        df, _ = collect_intake(pasted_text=text)
        self.assertEqual(df.iloc[0]["passport_number"], "T1234567")
        matrix = [[1, "Name", "MS Vertical Test"], [2, "Passport Number", "V1234567"]]
        df, _ = collect_intake([("vertical.xlsx", workbook_bytes({"Sheet1": matrix}))])
        self.assertEqual(df.iloc[0]["passport_number"], "V1234567")

    def test_duplicates_conflicts_and_separate_trips(self):
        p = payload()
        other_trip = p.copy()
        other_trip[0] = "11/01/2027"
        conflict = p.copy()
        conflict[4] = "02/02/1990"
        data = workbook_bytes({"One": [HEAD, p, p, other_trip, conflict]})
        df, issues = collect_intake([("same.xlsx", data)])
        self.assertEqual(len(df), 3)
        self.assertEqual(sum(issues.issue.str.startswith("Exact duplicate")), 1)
        self.assertEqual(sum(issues.issue.str.startswith("Conflicting records")), 2)

    def test_blank_and_unmapped_input(self):
        df, issues = collect_intake(pasted_text="greetings, see attached")
        self.assertTrue(df.empty)
        self.assertTrue((issues.field == "input").any())
        df, _ = collect_intake(pasted_text="Name: Example Name\nPassport No: A1234567")
        self.assertEqual(df.iloc[0]["gender"], "")
        self.assertEqual(df.iloc[0]["start_date"], "")
        self.assertTrue((validate_intake(df).field == "start_date").any())

    def test_year_boundary_and_explicit_defaults(self):
        text = "Name: Mr Example\nPassport No: X1234567\nTravel Dates: 29 Dec to 4 Jan"
        df, issues = collect_intake(pasted_text=text, defaults={"cr_reference": "TEST-CR"})
        self.assertEqual(df.iloc[0]["start_date"], f"29/12/{date.today().year}")
        self.assertEqual(df.iloc[0]["end_date"], f"04/01/{date.today().year+1}")
        self.assertEqual(df.iloc[0]["cr_reference"], "TEST-CR")

    def test_template_exact_headers_styles_shared_strings_and_no_samples(self):
        df, _ = collect_intake([("one.xlsx", workbook_bytes({"One": [HEAD, payload()]}))])
        df.loc[0, "remarks"] = "=1+1"
        data = export_dolphin_template(df, template_bytes())
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            self.assertIn("xl/sharedStrings.xml", archive.namelist())
            self.assertNotIn(b"SAMPLE SHOULD NEVER SURVIVE", archive.read("xl/sharedStrings.xml"))
        wb = load_workbook(io.BytesIO(data))
        ws = wb["Sheet1"]
        self.assertEqual(wb.sheetnames, ["Sheet1"])
        self.assertEqual(ws.max_column, 37)
        self.assertEqual(ws.max_row, 2)
        self.assertEqual([c.value for c in ws[1]], DOLPHIN_HEADERS)
        self.assertEqual(ws["A1"].font.bold, True)
        self.assertEqual(ws.column_dimensions["A"].width, 24)
        self.assertEqual(ws["A2"].number_format, "dd/mm/yyyy")
        self.assertEqual(ws.cell(2, DOLPHIN_FIELDS.index("account_number")+1).value, "000009999")
        self.assertEqual(ws["Q2"].data_type, "s")
        self.assertEqual(ws["Q2"].value, "=1+1")

    def test_real_sanitized_template_if_present(self):
        path = Path("assets/dolphin-template.xlsx")
        if not path.exists():
            self.skipTest("template provided separately")
        df, _ = collect_intake([("one.xlsx", workbook_bytes({"One": [HEAD, payload()]}))])
        wb = load_workbook(io.BytesIO(export_dolphin_template(df, path)))
        self.assertEqual(wb["Sheet1"].max_column, 37)
        self.assertEqual(wb["Sheet1"].max_row, 2)

    def test_global_csv_guards_formula(self):
        df, _ = collect_intake(pasted_text="Name: Mr Alpha\nPassport No: X1234567\nAddress: =1+1")
        self.assertIn(b"'=1+1", export_global_csv(df))


if __name__ == "__main__":
    unittest.main()
