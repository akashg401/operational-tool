"""Portal formatter regression tests: synthetic multi-sheet workbooks only."""
import io
from pathlib import Path
import unittest
from unittest.mock import patch

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from modules.pax.normalizer import normalize_date
from modules.universal_intake import DOLPHIN_HEADERS, collect_intake, export_dolphin_template

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "assets" / "dolphin-template.xlsx"
MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def synthetic_workbook():
    workbook = Workbook()
    headers = ["Name", "Passport Number", "Start Date", "End Date", "DOB", "Gender",
               "Address", "Pincode", "City", "District", "State", "Country"]
    for i, title in enumerate(("Group A", "Individual B")):
        sheet = workbook.active if i == 0 else workbook.create_sheet()
        sheet.title = title
        sheet.append(headers)
        sheet.append(["MR SYNTHETIC TEST", f"A123456{i}", "'05-01-2027' '",
                      "‘15-01-2027’", '"01/02/1990"', "MALE", "Test Street",
                      "400059", "Mumbai", "Mumbai", "Maharashtra", "India"])
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


class FormatterDateSourceTests(unittest.TestCase):
    def check_dolphin(self, data, source_names=()):
        sheet = load_workbook(io.BytesIO(data)).active
        self.assertEqual([cell.value for cell in sheet[1]], DOLPHIN_HEADERS +
                         (["SOURCE SHEET NAME"] if source_names else []))
        for row in sheet.iter_rows(min_row=2):
            for col, expected in ((0, "05/01/2027"), (1, "15/01/2027"), (5, "01/02/1990")):
                self.assertEqual(row[col].value, expected)
                self.assertFalse(row[col].quotePrefix)
        if source_names:
            self.assertEqual([sheet.cell(r, 38).value for r in range(2, sheet.max_row + 1)],
                             list(source_names))

    def test_date_wrappers(self):
        for value in ("'05-01-2027", "'05-01-2027' '", "‘05/01/2027’",
                      '"05.01.2027"', "05-01-2027", "2027-01-05"):
            with self.subTest(value=value):
                self.assertEqual(normalize_date(value), "05/01/2027")

    def test_intake_and_template_export(self):
        records, issues = collect_intake([("synthetic.xlsx", synthetic_workbook())])
        self.assertEqual(len(records), 2)
        self.assertEqual(records["start_date"].tolist(), ["05/01/2027"] * 2)
        self.check_dolphin(export_dolphin_template(records, TEMPLATE))
        self.check_dolphin(export_dolphin_template(records, TEMPLATE, include_source_sheet=True),
                           ("Group A", "Individual B"))

    def test_template_export_cleans_reviewed_date_values(self):
        records, _ = collect_intake([("synthetic.xlsx", synthetic_workbook())])
        records["start_date"] = "'05-01-2027' '"
        self.check_dolphin(export_dolphin_template(records, TEMPLATE))

    def test_ag_direct_action_and_global_csv(self):
        from modules.assistant_actions import execute_action
        inputs = [("synthetic.xlsx", synthetic_workbook())]
        result = execute_action("intake", inputs, options={"portal": "Dolphin portal"})
        self.check_dolphin(result["outputs"][0]["data"])
        result = execute_action("intake", inputs, options={"portal": "Global portal"})
        csv = pd.read_csv(io.BytesIO(result["outputs"][0]["data"]), dtype=str)
        for col, expected in (("Commence Date", "05/01/2027"),
                              ("End Date", "15/01/2027"),
                              ("Dob", "01/02/1990")):
            self.assertEqual(csv[col].tolist(), [expected] * 2)

    def test_manual_formatter_both_interfaces_with_reference_option(self):
        for mode in ("classic", "v2"):
            with self.subTest(mode=mode):
                at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=60)
                at.query_params["view"] = mode
                at.run()
                at.button(key="classic_home_csv" if mode == "classic" else "navigation_csv").click().run()
                self.assertFalse(at.exception)
                uploader = at.get("file_uploader")[0]
                if not hasattr(uploader, "set_value"):
                    self.skipTest("Streamlit version does not support testing file uploads")
                uploader.set_value(("synthetic.xlsx", synthetic_workbook(), MIME_XLSX))
                next(c for c in at.checkbox if c.label == "Split Into Batches").check()
                next(c for c in at.checkbox if c.label.startswith("Include Source Sheet Name")).check()
                at.run()
                next(n for n in at.number_input if n.label == "Batch Size").set_value(1)
                with patch("streamlit.download_button", wraps=st.download_button) as dl:
                    next(b for b in at.button if b.label == "Process File").click().run()
                self.assertFalse(at.exception, [e.message for e in at.exception])
                outputs = {}
                for call in dl.call_args_list:
                    filename = call.kwargs.get("file_name")
                    data = call.kwargs.get("data", call.args[1] if len(call.args) > 1 else None)
                    if filename and filename.endswith(".xlsx"):
                        outputs[filename] = data
                self.assertEqual(len(outputs), 3)
                self.check_dolphin(outputs["synthetic_FORMATTED.xlsx"], ("Group A", "Individual B"))
                self.check_dolphin(outputs["synthetic_BATCH_1_1_PAX.xlsx"], ("Group A",))
                self.check_dolphin(outputs["synthetic_BATCH_2_1_PAX.xlsx"], ("Individual B",))
                # Unchecking immediately invalidates the prior result; next export is 37 columns.
                next(c for c in at.checkbox if c.label.startswith("Include Source Sheet Name")).uncheck().run()
                with patch("streamlit.download_button", wraps=st.download_button) as dl:
                    next(b for b in at.button if b.label == "Process File").click().run()
                self.assertFalse(at.exception, [e.message for e in at.exception])
                full = [call for call in dl.call_args_list if call.kwargs.get("file_name") == "synthetic_FORMATTED.xlsx"][0]
                self.check_dolphin(full.args[1])


if __name__ == "__main__":
    unittest.main()
