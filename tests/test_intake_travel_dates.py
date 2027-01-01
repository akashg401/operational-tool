"""Regression coverage for Universal Passenger Intake date extraction and export."""
import io
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel
from streamlit.testing.v1 import AppTest

from modules.assistant_actions import execute_action
from modules.universal_intake import collect_intake, map_intake_header

ROOT = Path(__file__).resolve().parents[1]
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def payload(epoch=WINDOWS_EPOCH):
    wb = Workbook()
    wb.epoch = epoch
    ws = wb.active
    ws.title = "Different formats"
    ws.append(["Name", "Passport No", "Travel Date From (DD-MMM-YYYY)", "Travel Date To DD-MM-YY"])
    ws.append(["MR FIRST TEST", "A1234567", to_excel(datetime(2027, 1, 5), epoch), "15-JAN-2027"])
    ws.append(["MS SECOND TEST", "B1234567", date(2027, 1, 6), "'16-01-2027'"])
    ws = wb.create_sheet("Explicit preamble")
    ws.append(["Travel Start Date", "05/01/2027"])
    ws.append(["Travel End Date", "15/01/2027"])
    ws.append(["Name", "Passport No", "Travel Date From", "Travel Date To"])
    ws.append(["MR THIRD TEST", "C1234567", "", ""])
    ws.append(["MS FOURTH TEST", "D1234567", "07/01/2027", "17/01/2027"])
    ws = wb.create_sheet("Merged dates")
    ws.append(["Name", "Passport No", "Travel Date From", "Travel Date To"])
    ws.append(["MR FIFTH TEST", "E1234567", "05/01/2027", "15/01/2027"])
    ws.append(["MS SIXTH TEST", "F1234567"])
    ws.append(["MR SEVENTH TEST", "G1234567"])
    ws.merge_cells("C2:C3")
    ws.merge_cells("D2:D3")
    ws = wb.create_sheet("Range column")
    ws.append(["Name", "Passport No", "Travel Date"])
    ws.append(["MR EIGHTH TEST", "H1234567", "05/01/2027-15/01/2027"])
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


class IntakeTravelDates(unittest.TestCase):
    def assert_dates(self, records):
        self.assertEqual(records.start_date.tolist(), ["05/01/2027", "06/01/2027",
                         "05/01/2027", "07/01/2027", "05/01/2027", "05/01/2027", "", "05/01/2027"])
        self.assertEqual(records.end_date.tolist(), ["15/01/2027", "16/01/2027",
                         "15/01/2027", "17/01/2027", "15/01/2027", "15/01/2027", "", "15/01/2027"])

    def assert_download(self, data):
        sheet = load_workbook(io.BytesIO(data)).active
        self.assertEqual(sheet.max_column, 37)
        self.assertEqual(sheet["A2"].value, "05/01/2027")
        self.assertEqual(sheet["B2"].value, "15/01/2027")
        self.assertEqual(sheet["A8"].value, None)
        self.assertEqual(sheet["B8"].value, None)

    def test_sheet_date_formats(self):
        for epoch in (WINDOWS_EPOCH, MAC_EPOCH):
            with self.subTest(epoch=epoch):
                records, issues = collect_intake([("synthetic.xlsx", payload(epoch))])
                self.assert_dates(records)
                self.assertTrue(issues.issue.str.contains("Passenger trip dates differ").any())
                self.assertTrue(issues.issue.str.contains("explicitly merged").any())

    def test_pasted_compact_range_and_missing(self):
        records, _ = collect_intake(pasted_text="Name: MR SYNTH TEST\nPassport No: Z1234567\nTravel Date: 05-01-2027-15-01-2027")
        self.assertEqual(records.start_date.tolist(), ["05/01/2027"])
        self.assertEqual(records.end_date.tolist(), ["15/01/2027"])
        records, _ = collect_intake(pasted_text="Name: MR SYNTH TEST\nPassport No: Z1234567\nPassport Issue Date: 05/01/2020\nPassport Expiry Date: 05/01/2030")
        self.assertEqual(records.start_date.tolist(), [""])
        self.assertEqual(records.end_date.tolist(), [""])

    def test_repeated_header_does_not_inherit_first_group_dates(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["Travel Start Date", "05/01/2027"])
        ws.append(["Travel End Date", "15/01/2027"])
        header = ["Name", "Passport No", "Travel Date From", "Travel Date To"]
        ws.append(header)
        ws.append(["MR FIRST TEST", "A1234567", "", ""])
        ws.append(header)
        ws.append(["MR SECOND TEST", "B1234567", "", ""])
        raw = io.BytesIO()
        wb.save(raw)
        records, _ = collect_intake([("groups.xlsx", raw.getvalue())])
        self.assertEqual(records.start_date.tolist(), ["05/01/2027", ""])
        self.assertEqual(records.end_date.tolist(), ["15/01/2027", ""])

    def test_ag_direct_action(self):
        result = execute_action("intake", [("synthetic.xlsx", payload())], options={"portal": "Dolphin portal"})
        self.assert_dates(result["records"])
        self.assert_download(result["outputs"][0]["data"])

    def test_universal_ui_download(self):
        at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=60).run()
        at.button(key="navigation_intake").click().run()
        self.assertFalse(at.exception)
        uploader = at.get("file_uploader")[0]
        if not hasattr(uploader, "set_value"):
            self.skipTest("Streamlit version does not support test file uploads")
        uploader.set_value([("synthetic.xlsx", payload(), MIME)]).run()
        with patch("streamlit.download_button", wraps=st.download_button) as downloads:
            at.button(key="intake_process").click().run()
        self.assertFalse(at.exception, [e.message for e in at.exception])
        self.assert_dates(at.session_state["intake_result"]["records"])
        result = next(call for call in downloads.call_args_list if call.args[2] == "Dolphin_Group_Policy.xlsx")
        self.assert_download(result.args[1])
        # Both reported issues must remain fixed in the same actual download.
        with patch("streamlit.download_button", wraps=st.download_button) as downloads:
            at.checkbox(key="intake_include_source_sheet").check().run()
        self.assertFalse(at.exception)
        result = next(call for call in downloads.call_args_list if call.args[2] == "Dolphin_Group_Policy.xlsx")
        sheet = load_workbook(io.BytesIO(result.args[1])).active
        self.assertEqual(sheet.max_column, 38)
        self.assertEqual(sheet["AL1"].value, "SOURCE SHEET NAME")
        self.assertEqual(sheet["AL2"].value, "Different formats")
        self.assertEqual(sheet["A2"].value, "05/01/2027")
        self.assertEqual(sheet["B2"].value, "15/01/2027")
        self.assertFalse(sheet["A2"].quotePrefix)
        self.assertEqual(sheet["AL8"].value, "Merged dates")
        self.assertIsNone(sheet["A8"].value)
        self.assertIsNone(sheet["B8"].value)
        self.assertEqual(sheet.sheet_view.selection[0].activeCell, "A1")

    def test_ui_shared_dates_fill_only_missing(self):
        at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=60).run()
        at.button(key="navigation_intake").click().run()
        at.text_area(key="intake_pasted").set_value("Name: MR SYNTH TEST\nPassport No: Z1234567\nStart Date: 06/01/2027")
        at.date_input(key="intake_start").set_value(date(2027, 1, 5))
        at.date_input(key="intake_end").set_value(date(2027, 1, 15))
        at.run()
        at.button(key="intake_process").click().run()
        self.assertFalse(at.exception)
        records = at.session_state["intake_result"]["records"]
        self.assertEqual(records.start_date.tolist(), ["06/01/2027"])
        self.assertEqual(records.end_date.tolist(), ["15/01/2027"])


if __name__ == "__main__":
    unittest.main()
