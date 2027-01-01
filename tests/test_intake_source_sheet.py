"""Optional source sheet exports across Universal Passenger Intake and AG."""
import io
from pathlib import Path
import unittest
from unittest.mock import patch
import zipfile

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from modules.assistant_dialog import advance, new_task, _source_sheet_choice
from modules.assistant_ui import quick_choices
from modules.universal_intake import (
    DOLPHIN_HEADERS, collect_intake, export_dolphin_template, export_global_csv,
)

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "assets" / "dolphin-template.xlsx"
PIN_MASTER = ROOT / "pin_master.xlsx"
SOURCE = "SOURCE SHEET NAME"


def workbook_bytes(sheets=(("Group Alpha", "A1234567"), ("Group Beta", "B1234567"))):
    book = Workbook()
    book.remove(book.active)
    for sheet, passport in sheets:
        ws = book.create_sheet(sheet)
        ws.append(["Name", "Passport No", "DOB", "Gender", "Start Date", "End Date", "Address"])
        ws.append([f"MR TEST {passport}", passport, "01/01/1990", "M",
                   "01/03/2027", "06/03/2027", "42 Fictional Road Mumbai 400059 India"])
    output = io.BytesIO()
    book.save(output)
    return output.getvalue()


def sheet(payload):
    return load_workbook(io.BytesIO(payload)).active


def csv_df(payload):
    return pd.read_csv(io.BytesIO(payload), dtype=str, keep_default_na=False)


def output(result, name):
    return next(v["data"] for v in result["outputs"] if v["name"] == name)


class IntakeSourceSheetTests(unittest.TestCase):
    def setUp(self):
        self.data = [("test.xlsx", workbook_bytes())]
        self.records, self.issues = collect_intake(self.data, pin_master_path=PIN_MASTER)
        self.model = patch("modules.assistant_dialog._model_route",
                           side_effect=lambda command, deterministic: deterministic)
        self.model.start()
        self.addCleanup(self.model.stop)

    def assert_source(self, wb_sheet, names=("Group Alpha", "Group Beta")):
        self.assertEqual([c.value for c in wb_sheet[1]][:37], DOLPHIN_HEADERS)
        self.assertEqual(wb_sheet.max_column, 38)
        self.assertEqual(wb_sheet["AL1"].value, SOURCE)
        self.assertEqual([wb_sheet.cell(row, 38).value for row in range(2, len(names) + 2)], list(names))
        self.assertEqual(wb_sheet.sheet_view.selection[0].activeCell, "A1")

    def test_default_and_enabled_dolphin(self):
        self.assertEqual(sheet(export_dolphin_template(self.records, TEMPLATE)).max_column, 37)
        self.assert_source(sheet(export_dolphin_template(self.records, TEMPLATE, include_source_sheet=True)))

    def test_default_and_enabled_global(self):
        baseline = csv_df(export_global_csv(self.records))
        self.assertNotIn(SOURCE, baseline.columns)
        selected = csv_df(export_global_csv(self.records, include_source_sheet=True))
        self.assertEqual(list(selected.columns), list(baseline.columns) + [SOURCE])
        self.assertEqual(selected[SOURCE].tolist(), ["Group Alpha", "Group Beta"])

    def test_source_sheet_text_not_executed_as_formula(self):
        records, _ = collect_intake([("formula.xlsx", workbook_bytes((("=1+2", "A1234567"),)))])
        ws = sheet(export_dolphin_template(records, TEMPLATE, include_source_sheet=True))
        self.assertEqual(ws["AL2"].value, "=1+2")
        self.assertEqual(ws["AL2"].data_type, "s")
        self.assertEqual(csv_df(export_global_csv(records, include_source_sheet=True))[SOURCE].tolist(), ["'=1+2"])

    def test_ag_include_option_in_initial_command(self):
        result = advance(new_task(), "Format passenger details to Dolphin portal Excel and include source sheet name", self.data)
        self.assert_source(sheet(output(result, "Dolphin_Group_Policy.xlsx")))

    def test_ag_toggles_existing_batch_without_reprocess(self):
        state = new_task()
        first = advance(state, "Format passenger details to Dolphin portal Excel", self.data)
        self.assertEqual(sheet(output(first, "Dolphin_Group_Policy.xlsx")).max_column, 37)
        self.assertIn(("Include source sheet name", "include source sheet name"), quick_choices(state, [first]))
        unchanged = state["records"].copy()
        result = advance(state, "include source sheet name")
        self.assert_source(sheet(output(result, "Dolphin_Group_Policy.xlsx")))
        self.assertTrue(state["records"].equals(unchanged))
        self.assertIn(("Exclude source sheet name", "exclude source sheet name"), quick_choices(state, [result]))
        result = advance(state, "exclude source sheet name")
        self.assertEqual(sheet(output(result, "Dolphin_Group_Policy.xlsx")).max_column, 37)

    def test_ag_preserves_setting_on_correction_append_and_portal_swap(self):
        state = new_task()
        advance(state, "Format passenger details to Dolphin portal Excel with source sheet name", self.data)
        result = advance(state, "Row 1 Name: CORRECTED TEST")
        self.assert_source(sheet(output(result, "Dolphin_Group_Policy.xlsx")))
        new_data = [("new.xlsx", workbook_bytes((("Group Gamma", "C1234567"),)))]
        result = advance(state, "add more passengers", new_data)
        self.assert_source(sheet(output(result, "Dolphin_Group_Policy.xlsx")), ("Group Alpha", "Group Beta", "Group Gamma"))
        self.assertEqual(sheet(output(result, "Dolphin_Group_Policy.xlsx"))["D2"].value, "CORRECTED TEST")
        result = advance(state, "Global")
        self.assertEqual(csv_df(output(result, "Global_Portal.csv"))[SOURCE].tolist(), ["Group Alpha", "Group Beta", "Group Gamma"])
        result = advance(state, "new batch")
        result = advance(state, "Format passenger details to Dolphin portal Excel", self.data)
        self.assertEqual(sheet(output(result, "Dolphin_Group_Policy.xlsx")).max_column, 37)

    def test_ag_batched_exports_include_source(self):
        for portal, ext, main in (("Dolphin Excel", "xlsx", "Dolphin_Group_Policy.xlsx"),
                                  ("Global CSV", "csv", "Global_Portal.csv")):
            result = advance(new_task(), f"Format passenger details to {portal} with source sheet name, batches of 1", self.data)
            with zipfile.ZipFile(io.BytesIO(output(result, "passenger_batches.zip"))) as archive:
                for i, source in enumerate(("Group Alpha", "Group Beta"), 1):
                    raw=archive.read(f"batch_{i:03d}.{ext}")
                    if ext=="xlsx":
                        self.assert_source(sheet(raw), (source,))
                    else:
                        self.assertEqual(csv_df(raw)[SOURCE].tolist(), [source])

    def test_explicit_choice_only(self):
        self.assertIs(_source_sheet_choice("without the source sheet name"), False)
        self.assertIs(_source_sheet_choice("do not include source sheet name"), False)
        self.assertIs(_source_sheet_choice("Source sheet name: yes"), True)
        self.assertIsNone(_source_sheet_choice("Name | Passport | Source Sheet Name"))

    def _open_intake(self):
        at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=60).run()
        at.button(key="navigation_intake").click().run()
        self.assertFalse(at.exception)
        self.assertFalse(at.checkbox(key="intake_include_source_sheet").value)
        return at

    def _actual_upload(self, at):
        uploader = at.get("file_uploader")[0]
        if not hasattr(uploader, "set_value"):
            self.skipTest("Streamlit version does not support testing file uploads")
        uploader.set_value([("test.xlsx", self.data[0][1],
                             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")])
        at.run()

    @staticmethod
    def _downloaded(dl, filename):
        matches = []
        for call in dl.call_args_list:
            name = call.kwargs.get("file_name", call.args[2] if len(call.args)>2 else None)
            if name == filename:
                matches.append(call.kwargs.get("data", call.args[1] if len(call.args)>1 else None))
        if not matches:
            raise AssertionError(f"No download generated for {filename}")
        return matches[-1]

    def test_ui_dolphin_checkbox_toggles_after_processing(self):
        at = self._open_intake()
        self._actual_upload(at)
        with patch("modules.intake_ui.collect_intake", wraps=collect_intake) as intake, \
                patch("streamlit.download_button", wraps=st.download_button) as dl:
            at.button(key="intake_process").click().run()
            self.assertFalse(at.exception)
            self.assertEqual(sheet(self._downloaded(dl,"Dolphin_Group_Policy.xlsx")).max_column, 37)
            at.checkbox(key="intake_include_source_sheet").check().run()
            self.assertFalse(at.exception)
            self.assert_source(sheet(self._downloaded(dl,"Dolphin_Group_Policy.xlsx")))
            at.checkbox(key="intake_include_source_sheet").uncheck().run()
            self.assertFalse(at.exception)
            self.assertEqual(sheet(self._downloaded(dl,"Dolphin_Group_Policy.xlsx")).max_column, 37)
            self.assertEqual(intake.call_count, 1)

    def test_ui_global_checkbox_toggles_after_processing(self):
        at = self._open_intake()
        at.radio(key="intake_portal").set_value("Global portal").run()
        self._actual_upload(at)
        with patch("modules.intake_ui.collect_intake", wraps=collect_intake) as intake, \
                patch("streamlit.download_button", wraps=st.download_button) as dl:
            at.button(key="intake_process").click().run()
            self.assertFalse(at.exception)
            self.assertNotIn(SOURCE,csv_df(self._downloaded(dl,"Global_Portal.csv")).columns)
            at.checkbox(key="intake_include_source_sheet").check().run()
            self.assertFalse(at.exception)
            self.assertEqual(csv_df(self._downloaded(dl,"Global_Portal.csv"))[SOURCE].tolist(), ["Group Alpha", "Group Beta"])
            self.assertEqual(intake.call_count,1)


if __name__ == "__main__":
    unittest.main()
