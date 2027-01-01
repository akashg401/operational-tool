"""Address regression tests using synthetic addresses and actual portal exports."""
import io
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from openpyxl import Workbook, load_workbook

from modules.assistant_dialog import advance, new_task
from modules.pax.address import strip_address_suffix
from modules.pax.pipeline import process_file
from modules.universal_intake import (
    DOLPHIN_FIELDS, DOLPHIN_HEADERS, collect_intake, export_dolphin_template,
    export_global_csv,
)

ROOT = Path(__file__).resolve().parents[1]
PIN_MASTER = ROOT / "pin_master.xlsx"
TEMPLATE = ROOT / "assets" / "dolphin-template.xlsx"
FULL_ADDRESS = "601-B, 6th Floor Example Tower, Marol,   Andheri East Mumbai Maharashtra 400059 India"
STREET_ADDRESS = "601-B, 6th Floor Example Tower, Marol, Andheri East"
LOCATION = {
    "pincode": "400059", "city": "MUMBAI", "district": "MUMBAI",
    "state": "MAHARASHTRA", "country": "INDIA",
}


def make_input():
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Mumbai"
    sheet.append(["Name", "Passport No", "DOB", "Gender", "Address"])
    sheet.append(["Synthetic Passenger", "A1234567", "01/01/1990", "Male", FULL_ADDRESS])
    sheet = workbook.create_sheet("Delhi")
    sheet.append(["Name", "Passport No", "DOB", "Gender", "Address"])
    sheet.append(["Second Passenger", "B1234567", "01/01/1990", "Female",
                  "Flat 5, Mumbai Road, City View, Pitampura New Delhi Delhi 110034 India"])
    raw = io.BytesIO()
    workbook.save(raw)
    return raw.getvalue()


class AddressSuffixTests(unittest.TestCase):
    def test_exact_user_regression(self):
        row = {"address_line_1": FULL_ADDRESS, **LOCATION}
        self.assertEqual(strip_address_suffix(row), STREET_ADDRESS)

    def test_known_location_with_labels_and_punctuation(self):
        row = {"address_line_1": "601-B/7, City Lights, City: Mumbai, State: Maharashtra, PIN CODE:400059, Country: India.", **LOCATION}
        self.assertEqual(strip_address_suffix(row), "601-B/7, City Lights")

    def test_preserves_location_inside_street_and_building(self):
        row = {"address_line_1": "Mumbai Road, Maharashtra Tower, City Lights, Indian Society Mumbai Maharashtra 400059 India", **LOCATION}
        self.assertEqual(strip_address_suffix(row),
                         "Mumbai Road, Maharashtra Tower, City Lights, Indian Society")

    def test_preserves_suffix_that_is_not_verified(self):
        row = {"address_line_1": "Mumbai Road Pune Maharashtra 411001 India",
               "city": "MUMBAI", "district": "MUMBAI", "state": "MAHARASHTRA",
               "pincode": "400059", "country": "INDIA"}
        self.assertEqual(strip_address_suffix(row), "Mumbai Road Pune Maharashtra 411001")

    def test_preserves_distinct_qualified_locality(self):
        row = {"address_line_1": "601-B, Navi Mumbai Maharashtra 400059 India", **LOCATION}
        self.assertEqual(strip_address_suffix(row), "601-B, Navi Mumbai")

    def test_missing_components_are_not_guessed(self):
        address = "601-B, City Lights Maharashtra 400059 India"
        self.assertEqual(strip_address_suffix({"address_line_1": address}), address)
        self.assertEqual(strip_address_suffix({"address_line_1": "Flat 4 Bengaluru Road", "city": "BENGALURU"}), "Flat 4 Bengaluru Road")
        self.assertEqual(strip_address_suffix({"address_line_1": "Flat 6, Bengaluru", "city": float("nan")}), "Flat 6, Bengaluru")

    def test_intake_export_keeps_raw_review_and_strips_actual_workbook(self):
        rows, _ = collect_intake([("input.xlsx", make_input())], pin_master_path=PIN_MASTER)
        self.assertEqual(rows.iloc[0]["address_line_1"], FULL_ADDRESS)
        sheet = load_workbook(io.BytesIO(export_dolphin_template(rows, TEMPLATE)))["Sheet1"]
        self.assertEqual(sheet["I2"].value, STREET_ADDRESS)
        self.assertEqual([sheet.cell(2, c).value for c in range(10, 15)],
                         ["400059", "MUMBAI", "MUMBAI", "MAHARASHTRA", "INDIA"])
        self.assertEqual(sheet["I3"].value, "Flat 5, Mumbai Road, City View, Pitampura")
        self.assertEqual(sheet.max_column, 37)
        self.assertEqual(sheet["C2"].value, "A1234567")
        csv_df = pd.read_csv(io.BytesIO(export_global_csv(rows)), dtype=str)
        self.assertEqual(csv_df.iloc[0]["Address"], STREET_ADDRESS)

    def test_classic_process_file_and_dolphin_workbook(self):
        export, _ = process_file(io.BytesIO(make_input()), pin_master_path=PIN_MASTER, portal_type="new")
        self.assertEqual(export.iloc[0]["Address*"], "601-B 6TH FLOOR EXAMPLE TOWER MAROL ANDHERI EAST")
        canonical = export.rename(columns=dict(zip(DOLPHIN_HEADERS, DOLPHIN_FIELDS)))
        sheet = load_workbook(io.BytesIO(export_dolphin_template(canonical, TEMPLATE)))["Sheet1"]
        self.assertEqual(sheet["I2"].value, "601-B 6TH FLOOR EXAMPLE TOWER MAROL ANDHERI EAST")
        self.assertEqual(sheet["I3"].value, "FLAT 5 MUMBAI ROAD CITY VIEW PITAMPURA")
        self.assertEqual([sheet.cell(2, c).value for c in range(10, 15)],
                         ["400059", "MUMBAI", "MUMBAI", "MAHARASHTRA", "INDIA"])

    def test_classic_global_portal_separates_address(self):
        export, _ = process_file(io.BytesIO(make_input()), pin_master_path=PIN_MASTER, portal_type="old")
        self.assertEqual(export.iloc[0]["Address"], "601-B 6TH FLOOR EXAMPLE TOWER MAROL ANDHERI EAST")
        self.assertEqual(export.iloc[0]["Pincode"], "400059")

    def test_live_chat_workflow_dolphin_workbook(self):
        with patch("modules.assistant_dialog._model_route",
                   side_effect=lambda command, deterministic: deterministic):
            result = advance(new_task(), "Format passenger details to Dolphin portal Excel",
                             [("input.xlsx", make_input())])
        sheet = load_workbook(io.BytesIO(result["outputs"][0]["data"]))["Sheet1"]
        self.assertEqual(sheet["I2"].value, STREET_ADDRESS)
        self.assertEqual(sheet["I3"].value, "Flat 5, Mumbai Road, City View, Pitampura")

    def test_common_address_arriving_during_active_chat(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Name", "Passport No", "DOB", "Gender"])
        sheet.append(["Synthetic Passenger", "A1234567", "01/01/1990", "Male"])
        raw = io.BytesIO()
        workbook.save(raw)
        state = new_task()
        with patch("modules.assistant_dialog._model_route",
                   side_effect=lambda command, deterministic: deterministic):
            advance(state, "Format passenger details to Dolphin portal Excel",
                    [("input.xlsx", raw.getvalue())])
            result = advance(state, "Address for all: " + FULL_ADDRESS)
        sheet = load_workbook(io.BytesIO(result["outputs"][0]["data"]))["Sheet1"]
        self.assertEqual(sheet["I2"].value, STREET_ADDRESS)
        self.assertEqual(sheet["J2"].value, "400059")


if __name__ == "__main__":
    unittest.main()
