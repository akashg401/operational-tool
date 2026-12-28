"""AG chat + shared downloader regression: synthetic workbook rows, no HTTP calls."""
import io
import unittest
from unittest.mock import patch
import zipfile

from openpyxl import Workbook
from pypdf import PdfWriter

from modules.assistant_dialog import advance, new_task
from modules.policy_downloader import get_download_summary, read_policy_links


def policy_workbook(rows, new=False, include_premium=True, preamble=False):
    book = Workbook()
    sheet = book.active
    sheet.title = "Assistance Programme Details" if new else "Policy Details"
    if preamble:
        sheet.append(["Synthetic policy report"])
    headers = ["Assistance Programme Number" if new else "Policy Number",
               "Traveller Name", "Assistance Programme Path" if new else "Policy Path",
               "Passport", "Hub Name"]
    if include_premium:
        headers.append("Assistance Programme Amount" if new else "Policy Amount")
    sheet.append(headers)
    header_row = sheet.max_row
    for row_num, (policy, name, premium, url, hub) in enumerate(rows, header_row + 1):
        values = [policy, name, "Open", "TEST", hub]
        if include_premium:
            values.append(premium)
        sheet.append(values)
        if url:
            sheet.cell(row_num, 3).hyperlink = "https://example.invalid/synthetic.pdf"
    # Formatting or blank trailing rows must not be counted as policies.
    sheet.cell(sheet.max_row + 3, 1).number_format = "@"
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def fake_worker(record, filepath, *_):
    """Only replace the network step; real downloader constructs/tests the ZIP."""
    writer = PdfWriter()
    writer.add_blank_page(width=100, height=100)
    with filepath.open("wb") as output:
        writer.write(output)
    return True, ""


class PolicyDownloadSummaryTests(unittest.TestCase):
    def setUp(self):
        self.state = new_task()
        self.model = patch("modules.assistant_dialog._model_route",
                           side_effect=lambda command, deterministic: deterministic)
        self.network = patch("modules.policy_downloader._download_one", side_effect=fake_worker)
        self.model.start()
        self.worker = self.network.start()
        self.addCleanup(self.model.stop)
        self.addCleanup(self.network.stop)

    def say(self, text, files=()):
        return advance(self.state, text, files)

    @staticmethod
    def zip_output(result):
        return next(item for item in result["outputs"] if item["mime"] == "application/zip")

    def test_ag_direct_uses_classic_zip_name_and_totals(self):
        old = policy_workbook([("A:1", "SYNTHETIC A/B", 123.45, True, "North")])
        new = policy_workbook([("B2", "SYNTHETIC B", "₹1,200.50", True, "South"),
                               ("C3", "SYNTHETIC C", "INR 76.05", False, "South")],
                              new=True, preamble=True)
        result = self.say("download policy PDFs hub-wise", [("old.xlsx", old), ("new.xlsx", new)])
        self.assertTrue(self.state["completed"])
        self.assertIn("Total policies: 3", result["message"])
        self.assertIn("Total premium: ₹1,400.00", result["message"])
        self.assertIn("2 downloaded, 1 failed", result["message"])
        self.assertIn("Report totals include all readable policy rows", result["message"])
        self.assertNotIn("url", result["preview"].columns)
        self.assertEqual(self.worker.call_count, 2)
        output = self.zip_output(result)
        self.assertEqual(output["name"], "SYNTHETIC A_B [A_1] x 3.zip")
        with zipfile.ZipFile(io.BytesIO(output["data"])) as archive:
            members = archive.namelist()
            self.assertIn("SYNTHETIC A_B [A_1]/North_1_Policies/SYNTHETIC A_B [A_1].pdf", members)
            self.assertIn("SYNTHETIC A_B [A_1]/South_1_Policies/SYNTHETIC B [B2].pdf", members)
            self.assertIn("failure_report.csv", members)

    def test_single_policy_keeps_classic_single_name_and_unknown_premium(self):
        workbook = policy_workbook([("A1", "SYNTHETIC ONE", None, True, "")],
                                   include_premium=False)
        result = self.say("download policy PDFs flat", [("one.xlsx", workbook)])
        self.assertIn("Total policies: 1", result["message"])
        self.assertIn("Total premium: Not available", result["message"])
        self.assertNotIn("₹0.00", result["message"])
        output = self.zip_output(result)
        self.assertEqual(output["name"], "SYNTHETIC ONE [A1].zip")
        with zipfile.ZipFile(io.BytesIO(output["data"])) as archive:
            self.assertIn("SYNTHETIC ONE [A1]/SYNTHETIC ONE [A1].pdf", archive.namelist())

    def test_true_zero_and_partial_amount_are_distinct(self):
        workbook = policy_workbook([("A1", "ZERO", 0, True, ""),
                                    ("B2", "MISSING", "not supplied", True, "")])
        result = self.say("download policy PDFs flat", [("partial.xlsx", workbook)])
        self.assertIn("Total policies: 2", result["message"])
        self.assertIn("Total premium: ₹0.00 (partial; 1 row(s)", result["message"])
        count, premium, missing = get_download_summary(read_policy_links(io.BytesIO(workbook)))
        self.assertEqual((count, premium, missing), (2, 0.0, 1))

    def test_no_valid_links_still_show_actual_total(self):
        workbook = policy_workbook([("A1", "SYNTHETIC", 100, False, "")])
        result = self.say("download policy PDFs flat", [("invalid.xlsx", workbook)])
        self.assertIn("Total policies: 1", result["message"])
        self.assertIn("Total premium: ₹100.00", result["message"])
        self.assertIn("no network download was attempted", result["message"])
        self.assertFalse(any(x["mime"] == "application/zip" for x in result["outputs"]))
        self.worker.assert_not_called()

    def test_chained_merger_uses_merged_rows_and_amounts(self):
        first = policy_workbook([("A1", "SYNTHETIC ALPHA", 123, True, "North")])
        second = policy_workbook([("B2", "SYNTHETIC BETA", "₹456.78", True, "North")], new=True)
        result = self.say("merge these Excel reports and then download the policies hub-wise",
                          [("first.xlsx", first), ("second.xlsx", second), ("duplicate.xlsx", first)])
        self.assertTrue(self.state["completed"], result["message"])
        self.assertIn("Total policies: 2", result["message"])
        self.assertIn("Total premium: ₹579.78", result["message"])
        self.assertEqual(self.zip_output(result)["name"], "SYNTHETIC ALPHA [A1] x 2.zip")
        self.assertEqual(self.worker.call_count, 2)


if __name__ == "__main__":
    unittest.main()
