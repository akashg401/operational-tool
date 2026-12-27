"""Exercise all direct assistant tool actions using synthetic content only."""
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import zipfile

import pandas as pd
from openpyxl import Workbook, load_workbook
from pypdf import PdfReader

from modules.assistant_actions import execute_action, export_intake_result
from modules.assistant_engine import classify
from modules.universal_intake import DOLPHIN_HEADERS, validate_intake
from test_pdf_intake import pdf_bytes, text_at, form


def policy_report(policy="T12345", name="SYNTHETIC ALPHA", url="https://example.invalid/policy.pdf", hub="Example Hub"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Policy Details"
    ws.append(["Policy Number", "Traveller Name", "Policy Amount", "Policy Path", "Passport", "Hub Name"])
    ws.append([policy, name, 123, "Open", "A1234567", hub])
    if url:
        ws["D2"].hyperlink = url
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def read_pdf_pages(data):
    return len(PdfReader(io.BytesIO(data)).pages)


def pdf_marker(marker, names):
    return pdf_bytes([[text_at(35, 800, marker), text_at(35, 765, "Insured Name: "+name),
                       text_at(35, 730, "Certificate No: T12345")] if marker else [text_at(35, 800, name)]
                      for name in names])


class AssistantActionsTests(unittest.TestCase):
    def test_intake_executes_directly_and_corrects(self):
        route, _ = classify("prepare portal format")
        result = execute_action(route, [("passenger.pdf", pdf_bytes([form("Mr Synthetic Example", "A1234567")]))],
                                options={"portal": "Dolphin portal"})
        self.assertEqual(len(result["records"]), 1, result["message"])
        self.assertTrue(result["outputs"])
        book = load_workbook(io.BytesIO(result["outputs"][0]["data"]))
        ws = book["Sheet1"]
        self.assertEqual([c.value for c in ws[1]], DOLPHIN_HEADERS)
        self.assertEqual(ws["C2"].value, "A1234567")
        records = result["records"].copy()
        records.loc[0, "passport_number"] = "B1234567"
        corrected = export_intake_result(records, validate_intake(records), "Dolphin portal")
        changed = load_workbook(io.BytesIO(corrected["outputs"][0]["data"]))
        self.assertEqual(changed["Sheet1"]["C2"].value, "B1234567")
        global_result = export_intake_result(records, validate_intake(records), "Global portal")
        self.assertTrue(global_result["outputs"][0]["name"].endswith(".csv"))

    def test_policy_report_merger_partial_and_hyperlinks(self):
        result = execute_action("report_merger", [("a.xlsx", policy_report()), ("b.xlsx", policy_report("T67890")),
                                                  ("broken.xlsx", b"not xlsx"), ("dupe.xlsx", policy_report())])
        self.assertEqual(len(result["preview"]), 2, result["message"])
        self.assertIn("1 duplicate", result["message"])
        self.assertIn("1 file", result["message"])
        wb = load_workbook(io.BytesIO(result["outputs"][0]["data"]))
        ws = wb["Policy Details"]
        self.assertEqual(ws.max_row, 3)
        self.assertEqual(ws["F2"].hyperlink.target, "https://example.invalid/policy.pdf")
        self.assertNotIn("Policy Path URL", result["preview"].columns)

    def test_pdf_merge_order_and_bad_input(self):
        first = pdf_bytes([[text_at(35, 800, "FIRST")]])
        second = pdf_bytes([[text_at(35, 800, "SECOND")], [text_at(35, 800, "THIRD")]])
        result = execute_action("merge", [("first.pdf", first), ("broken.pdf", b"bad"), ("second.pdf", second)])
        self.assertEqual(len(result["preview"]), 2, result["message"])
        reader = PdfReader(io.BytesIO(result["outputs"][0]["data"]))
        self.assertEqual([p.extract_text().strip() for p in reader.pages], ["FIRST", "SECOND", "THIRD"])
        self.assertIn("could not be merged", result["message"])

    def test_fixed_split_preserves_short_tail(self):
        data = pdf_bytes([[text_at(35, 800, f"PAGE {i}")] for i in range(5)])
        result = execute_action("split", [("input.pdf", data)], options={"split_mode": "fixed", "pages_per_document": 2})
        self.assertEqual(list(result["preview"]["pages"]), [2,2,1], result["message"])
        self.assertIn("short final group", set(result["preview"]["status"]))
        with zipfile.ZipFile(io.BytesIO(result["outputs"][0]["data"])) as z:
            self.assertEqual(sum(read_pdf_pages(z.read(n)) for n in z.namelist() if n.endswith(".pdf")), 5)

    def test_card_split_does_not_lose_leading_pages(self):
        data = pdf_bytes([
            [text_at(35, 800, "PREAMBLE")],
            [text_at(35, 800, "TRAVEL PROTECTION CARD"), text_at(35,765,"Insured Name: Synthetic Alpha")],
            [text_at(35, 800, "CONTINUATION")],
            [text_at(35, 800, "TRAVEL PROTECTION CARD"), text_at(35,765,"Insured Name: Synthetic Beta")],
        ])
        result = execute_action("split", [("card.pdf", data)], options={"split_mode": "card"})
        self.assertEqual(list(result["preview"]["pages"]), [1,2,1], result["message"])
        self.assertTrue(result["preview"].iloc[0]["status"].startswith("Unclassified"))
        self.assertEqual(result["preview"].iloc[1]["Name"], "Synthetic Alpha")

    def test_invoice_split_and_no_marker(self):
        data = pdf_bytes([
            [text_at(35,800,"Tax Invoice"), text_at(35,760,"Invoice No: TEST-123")],
            [text_at(35,800,"invoice continuation")],
            [text_at(35,800,"Tax Invoice"), text_at(35,760,"Invoice No: TEST-456")],
        ])
        result = execute_action("split", [("invoice.pdf", data)], options={"split_mode":"invoice", "trigger":"Tax Invoice"})
        self.assertEqual(list(result["preview"]["pages"]), [2,1], result["message"])
        self.assertEqual(list(result["preview"]["Invoice Number"]), ["TEST-123","TEST-456"])
        missing = execute_action("split",[("invoice.pdf",data)],options={"split_mode":"invoice","trigger":"Different Marker"})
        self.assertEqual(len(missing["preview"]),1)
        self.assertTrue(missing["preview"].iloc[0]["status"].startswith("Unclassified"))
        self.assertEqual(missing["preview"].iloc[0]["pages"],3)

    def test_download_policy_mock_and_cleanup(self):
        temp = Path(tempfile.mkdtemp(prefix="policy_download_"))
        nested = temp / "download.zip"
        with zipfile.ZipFile(nested, "w") as z:
            z.writestr("Synthetic_T12345.pdf", pdf_bytes([[text_at(35,800,"MOCK")]]))
            z.writestr("failure_report.csv", "policy_number,traveller_name,reason\n")
        with patch("modules.assistant_actions.downloader.download_policy_pdfs") as mock:
            mock.return_value = nested, 1, 1, 0.1, [{"policy_number":"T67890","traveller_name":"SYNTHETIC","reason":"Missing PDF hyperlink"}]
            result = execute_action("policy", [("valid.xlsx",policy_report()),("missing.xlsx",policy_report("T67890",url=""))],
                                    options={"hub_wise": True})
            mock.assert_called_once()
            self.assertTrue(mock.call_args.kwargs["hub_wise"])
            self.assertEqual(len(mock.call_args.args[0]), 2)
        self.assertFalse(temp.exists())
        self.assertIn("1 downloaded, 1 failed", result["message"])
        self.assertNotIn("url", result["preview"].columns)
        self.assertEqual(result["outputs"][0]["mime"], "application/zip")
        self.assertTrue(any(o["name"]=="failure_report.csv" for o in result["outputs"]))

    def test_no_valid_policy_links_never_downloads(self):
        with patch("modules.assistant_actions.downloader.download_policy_pdfs") as mock:
            result = execute_action("policy", [("invalid.xlsx",policy_report(url=""))])
            mock.assert_not_called()
        self.assertIn("No valid policy hyperlinks",result["message"])

    def test_all_bad_inputs_return_clear_result(self):
        self.assertFalse(execute_action("merge", [])["outputs"])
        self.assertIn("positive", execute_action("split", [], options={"pages_per_document":0})["message"])
        self.assertFalse(execute_action("unknown", [])["outputs"])


if __name__ == "__main__":
    unittest.main()
