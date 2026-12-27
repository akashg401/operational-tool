"""Fast local tests; the real model test is opt-in (uses only official weights)."""
import hashlib
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from modules import assistant_local_llm as llm


class LocalLLMTests(unittest.TestCase):
    def test_unknown_for_ambiguous_scores(self):
        scores = dict.fromkeys(llm.ROUTES, -6.0)
        scores.update(intake=-4.0, policy=-4.2)
        self.assertEqual(llm._choose_route(scores), "unknown")

    def test_choice_is_constrained(self):
        scores = dict.fromkeys(llm.ROUTES, -6.0)
        scores["merge"] = -3.0
        self.assertEqual(llm._choose_route(scores), "merge")
        self.assertEqual(llm._choose_route({"arbitrary tool": 100}), "unknown")
        scores["merge"] = float("nan")
        self.assertEqual(llm._choose_route(scores), "unknown")

    def test_blank_or_long_request_does_not_load_model(self):
        with patch.object(llm, "_get_model") as load:
            self.assertEqual(llm.classify_local(""), "unknown")
            self.assertEqual(llm.classify_local("x" * 1001), "unknown")
        load.assert_not_called()

    def test_model_unavailable_is_safe(self):
        with patch.object(llm, "_model", None), patch.object(llm, "_failed_at", None), patch.object(llm, "_load", side_effect=RuntimeError("failure")) as load:
            self.assertEqual(llm.model_status(), "not loaded")
            self.assertIsNone(llm.classify_local("prepare a workbook"))
            self.assertEqual(llm.model_status(), "unavailable")
            self.assertIsNone(llm.classify_local("merge PDF"))
            load.assert_called_once()

    def test_model_artifact_integrity(self):
        with tempfile.TemporaryDirectory() as directory:
            p = Path(directory) / "model"
            p.write_bytes(b"known weights")
            checksum = hashlib.sha256(b"known weights").hexdigest()
            self.assertTrue(llm._verified(p, 13, checksum))
            self.assertFalse(llm._verified(p, 12, checksum))
            self.assertFalse(llm._verified(p, 13, "0" * 64))

    @unittest.skipUnless(os.environ.get("TOOLKIT_RUN_MODEL_TESTS") == "1", "opt-in public model smoke test")
    def test_actual_model(self):
        examples = {
            "prepare an upload file for these traveller details": "intake",
            "retrieve the issued insurance documents from links in Excel": "policy",
            "consolidate monthly policy reports into one Excel workbook": "report_merger",
            "split this combined invoice PDF": "split",
            "merge these PDFs": "merge",
            "write a song": "unknown",
            "read the insurance policy and tell me exclusions": "unknown",
            "merge spreadsheets and split the PDF": "unknown",
        }
        for command, route in examples.items():
            with self.subTest(command=command):
                self.assertEqual(llm.classify_local(command), route)
        self.assertEqual(llm.model_status(), "available")


if __name__ == "__main__":
    unittest.main()
