"""Synthetic, chat-entry-point tests for compatible chained actions."""
import io
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
import zipfile

import pandas as pd
from openpyxl import load_workbook
from modules.assistant_dialog import advance, new_task
from modules.assistant_actions import execute_action, MIME_XLSX, MIME_PDF, MIME_ZIP
from test_assistant_actions import policy_report
from test_pdf_intake import pdf_bytes, text_at


FILES=[("a.xlsx",policy_report("A12345")),("b.xlsx",policy_report("B12345"))]


class ChainTests(unittest.TestCase):
    def setUp(self):
        self.state=new_task()
        self.calls=[]
        def runner(route, files, pasted, options):
            self.calls.append((route,files,dict(options)))
            if route=="policy":
                # Real parsing of the merged report; no network.
                from modules.policy_downloader import read_policy_links
                links=read_policy_links(io.BytesIO(files[0][1]))
                assert list(links.policy_number)==["A12345","B12345"]
                assert links.is_valid.all()
                return {"message":"Mock downloaded 2 PDFs.","outputs":[{"name":"Downloaded_Policies.zip","data":b"ZIP","mime":MIME_ZIP}],"preview":links.drop(columns=["url"])}
            return execute_action(route, files, pasted, options)
        self.runner=runner
        self.model=patch("modules.assistant_dialog._model_route",side_effect=lambda command,deterministic:deterministic)
        self.model.start()

    def tearDown(self): self.model.stop()

    def say(self, text="", files=()):
        return advance(self.state,text,files,executor=self.runner)

    def test_exact_user_command_is_ambiguous_then_choices(self):
        result=self.say("merge the excels and then download them",FILES)
        self.assertEqual([c[0] for c in self.calls],["report_merger"])
        self.assertEqual(self.state["awaiting"],"chain_download")
        self.assertEqual(result["outputs"][0]["mime"],MIME_XLSX)
        self.assertEqual(len(result["preview"]),2)
        saved=self.state["last_artifact"][1]
        result=self.say("download policy PDFs")
        self.assertEqual(self.state["awaiting"],"hub_wise")
        self.assertEqual(len(self.calls),1)
        result=self.say("hub-wise")
        self.assertEqual([c[0] for c in self.calls],["report_merger","policy"])
        self.assertEqual(self.calls[-1][1],[(self.state["last_artifact"][0],saved)])
        self.assertTrue(self.calls[-1][2]["hub_wise"])
        self.assertEqual({o["mime"] for o in result["outputs"]},{MIME_XLSX,MIME_ZIP})
        self.assertTrue(self.state["completed"])

    def test_explicit_two_actions_complete_without_question(self):
        result=self.say("merge these Excel reports and then download the policies hub-wise",FILES)
        self.assertEqual([r[0] for r in self.calls],["report_merger","policy"])
        self.assertTrue(self.state["completed"])
        self.assertIsNone(self.state["awaiting"])
        self.assertTrue(self.calls[-1][2]["hub_wise"])
        self.assertEqual(len(result["outputs"]),2)
        merged = result["outputs"][0]["data"]
        wb=load_workbook(io.BytesIO(merged)); self.assertEqual(wb["Policy Details"].max_row,3)

    def test_explicit_merged_excel_no_network(self):
        r=self.say("merge these excels then download the merged Excel workbook",FILES)
        self.assertEqual([c[0] for c in self.calls],["report_merger"])
        self.assertTrue(self.state["completed"])
        self.assertEqual(len(r["outputs"]),1)
        self.assertIn("ready to download",r["message"])

    def test_ambiguous_choose_file_returns_same_bytes(self):
        r=self.say("merge the excels and then download them",FILES)
        saved=r["outputs"][0]["data"]
        r=self.say("download merged workbook")
        self.assertTrue(self.state["completed"])
        self.assertEqual(r["outputs"][0]["data"],saved)
        self.assertEqual(len(self.calls),1)

    def test_command_then_files_staged(self):
        self.say("merge Excel reports then download policy PDFs flat")
        self.assertEqual(self.state["awaiting"],"files")
        self.say("",FILES[:1]); self.assertEqual(self.state["awaiting"],"files")
        r=self.say("",FILES[1:])
        self.assertEqual([c[0] for c in self.calls],["report_merger","policy"])
        self.assertFalse(self.calls[-1][2]["hub_wise"])

    def test_files_first_then_chain_no_loss(self):
        self.say("",FILES);self.assertEqual(self.state["awaiting"],"command")
        self.say("merge excels then download PDFs hub-wise")
        self.assertEqual([r[0] for r in self.calls],["report_merger","policy"])
        self.assertEqual(len(self.calls[0][1]),2)

    def test_existing_merge_follow_up(self):
        self.say("merge policy reports",FILES)
        self.assertTrue(self.state["completed"])
        self.assertIsNotNone(self.state["last_artifact"])
        self.say("download them")
        self.assertEqual(self.state["awaiting"],"chain_download")
        self.say("download policy PDFs flat")
        self.assertEqual([r[0] for r in self.calls],["report_merger","policy"])

    def test_partial_requires_confirmation_and_no_does_not_confirm(self):
        results=self.say("merge reports then download PDFs hub-wise",FILES+[("bad.xlsx",b"broken")])
        self.assertEqual(self.state["awaiting"],"chain_partial")
        self.assertEqual(len(self.calls),1)
        self.say("do not continue")
        self.assertEqual(len(self.calls),1)
        self.say("continue with merged report")
        self.assertEqual(len(self.calls),2)

    def test_failed_merge_does_not_run_second_stage(self):
        self.say("merge reports then download PDFs hub-wise",[("bad.xlsx",b"bad"),("bad2.xlsx",b"bad")])
        self.assertEqual(len(self.calls),1)
        self.assertEqual(self.state["awaiting"],"files")
        self.assertFalse(self.state["completed"])

    def test_pdf_merge_then_split(self):
        a=pdf_bytes([[text_at(35,800,"ONE")],[text_at(35,800,"TWO")]])
        b=pdf_bytes([[text_at(35,800,"THREE")]])
        r=self.say("merge these PDFs and then split every 2 pages",[("one.pdf",a),("two.pdf",b)])
        self.assertTrue(self.state["completed"])
        self.assertEqual([c[0] for c in self.calls],["merge","split"])
        self.assertIn(MIME_PDF,[o["mime"] for o in r["outputs"]])
        self.assertIn(MIME_ZIP,[o["mime"] for o in r["outputs"]])
        self.assertEqual(list(r["preview"]["pages"]),[2,1])

    def test_intake_then_export_stays_reviewable(self):
        from test_pdf_intake import form
        r=self.say("format passenger intake then export Dolphin Excel",[("form.pdf",pdf_bytes([form("Mr Synthetic One","A1234567")]))])
        self.assertEqual([c[0] for c in self.calls],["intake"])
        self.assertTrue(self.state["completed"])
        self.assertEqual(len(self.state["records"]),1)
        self.assertIn(MIME_XLSX,[o["mime"] for o in r["outputs"]])

    def test_unsupported_chain_and_forbidden_side_effect(self):
        self.say("merge policy reports then split PDFs",FILES)
        self.assertFalse(self.calls)
        self.say("merge policy reports then issue policy for customer",FILES)
        self.assertFalse(self.calls)


if __name__=="__main__": unittest.main()
