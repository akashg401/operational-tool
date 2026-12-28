"""Independent passport intake QA: generated, synthetic inputs only.

Each of the 120 matrix cases is an independent AG chat workflow, not a
repetition: 5 identity-document arrangements × 6 detail/address formats ×
4 intake orders (same turn in either order; separate turns in either order).
Additional adversarial and real local OCR tests follow. No actual passport
records, paid APIs, remote model or network are used.
"""
from __future__ import annotations

import csv
import io
import re
import shutil
import unittest
from functools import lru_cache
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont

from modules.assistant_dialog import advance, new_task
from modules.universal_intake import DOLPHIN_HEADERS
from test_pdf_intake import pdf_bytes, text_at


# Fictional people, numbers, addresses and contact information, with deliberately
# reversed address input order to rule out ordinal/name-based associations.
PEOPLE = (
    dict(number="A1234501", given="ALPHA", surname="SYNTHETIC", dob="01/02/1990",
         mrz_dob="900201", sex="M", gender="MALE", address="101 Synthetic Alpha Street",
         pin="560102", email="alpha@example.invalid"),
    dict(number="B1234502", given="BETA", surname="SYNTHETIC", dob="02/03/1991",
         mrz_dob="910302", sex="F", gender="FEMALE", address="202 Synthetic Beta Avenue",
         pin="110001", email="beta@example.invalid"),
)
COMMAND = "Convert these passport passenger details to Dolphin portal Excel"


def independent_mrz_digit(value):
    vals = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    total = sum((0 if c == "<" else vals.index(c)) * (7, 3, 1)[i % 3]
                for i, c in enumerate(value))
    return str(total % 10)


def mrz_lines(person, number=None, dob=None, sex=None, nationality="IND",
              corrupt=None):
    """Construct ICAO TD3 MRZ independently from the implementation."""
    number = person["number"] if number is None else number
    dob = person["mrz_dob"] if dob is None else dob
    sex = person["sex"] if sex is None else sex
    line1 = ("P<IND" + person["surname"] + "<<" + person["given"]).ljust(44, "<")
    document = number.ljust(9, "<")
    expiry = "350101"
    personal = "<" * 14
    line2 = (document + independent_mrz_digit(document) + nationality + dob
             + independent_mrz_digit(dob) + sex + expiry
             + independent_mrz_digit(expiry) + personal
             + independent_mrz_digit(personal))
    line2 += independent_mrz_digit(line2[:10] + line2[13:20] + line2[21:43])
    assert len(line1) == len(line2) == 44
    if corrupt is not None:
        repl = str((int(line2[corrupt]) + 1) % 10) if line2[corrupt].isdigit() else "Z"
        line2 = line2[:corrupt] + repl + line2[corrupt+1:]
    return line1, line2


def page(lines, size=13):
    return [text_at(38, 810 - i * 30, line, size=size) for i, line in enumerate(lines)]


def printed(person, stacked=False, include_number=True):
    labels = [
        ("Passport Number", person["number"]),
        ("Given Names", person["given"]),
        ("Surname", person["surname"]),
        ("Date of Birth", person["dob"]),
        ("Sex", person["sex"]),
        ("Nationality", "INDIAN"),
        ("Date of Issue", "01/01/2024"),
        ("Date of Expiry", "01/01/2035"),
    ]
    if not include_number:
        labels = labels[1:]
    lines = ["REPUBLIC OF INDIA", "PASSPORT"]
    for label, value in labels:
        lines.extend((label, value) if stacked else (f"{label}: {value}",))
    return lines


def back(person, address=None, number=None, include_number=True):
    lines = ["REPUBLIC OF INDIA", "PASSPORT ADDRESS PAGE",
             "Name of Father: SYNTHETIC PARENT", "Name of Mother: SYNTHETIC PARENT"]
    if include_number:
        lines += ["Passport Number: " + (number or person["number"])]
    lines += ["Address: " + (address or person["address"]),
              "PIN Code: " + person["pin"], "Old Passport No: Z9999900"]
    return lines


IDENTITY_STYLES = ("mrz_separate", "mrz_multipage", "printed_separate",
                   "printed_stacked_multipage", "mixed_mrz_printed")
DETAIL_STYLES = ("xlsx", "csv", "tsv", "docx", "txt", "pdf_back")
ORDERS = ("same_turn_identity_first", "same_turn_details_first",
          "across_turns_identity_first", "across_turns_details_first")
DETAIL_HEADERS = ["Passport No", "Present Address", "Pincode", "Travel Start Date",
                  "Travel End Date", "Email Address", "Country of Residence"]


@lru_cache(maxsize=None)
def identity_files(style):
    a, b = PEOPLE
    # Same suffix and two different file arrangements make source ordering
    # visible to the test while not encoding a passport number in filenames.
    if style == "mrz_separate":
        return tuple((f"identity_{i}.pdf", pdf_bytes([page(mrz_lines(p))]))
                     for i, p in enumerate(PEOPLE))
    if style == "mrz_multipage":
        return (("identity_combined.pdf", pdf_bytes([page(mrz_lines(p)) for p in PEOPLE])),)
    if style == "printed_separate":
        return tuple((f"identity_{i}.pdf", pdf_bytes([page(printed(p))]))
                     for i, p in enumerate(PEOPLE))
    if style == "printed_stacked_multipage":
        return (("identity_stacked.pdf", pdf_bytes([page(printed(p, stacked=True)) for p in PEOPLE])),)
    if style == "mixed_mrz_printed":
        return (("identity_a.pdf", pdf_bytes([page(mrz_lines(a))])),
                ("identity_b.pdf", pdf_bytes([page(printed(b))])))
    raise AssertionError(style)


def detail_rows(people=PEOPLE, reverse=True):
    items = reversed(people) if reverse else people
    return [[p["number"], p["address"], p["pin"], "04/01/2027", "19/01/2027",
             p["email"], "India"] for p in items]


def tabular_detail(style, rows):
    if style in ("csv", "tsv"):
        buf = io.StringIO()
        writer = csv.writer(buf, delimiter="\t" if style == "tsv" else ",")
        writer.writerow(DETAIL_HEADERS)
        writer.writerows(rows)
        return (f"details.{style}", buf.getvalue().encode())
    if style == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = "Passengers"
        ws.append(DETAIL_HEADERS)
        for row in rows:
            ws.append(row)
        buf = io.BytesIO()
        wb.save(buf)
        return ("details.xlsx", buf.getvalue())
    if style == "docx":
        doc = Document()
        t = doc.add_table(rows=0, cols=len(DETAIL_HEADERS))
        for row in [DETAIL_HEADERS] + list(rows):
            for cell, value in zip(t.add_row().cells, row):
                cell.text = str(value)
        buf = io.BytesIO()
        doc.save(buf)
        return ("details.docx", buf.getvalue())
    if style == "txt":
        body = "\n\n".join("Pax - "+str(i+1)+"\n"+"\n".join(f"{k}: {v}" for k,v in zip(DETAIL_HEADERS,row))
                           for i,row in enumerate(rows))
        return ("details.txt", body.encode())
    raise AssertionError(style)


@lru_cache(maxsize=None)
def detail_files(style):
    if style == "pdf_back":
        # PDF address pages deliberately in the opposite order. Passport
        # back pages never supply invented travel or residence details.
        return (("address_back_pages.pdf", pdf_bytes([page(back(p)) for p in reversed(PEOPLE)])),)
    return (tabular_detail(style, detail_rows()),)


def final_records(result):
    records = result.get("records")
    if records is None:
        raise AssertionError(result.get("message"))
    return records


def output_sheet(result):
    output = next((a for a in result["outputs"] if a["name"].lower().endswith(".xlsx")), None)
    if not output:
        raise AssertionError(result.get("message"))
    wb = load_workbook(io.BytesIO(output["data"]))
    return wb["Sheet1"]


class PassportMatrixTests(unittest.TestCase):
    def setUp(self):
        self.state = new_task()
        self.model = patch("modules.assistant_dialog._model_route",
                           side_effect=lambda command, deterministic: deterministic)
        self.model.start()
        self.addCleanup(self.model.stop)

    def say(self, text="", attachments=()):
        return advance(self.state, text, attachments)

    def matrix(self, identity_style, detail_style, intake_order):
        identity = identity_files(identity_style)
        details = detail_files(detail_style)
        if intake_order == "same_turn_identity_first":
            result = self.say(COMMAND, identity + details)
        elif intake_order == "same_turn_details_first":
            result = self.say(COMMAND, details + identity)
        elif intake_order == "across_turns_identity_first":
            self.say(COMMAND, identity)
            result = self.say("", details)
        elif intake_order == "across_turns_details_first":
            self.say(COMMAND, details)
            result = self.say("", identity)
        else:
            raise AssertionError(intake_order)
        records = final_records(result)
        self.assertEqual(len(records), 2, result["message"])
        by_number = records.set_index("passport_number")
        self.assertEqual(set(by_number.index), {p["number"] for p in PEOPLE}, records[["passport_number", "full_name"]].to_dict("records"))
        for p in PEOPLE:
            rec = by_number.loc[p["number"]]
            self.assertEqual(rec["full_name"], p["given"] + " " + p["surname"])
            self.assertEqual(rec["dob"], p["dob"])
            self.assertEqual(rec["gender"], p["gender"])
            self.assertIn(p["address"].lower(), str(rec["address_line_1"]).lower())
            self.assertEqual(rec["pincode"], p["pin"])
            self.assertIn("identity", str(rec["source_file"]).lower())
            self.assertTrue(any(n in str(rec["source_file"]).lower() for n in ("details", "address_back")))
            if detail_style != "pdf_back":
                self.assertEqual(rec["start_date"], "04/01/2027")
                self.assertEqual(rec["end_date"], "19/01/2027")
                self.assertEqual(rec["email"], p["email"])
                self.assertEqual(rec["country"], "INDIA")
            else:
                self.assertEqual(rec["start_date"], "", "Passport issue dates must not become travel dates")
                self.assertEqual(rec["end_date"], "", "Passport expiry dates must not become travel dates")
        ws = output_sheet(result)
        self.assertEqual([c.value for c in ws[1]], DOLPHIN_HEADERS)
        self.assertEqual((ws.max_row, ws.max_column), (3, 37))
        self.assertEqual(ws.sheet_view.topLeftCell, "A1")
        self.assertEqual(ws.sheet_view.selection[0].activeCell, "A1")
        exported = {ws.cell(i, 3).value: ws.cell(i, 9).value for i in range(2, 4)}
        for p in PEOPLE:
            self.assertIn(p["address"].lower(), exported[p["number"]].lower())


def matrix_method(identity_style, detail_style, order):
    def test(self):
        self.matrix(identity_style, detail_style, order)
    return test


for identity_style in IDENTITY_STYLES:
    for detail_style in DETAIL_STYLES:
        for order in ORDERS:
            name = f"test_matrix_{identity_style}__{detail_style}__{order}"
            setattr(PassportMatrixTests, name, matrix_method(identity_style, detail_style, order))


class PassportAdversarialTests(unittest.TestCase):
    def setUp(self):
        self.state = new_task()
        self.model = patch("modules.assistant_dialog._model_route",
                           side_effect=lambda command, deterministic: deterministic)
        self.model.start()
        self.addCleanup(self.model.stop)

    def say(self, text="", attachments=()):
        return advance(self.state, text, attachments)

    def identity(self, person=PEOPLE[0]):
        return ("identity.pdf", pdf_bytes([page(printed(person))]))

    def pdf(self, name, lines):
        return (name, pdf_bytes([page(lines)]))

    def messages(self, result):
        issues = result.get("issues")
        return " ".join(issues.issue.astype(str)).lower() if issues is not None and not issues.empty else ""

    def assert_unassigned(self, result, person=PEOPLE[0]):
        records = final_records(result)
        own = records[records.passport_number.eq(person["number"])]
        self.assertTrue(len(own))
        self.assertTrue(all(not str(v).strip() for v in own.address_line_1))

    def test_missing_address_number_is_not_guessed(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.identity(), self.pdf("back.pdf", back(p, include_number=False))))
        self.assert_unassigned(result)
        self.assertRegex(self.messages(result), r"cannot assign|lacks a readable|passport number")

    def test_orphan_address_contains_old_not_current_passport_number(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.identity(), self.pdf("back.pdf", [
            "REPUBLIC OF INDIA", "PASSPORT", "Old Passport No: "+p["number"],
            "Address: "+p["address"], "Name of Father: SYNTHETIC PARENT"])))
        self.assert_unassigned(result)

    def test_one_character_difference_never_fuzzy_matches(self):
        p = PEOPLE[0]
        detail = detail_rows([p], reverse=False)
        detail[0][0] = "A1234509"
        result = self.say(COMMAND, (self.identity(), tabular_detail("xlsx", detail)))
        self.assert_unassigned(result)
        records = final_records(result)
        self.assertIn("A1234509", records.passport_number.tolist())

    def test_case_and_whitespace_normalization_matches(self):
        p = PEOPLE[0]
        detail = detail_rows([p], reverse=False)
        detail[0][0] = "a 1234 501"
        result = self.say(COMMAND, (self.identity(), tabular_detail("csv", detail)))
        records = final_records(result)
        self.assertEqual(len(records), 1)
        self.assertEqual(records.iloc[0].passport_number, p["number"])
        self.assertIn(p["address"].lower(), records.iloc[0].address_line_1.lower())

    def test_ocr_like_letter_digit_mismatch_never_fuzzy_matches(self):
        p = dict(PEOPLE[0], number="A1204501")
        detail = detail_rows([p], reverse=False)
        detail[0][0] = "A12O4501"
        result = self.say(COMMAND, (self.identity(p), tabular_detail("csv", detail)))
        self.assert_unassigned(result, p)
        self.assertIn("A12O4501", final_records(result).passport_number.tolist())

    def test_identical_address_sources_consolidate(self):
        p = PEOPLE[0]
        rows = detail_rows([p], reverse=False)
        result = self.say(COMMAND, (self.identity(), tabular_detail("xlsx", rows),
                                    tabular_detail("csv", rows)))
        records = final_records(result)
        self.assertEqual(len(records), 1, result["message"])
        self.assertIn(p["address"].lower(), records.iloc[0].address_line_1.lower())

    def test_conflicting_addresses_flagged_not_silently_overwritten(self):
        p = PEOPLE[0]
        first = detail_rows([p], reverse=False)
        second = detail_rows([p], reverse=False)
        second[0][1] = "999 Conflicting Synthetic Street"
        result = self.say(COMMAND, (self.identity(), tabular_detail("xlsx", first),
                                    tabular_detail("csv", second)))
        self.assertRegex(self.messages(result), r"conflict|different|multiple")
        addresses = " ".join(final_records(result).address_line_1.astype(str)).lower()
        self.assertIn("conflicting synthetic", addresses)
        self.assertIn("synthetic alpha", addresses)

    def test_conflicting_identity_flagged(self):
        p = PEOPLE[0]
        another = dict(p, given="DIFFERENT")
        result = self.say(COMMAND, (self.identity(), self.pdf("other.pdf", printed(another))))
        self.assertRegex(self.messages(result), r"conflict|different|multiple")
        self.assertGreaterEqual(len(final_records(result)), 2)

    def test_two_people_same_name_match_exact_numbers_only(self):
        p, q = PEOPLE
        q = dict(q, given=p["given"], surname=p["surname"])
        result = self.say(COMMAND, (self.identity(p), self.pdf("person2.pdf", printed(q)),
                                    tabular_detail("xlsx", detail_rows([p, q]))))
        records = final_records(result).set_index("passport_number")
        self.assertEqual(len(records), 2)
        for person in (p, q):
            self.assertIn(person["address"].lower(), records.loc[person["number"]].address_line_1.lower())

    def test_printed_nationality_and_issue_expiry_not_residence_or_travel(self):
        result = self.say(COMMAND, (self.identity(),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.start_date, "")
        self.assertEqual(rec.end_date, "")
        self.assertEqual(rec.country, "")
        self.assertEqual(rec.address_line_1, "")

    def test_bad_mrz_number_checksum_never_used_for_address_join(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.pdf("bad_mrz.pdf", mrz_lines(p, corrupt=9)),
                                    tabular_detail("csv", detail_rows([p], reverse=False))))
        records = final_records(result)
        self.assertRegex(self.messages(result), r"checksum")
        identities = records[records.full_name.str.contains("ALPHA", case=False)]
        self.assertTrue(len(identities))
        self.assertTrue(all(x != p["number"] for x in identities.passport_number))
        self.assertTrue(all(not str(x).strip() for x in identities.address_line_1))

    def test_bad_mrz_dob_checksum_not_imported(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.pdf("bad_dob.pdf", mrz_lines(p, corrupt=19)),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.passport_number, p["number"])
        self.assertEqual(rec.dob, "")
        self.assertRegex(self.messages(result), r"checksum")

    def test_conflicting_printed_checksum_valid_number_is_not_selected(self):
        p = PEOPLE[0]
        printed_wrong = dict(p, number="A1234599")
        result = self.say(COMMAND, (self.pdf("disagree.pdf", printed(printed_wrong)+list(mrz_lines(p))),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.passport_number, "")
        self.assertRegex(self.messages(result), r"disagree|conflict")

    def test_ambiguous_birth_century_not_invented(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.pdf("ambiguous.pdf", mrz_lines(p, dob="100201")),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.dob, "")
        self.assertRegex(self.messages(result), r"century|ambiguous")

    def test_printed_birth_century_corroborates_mrz(self):
        p = dict(PEOPLE[0], dob="01/02/2010")
        result = self.say(COMMAND, (self.pdf("clear.pdf", printed(p)+list(mrz_lines(p, dob="100201"))),))
        self.assertEqual(final_records(result).iloc[0].dob, p["dob"])

    def test_multiple_mrz_blocks_on_one_page_dont_share_address(self):
        a, b = PEOPLE
        result = self.say(COMMAND, (self.pdf("two_passports.pdf", [
            "REPUBLIC OF INDIA", "Address: DO NOT ASSIGN THIS ADDRESS",
            *mrz_lines(a), *mrz_lines(b)]),))
        records = final_records(result)
        self.assertEqual(set(records.passport_number), {a["number"], b["number"]})
        self.assertTrue(all(not str(v).strip() for v in records.address_line_1))
        self.assertRegex(self.messages(result), r"multiple mrz")

    def test_unmatched_address_added_later_remains_unmatched(self):
        a, b = PEOPLE
        self.say(COMMAND, (self.identity(a),))
        result = self.say("", (tabular_detail("csv", detail_rows([b], reverse=False)),))
        self.assert_unassigned(result, a)
        pending = final_records(result)
        self.assertIn(b["number"], pending.passport_number.tolist())

    def test_manual_birth_date_correction_survives_address_append(self):
        p = PEOPLE[0]
        self.say(COMMAND, (self.identity(),))
        corrected = self.say("Row 1 Date of Birth: 05/05/1990")
        self.assertEqual(final_records(corrected).iloc[0].dob, "05/05/1990")
        result = self.say("", (tabular_detail("xlsx", detail_rows([p], reverse=False)),))
        records = final_records(result)
        self.assertEqual(len(records), 1)
        self.assertEqual(records.iloc[0].dob, "05/05/1990")
        self.assertIn(p["address"].lower(), records.iloc[0].address_line_1.lower())

    def test_residence_only_explicit_not_mrz_country(self):
        p = PEOPLE[0]
        result = self.say(COMMAND, (self.pdf("foreign.pdf", mrz_lines(p, nationality="USA")),))
        self.assertEqual(final_records(result).iloc[0].country, "")

    def test_new_batch_does_not_leak_previous_passenger_into_address(self):
        a, b = PEOPLE
        self.say(COMMAND, (self.identity(a),))
        self.say("new batch")
        result = self.say(COMMAND, (tabular_detail("xlsx", detail_rows([b], reverse=False)),))
        self.assertNotIn(a["number"], final_records(result).passport_number.tolist())

    def test_standard_existing_labeled_policy_form_remains_supported(self):
        from test_pdf_intake import form
        result = self.say("Convert PDF passenger form to Dolphin portal Excel",
                          (("form.pdf", pdf_bytes([form("Mr SYNTHETIC LEGACY", "C1234503")])),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.passport_number, "C1234503")
        self.assertEqual(rec.start_date, "10/01/2027")
        self.assertEqual(rec.end_date, "24/01/2027")
        self.assertEqual(rec.country, "INDIA")

    def test_explicit_shared_travel_dates_applied_without_passport_expiry(self):
        result = self.say(COMMAND+"\nCommon Start Date: 04/01/2027\nCommon End Date: 19/01/2027",
                          (self.identity(),))
        rec = final_records(result).iloc[0]
        self.assertEqual(rec.start_date, "04/01/2027")
        self.assertEqual(rec.end_date, "19/01/2027")

    def test_global_csv_also_preserves_exact_association(self):
        p = PEOPLE[0]
        result = self.say("Convert these passport passenger details to Global portal CSV",
                          (self.identity(), tabular_detail("xlsx", detail_rows([p], reverse=False))))
        records = final_records(result)
        self.assertEqual(len(records), 1)
        self.assertIn(p["address"].lower(), records.iloc[0].address_line_1.lower())
        outputs = [item for item in result["outputs"] if item["name"] == "Global_Portal.csv"]
        self.assertEqual(len(outputs), 1)
        rows = list(csv.DictReader(io.StringIO(outputs[0]["data"].decode("utf-8-sig"))))
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Passport Number"], p["number"])


# Real Tesseract tests: sharp synthetic passport layouts only. The same
# printed content is rendered to distinct raster formats to exercise actual
# decoder paths, with actual OCR rather than a mocked parser result.
def image_payload(lines, fmt):
    image = Image.new("RGB", (1500, 1900), color="white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf", 42)
    for i, line in enumerate(lines):
        draw.text((45, 45+i*67), line, font=font, fill="black")
    buffer = io.BytesIO()
    if fmt == "PDF":
        image.save(buffer, format="PDF", resolution=180)
    else:
        image.save(buffer, format=fmt)
    return buffer.getvalue()


@unittest.skipUnless(shutil.which("tesseract"), "Local OCR engine unavailable")
class PassportLocalOCRTests(unittest.TestCase):
    def setUp(self):
        self.model = patch("modules.assistant_dialog._model_route",
                           side_effect=lambda command, deterministic: deterministic)
        self.model.start()
        self.addCleanup(self.model.stop)

    def render_and_match(self, ext, fmt, use_back=False):
        p = PEOPLE[0]
        state = new_task()
        if use_back:
            identity = ("identity.pdf", pdf_bytes([page(printed(p))]))
            address = ("back."+ext, image_payload(back(p), fmt))
            result = advance(state, COMMAND, (identity, address))
        else:
            identity = ("identity."+ext, image_payload(printed(p), fmt))
            address = tabular_detail("xlsx", detail_rows([p], reverse=False))
            result = advance(state, COMMAND, (identity, address))
        records = final_records(result)
        self.assertEqual(len(records), 1, result["message"])
        rec = records.iloc[0]
        self.assertEqual(rec.passport_number, p["number"])
        self.assertEqual(rec.full_name, p["given"]+" "+p["surname"])
        self.assertIn(p["address"].lower(), rec.address_line_1.lower())
        self.assertIn("ocr", " ".join(result["issues"].issue.astype(str)).lower())


def ocr_method(ext, fmt, is_back):
    def test(self):
        self.render_and_match(ext, fmt, is_back)
    return test


for ext, fmt in (("png","PNG"),("jpg","JPEG"),("tiff","TIFF"),("pdf","PDF")):
    for is_back in (False, True):
        setattr(PassportLocalOCRTests, f"test_ocr_{ext}_{'back' if is_back else 'front'}",
                ocr_method(ext, fmt, is_back))


if __name__=="__main__":
    unittest.main()
