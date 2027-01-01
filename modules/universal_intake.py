"""Deterministic, in-memory passenger intake. Never infers undocumented values."""
from __future__ import annotations

import csv
import io
import os
import re
import shutil
import subprocess
import time
import zipfile
from copy import copy
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree as ET

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from modules.excel_view import reset_sheet_view
from modules.pax.address import strip_address_suffix
from modules.pax.config import CANONICAL_COLUMNS, DEFAULT_VALUES, HEADER_MAPPING, RELATIONSHIP_MAP
from modules.pax.exporter import export_old_portal
from modules.pax.normalizer import normalize_date, strip_date_wrapping_quotes
from modules.pax.validators import validate_row
from modules.passport_intake import IMAGE_SUFFIXES, parse_passport_text, merge_passport_rows

EXTRA_FIELDS = [
    "given_name", "surname", "university_name", "university_address",
    "sponsor_name", "sponsor_relationship", "pre_existing_disease",
    "bank_name", "branch_name", "account_number", "ifsc_code", "micr_code",
    "nominee_bank_name", "nominee_account_number", "nominee_ifsc_code",
]
PROVENANCE = ["source_file", "source_sheet_name", "source_row"]
INTAKE_COLUMNS = PROVENANCE + [c for c in CANONICAL_COLUMNS if c not in PROVENANCE] + EXTRA_FIELDS
ISSUE_COLUMNS = ["severity", "row_index", "source_file", "source_sheet_name", "source_row", "field", "issue"]
IDENTITY = {"full_name", "given_name", "surname", "passport_number", "dob"}
REQUIRED = {"start_date", "end_date", "passport_number", "full_name", "gender", "dob",
            "nominee", "nominee_relation", "address_line_1", "pincode", "city",
            "district", "state", "country", "mobile_number", "email"}

DOLPHIN_HEADERS = [
    "Start Date(DD/MM/YYYY)*", "End Date(DD/MM/YYYY)*", "Passport Number*", "Name*", "Gender*",
    "Date of Birth(DD/MM/YYYY)*", "Nominee*", "Relationship*", "Address*", "Pincode*", "City*",
    "District*", "State*", "Country*", "Mobile Number (Without Code)*", "Email Address*", "Remarks",
    "CR Reference Number", "Past Illness", "Emergency Contact Person", "Emergency Contact Number",
    "Emergency Email ID", "GST Number", "GST State", "University Name", "University Address",
    "Sponsor Name", "Sponsor Relationship", "Pre Existing Disease", "BANK NAME", "BRANCH NAME",
    "ACCOUNT NUMBER", "IFSC CODE", "MICR CODE", "NOMINEE BANK NAME", "NOMINEE ACCOUNT NUMBER",
    "NOMINEE IFSC CODE",
]
DOLPHIN_FIELDS = [
    "start_date", "end_date", "passport_number", "full_name", "gender", "dob", "nominee",
    "nominee_relation", "address_line_1", "pincode", "city", "district", "state", "country",
    "mobile_number", "email", "remarks", "cr_reference", "past_illness", "emergency_contact_name",
    "emergency_contact_number", "emergency_email", "gst_number", "gst_state",
    "university_name", "university_address", "sponsor_name", "sponsor_relationship",
    "pre_existing_disease", "bank_name", "branch_name", "account_number", "ifsc_code", "micr_code",
    "nominee_bank_name", "nominee_account_number", "nominee_ifsc_code",
]


def _string(value):
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, (date, datetime)):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _header(value):
    text = _string(value).lower().rstrip("*").strip()
    # A date-format hint is not part of the semantic column name.
    # Accept common human- and Excel-generated annotations, not arbitrary text.
    text = re.sub(r"(?<![a-z])(?:[\[(]\s*)?dd\s*[./-]?\s*m{2,4}\s*[./-]?\s*(?:yyyy|yy)(?:\s*[\])])?\s*$", "", text)
    text = re.sub(r"\(without code\)", "", text)
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return " ".join(text.split())


ALIASES = {_header(k): v for k, v in HEADER_MAPPING.items()}
ALIASES.update({_header(k): v for k, v in zip(DOLPHIN_HEADERS, DOLPHIN_FIELDS)})
ALIASES.update({_header(k): k for k in INTAKE_COLUMNS if k not in PROVENANCE})
ALIASES.update({
    "passenger name": "full_name", "pax name": "full_name", "insured person": "full_name",
    "name as per passport given name surname": "full_name", "name as per the passport given name surname": "full_name",
    "name as per the passport first name last name": "full_name", "name as per passport first name last name": "full_name",
    "date of birth ddmmyy": "dob", "date of birth ddmmyyyy": "dob", "date of birth dd mm yyyy": "dob",
    "name of traveller": "full_name", "name of passenger": "full_name",
    "passport no": "passport_number", "passport number": "passport_number", "passport no as per passport": "passport_number",
    "date of departure": "start_date", "travel start date": "start_date", "travel dates": "start_date",
    "travel period": "start_date", "trip dates": "start_date", "travel date range": "start_date",
    "travel date": "start_date", "trip start date": "start_date", "trip end date": "end_date",
    "travel from date": "start_date", "travel date from": "start_date", "travel from": "start_date",
    "travel to date": "end_date", "travel date to": "end_date", "travel to": "end_date",
    "from date": "start_date", "date from": "start_date", "to date": "end_date", "date to": "end_date",
    "travel departure date": "start_date", "travel return date": "end_date",
    "journey start date": "start_date", "journey end date": "end_date",
    "policy start date": "start_date", "policy end date": "end_date",
    "insurance start date": "start_date", "insurance end date": "end_date",
    "travelstartdate": "start_date", "travelenddate": "end_date",
    "startdate": "start_date", "enddate": "end_date", "departuredate": "start_date", "returndate": "end_date",
    "travel date from to": "start_date", "travel dates from to": "start_date",
    "travel end date": "end_date", "return travel date": "end_date", "travel commencement date": "start_date",
    "date of return": "end_date", "arrival date in india": "end_date", "birth date": "dob", "d o b": "dob",
    "residential address": "address_line_1", "address with pin code": "address_line_1",
    "address and pin code": "address_line_1", "present address": "address_line_1", "pin code": "pincode",
    "contact no": "mobile_number", "mobile no": "mobile_number", "mobile number without code": "mobile_number",
    "contact details": "mobile_number", "emailaddress": "email", "email address": "email",
    "nominee name": "nominee", "nominee relation": "nominee_relation", "nominee relationship": "nominee_relation",
    "relationship with nominee": "nominee_relation", "nominee name and relationship": "nominee_combined",
    "nominee name relationship": "nominee_combined", "nominee relation name": "nominee_combined",
    "travel destination": "destination", "destination": "destination", "destination country": "destination",
    "country visiting": "destination", "visiting country": "destination", "countries visiting": "destination",
    "country of residence": "country", "residence country": "country",
    "middle name": "middle_name", "cr ref": "cr_reference", "cr reference number": "cr_reference",
    "emergency contact": "emergency_contact_name", "pre existing illness": "past_illness",
    "pre existing disease": "pre_existing_disease",
    "departure date from india": "start_date",
    "insurance starting from travel start date": "start_date",
    "insurance last date travel end date": "end_date",
    "countries to be visited": "destination",
    "country to be visited": "destination",
    "name of nominee": "nominee",
    "relationship with the subscriber nominee": "nominee_relation",
    "relationship with subscriber nominee": "nominee_relation",
    "mobile no res no": "mobile_number",
    "emergency contact info": "emergency_contact_number",
    "nationality": "nationality",
})


def map_intake_header(value):
    return ALIASES.get(_header(value))


def _issue(severity, field, issue, record=None, row_index=None):
    record = record or {}
    return {"severity": severity, "row_index": row_index, "source_file": record.get("source_file", ""),
            "source_sheet_name": record.get("source_sheet_name", ""), "source_row": record.get("source_row", ""),
            "field": field, "issue": issue}


def _excel_date_value(field, value, epoch):
    # A bare serial is only meaningful in a spreadsheet date column. Never
    # reinterpret passport numbers, free-text values or arbitrary numeric IDs.
    if epoch is not None and field in {"start_date", "end_date", "dob"}:
        raw = _string(value)
        if re.fullmatch(r"\d{5}(?:\.\d+)?", raw):
            serial = float(raw)
            if 10000 <= serial < 100000:
                try:
                    return from_excel(serial, epoch).strftime("%d/%m/%Y")
                except (ValueError, OverflowError, AttributeError):
                    pass
    return value


def _put(record, field, value, issues, excel_epoch=None):
    value = _string(_excel_date_value(field, value, excel_epoch))
    if not value:
        return
    if _string(record.get(field)) and record[field] != value:
        issues.append(_issue("error", field, "Conflicting values in one source record; first retained for review", record))
        return
    record[field] = value


def _record(source, sheet, row):
    return {"source_file": source, "source_sheet_name": sheet, "source_row": str(row)}


def _is_header(values):
    mapped = [map_intake_header(x) for x in values]
    valid = [x for x in mapped if x]
    return len(set(valid)) >= 2 and bool(set(valid) & IDENTITY)


def _label_pairs(matrix, source, sheet, issues, excel_epoch=None):
    records = []
    current = None
    pending = None
    for i, row in enumerate(matrix, 1):
        filled = [_string(v) for v in row if _string(v)]
        if not filled:
            continue
        if len(filled) == 1:
            # PAX markers split records; ordinary prose is never treated as values.
            if re.match(r"^(?:pax|passenger|travell?er)\s*(?:[-#: ]*\d+)\b", filled[0], re.I):
                if current and any(current.get(f) for f in IDENTITY):
                    records.append(current)
                    current = None
                pending = None
                continue
            new_label = map_intake_header(filled[0])
            if new_label:
                if pending and current:
                    issues.append(_issue("warning", pending, "Field label without a value; verify source", current))
                pending = filled[0]
                continue
            if pending:
                filled = [pending, filled[0]]
                pending = None
            else:
                if current and filled[0].lstrip().startswith(("-", "•")):
                    issues.append(_issue("warning", "unmapped", "Unmapped text line; verify against source", current))
                continue
        if len(filled) >= 3 and re.fullmatch(r"\d+[.)]?", filled[0]):
            filled = filled[1:]
        field = map_intake_header(filled[0])
        if not field:
            if current:
                issues.append(_issue("warning", "unmapped", "Unmapped label; source needs review", current))
            continue
        # This parser accepts explicit label/value records only.
        if current is None:
            current = _record(source, sheet, i)
        value = " ".join(filled[1:]) if len(filled) > 2 else filled[1]
        if field in ("full_name", "given_name", "passport_number") and current.get(field) and current[field] != value:
            if current.get("passport_number") and any(current.get(f) for f in ("full_name", "given_name", "surname")):
                records.append(current)
                current = _record(source, sheet, i)
            else:
                issues.append(_issue("error", field, "Repeated identity label before a complete passenger; split manually", current))
        _put(current, field, value, issues, excel_epoch)
    if current and any(current.get(f) for f in IDENTITY):
        records.append(current)
    elif current:
        issues.append(_issue("warning", "input", "Labeled fields but no passenger identity; not imported", current))
    return records


def _sheet_travel_defaults(rows, source, sheet, issues, excel_epoch):
    """Accept an unambiguous, explicitly labeled trip pair before a table header."""
    if excel_epoch is None:
        return {}
    candidates = {"start_date": set(), "end_date": set()}
    for i, values in enumerate(rows):
        filled = [(j, v) for j, v in enumerate(values) if _string(v)]
        if not filled:
            continue
        # The preamble is not a passenger form; require date-only labels.
        if any(map_intake_header(v) in IDENTITY for _, v in filled):
            return {}
        labels = [(j, map_intake_header(v)) for j, v in filled if map_intake_header(v) in candidates]
        if not labels or labels[0][0] != filled[0][0]:
            continue
        for j, field in labels:
            following = next((v for k, v in filled if k > j), "")
            if following and not map_intake_header(following):
                value = following
            elif i + 1 < len(rows):
                next_row = rows[i + 1]
                value = next_row[j] if len(next_row) > j else ""
                if map_intake_header(value):
                    continue
            else:
                continue
            value = _string(_excel_date_value(field, value, excel_epoch))
            span = _travel_range(value) if field == "start_date" else None
            if span:
                candidates["start_date"].add(span[0])
                candidates["end_date"].add(span[1])
            else:
                normalized = _one_date(value)
                try:
                    datetime.strptime(normalized, "%d/%m/%Y")
                except ValueError:
                    continue
                candidates[field].add(normalized)
    if any(len(values) > 1 for values in candidates.values()):
        issues.append(_issue("warning", "start_date", "Conflicting labeled trip dates above the table; not applied automatically", _record(source, sheet, "")))
        return {}
    if all(len(values) == 1 for values in candidates.values()):
        pair = {field: next(iter(values)) for field, values in candidates.items()}
        if datetime.strptime(pair["start_date"], "%d/%m/%Y") <= datetime.strptime(pair["end_date"], "%d/%m/%Y"):
            return pair
        issues.append(_issue("warning", "end_date", "Labeled trip period above the table is reversed; not applied automatically", _record(source, sheet, "")))
    return {}


def _apply_sheet_travel_defaults(rec, defaults, issues):
    if not defaults:
        return
    span = _travel_range(rec.get("start_date", ""))
    explicit = {"start_date": span[0] if span else _one_date(rec.get("start_date", "")),
                "end_date": _one_date(rec.get("end_date", "")) or (span[1] if span else "")}
    if any(value and value != defaults[field] for field, value in explicit.items()):
        issues.append(_issue("warning", "start_date", "Passenger trip dates differ from sheet-wide dates; passenger values retained", rec))
        return
    for field, value in defaults.items():
        if not explicit[field]:
            rec[field] = value
            issues.append(_issue("info", field, "Filled from explicit trip dates above the worksheet table", rec))


def _parse_matrix(matrix, source, sheet, issues, excel_epoch=None, merged_vertical=None):
    rows = [list(x) for x in matrix]
    records = []
    headers = None
    sheet_defaults = {}
    header_row = None
    merged_vertical = merged_vertical or {}
    for i, row in enumerate(rows, 1):
        if _is_header(row):
            if headers is None:
                sheet_defaults = _sheet_travel_defaults(rows[:i - 1], source, sheet, issues, excel_epoch)
            else:
                # A later header may start a different group/trip: never assume
                # the first group's preamble applies to all later tables.
                sheet_defaults = {}
            headers = [map_intake_header(x) for x in row]
            header_row = i
            # Field/value vertical forms may have two recognized labels on one row.
            continue
        if headers is None or not any(_string(x) for x in row):
            continue
        rec = _record(source, sheet, i)
        for j, (field, value) in enumerate(zip(headers, row)):
            if field:
                anchor = merged_vertical.get((i, j + 1))
                if field in {"start_date", "end_date"} and not _string(value) and anchor and anchor > header_row:
                    anchor_row = rows[anchor - 1]
                    if j < len(anchor_row) and _string(anchor_row[j]):
                        value = anchor_row[j]
                        issues.append(_issue("info", field, "Filled from explicitly merged travel-date cells", rec))
                _put(rec, field, value, issues, excel_epoch)
        for j, value in enumerate(row):
            if _string(value) and (j >= len(headers) or headers[j] is None):
                issues.append(_issue("warning", "unmapped", "Unrecognized populated column; verify source", rec))
        if not any(rec.get(k) for k in IDENTITY):
            issues.append(_issue("warning", "input", "Row has no mapped identity; not imported", rec))
            continue
        _apply_sheet_travel_defaults(rec, sheet_defaults, issues)
        records.append(rec)
    if records:
        return records
    return _label_pairs(rows, source, sheet, issues, excel_epoch)


def _plain_cell(value):
    text = _string(value).replace("\xa0", " ")
    text = re.sub(r"^\*\*(.*?)\*\*$", r"\1", text).strip()
    # Outlook/Markdown copies email as a link rather than a plain address.
    mail = re.fullmatch(r"\[([^\]]+)\]\(mailto:([^\s)]+)(?:\s+[^)]*)?\)", text, re.I)
    if mail:
        return mail.group(2)
    # Outlook often converts street names to map links. Keep the displayed
    # address, not the long URL (which can contain misleading numeric tokens).
    text = re.sub(r"\[([^\]\n]+)\]\(https?://[^)\n]+\)", r"\1", text, flags=re.I)
    return text


def _vertical_text_tables(lines, delimiter, source, sheet, issues):
    """Read numbered label/value tables, including repeated email form sections."""
    groups = []
    current = []
    for line in lines:
        if delimiter not in line:
            continue
        if delimiter == "|":
            if re.fullmatch(r"[\s|:-]+", line):
                continue
            cells = [_plain_cell(v) for v in line.strip("|").split("|")]
        else:
            cells = [_plain_cell(v) for v in next(csv.reader([line], delimiter=delimiter))]
        filled = [cell for cell in cells if cell]
        if not filled:
            continue
        labels = [_header(cell) for cell in filled]
        if any(label in ("information required", "details required", "field", "particulars") for label in labels) and any(label in ("comments", "passenger information", "details", "value", "information") for label in labels):
            if current:
                groups.append(current)
            current = []
            continue
        if len(filled) >= 3 and re.fullmatch(r"\d+[.)]?", filled[0]):
            filled = filled[1:]
        if len(filled) >= 2 and map_intake_header(filled[0]):
            current.append(filled)
    if current:
        groups.append(current)
    result = []
    for group in groups:
        fields = {map_intake_header(row[0]) for row in group}
        if len(fields) >= 2 and fields & IDENTITY:
            result.extend(_label_pairs(group, source, sheet, issues))
    return result


def _parse_text(text, source, sheet, issues):
    lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    if not lines:
        return []
    # Tab-separated and Markdown rows (including separator lines) plus comma CSV.
    for delimiter in ("\t", "|", ","):
        if not any(delimiter in line for line in lines):
            continue
        if delimiter == "|":
            matrix = [[_plain_cell(v) for v in line.strip("|").split("|")] for line in lines if "|" in line and not re.fullmatch(r"[\s|:-]+", line)]
        else:
            matrix = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=delimiter))
        if any(_is_header(row) for row in matrix):
            return _parse_matrix(matrix, source, sheet, issues)
        if delimiter in ("|", "\t"):
            vertical = _vertical_text_tables(lines, delimiter, source, sheet, issues)
            if vertical:
                return vertical
    # Explicit "label: value", alternating label/value, numbered field/value lines.
    matrix = []
    pending = None
    for line in lines:
        line = re.sub(r"^\s*(?:[-•]\s*|\d+[.)]\s*)", "", line)
        if re.match(r"^(?:pax|passenger|travell?er)\s*(?:[-#: ]*\d+)\b", line, re.I):
            pending = None
            matrix.append([line])
            continue
        match = re.match(r"^([^:]+?)\s*:\s*(.*)$", line)
        if match and map_intake_header(match.group(1)):
            if match.group(2).strip():
                matrix.append([match.group(1), match.group(2)])
                pending = None
            else:
                pending = match.group(1)
            continue
        if pending:
            if map_intake_header(line):
                matrix.append([pending, ""])
                pending = line
            else:
                matrix.append([pending, line])
                pending = None
            continue
        if map_intake_header(line):
            pending = line
    return _label_pairs(matrix, source, sheet, issues)


def _read_file(file):
    if isinstance(file, tuple):
        filename, payload = file
        return str(filename), bytes(payload)
    return getattr(file, "name", "uploaded.xlsx"), file.getvalue() if hasattr(file, "getvalue") else file.read()


def _spreadsheet_matrix(frame):
    return frame.values.tolist()


# Explicit limits keep free hosting usable with damaged or extremely large PDFs.
PDF_MAX_PAGES = 60
PDF_MAX_OCR_PAGES = 8
PDF_MAX_SECONDS = 100
PDF_OCR_SECONDS = 12


def _pdf_issue(issues, filename, page, severity, message, stage="PDF"):
    issues.append(_issue(severity, "input", message, _record(filename, f"Page {page} · {stage}", "")))


def _pdf_parse_text(text, source, page_name, issues):
    """Feed explicit labels or an aligned tabular header to the existing parser.

    PDFs often print a label and value in separate columns without colons. Preserve
    layout spaces for that case but never treat unlabeled prose as passenger data.
    """
    if not text or not text.strip():
        return []
    lines = [_string(line) for line in text.splitlines() if line.strip()]
    # Large positional gaps are produced by extract_text(layout=True) and OCR.
    split = [re.split(r"(?:\t+| {3,})", line) for line in lines]
    # Delimiter inference is allowed only if a real identity-bearing header exists.
    # Pad missing cells only when a matrix has a clear, stable column count.
    recognized_header = False
    for header_idx, row in enumerate(split):
        if not _is_header(row):
            continue
        recognized_header = True
        width = len(row)
        after = [r for r in split[header_idx + 1:] if any(_string(v) for v in r) and not _is_header(r)]
        aligned = [r for r in after if len(r) == width]
        if not aligned:
            continue
        scratch = []
        result = _parse_matrix([row, *aligned], source, page_name, scratch)
        if result:
            issues.extend(scratch)
            if len(aligned) != len(after):
                issues.append(_issue("warning", "input", "Some visually aligned PDF rows were ambiguous and were not imported",
                                     _record(source, page_name, "")))
            return result
    if recognized_header:
        issues.append(_issue("warning", "input", "A passenger header was recognized but the PDF's rows could not be safely aligned; review manually",
                             _record(source, page_name, "")))
        return []
    rewritten = []
    for line, parts in zip(lines, split):
        if len(parts) > 1 and map_intake_header(parts[0]) and ":" not in parts[0]:
            rewritten.append(parts[0] + ": " + " ".join(parts[1:]))
        else:
            rewritten.append(line)
    return _parse_text("\n".join(rewritten), source, page_name, issues)


def _ocr_page_image(page):
    width = max(float(page.width), 1)
    height = max(float(page.height), 1)
    dpi = max(1, min(200, int(2400 * 72 / max(width, height))))
    return page.to_image(resolution=dpi).original.convert("RGB")


def _ocr_page(page, timeout):
    return _ocr_image(_ocr_page_image(page), timeout)


def _ocr_image(image, timeout, mrz=False):
    """Local in-memory Tesseract; optional lower-page MRZ-focused pass."""
    from PIL import ImageOps
    image = ImageOps.grayscale(image)
    if mrz:
        image=image.crop((0,int(image.height*.42),image.width,image.height))
        image=ImageOps.autocontrast(image)
    png = io.BytesIO()
    image.save(png, format="PNG")
    # Language is deliberately fixed to English; additional OCR language packs
    # are not silently downloaded or sent to an external service.
    args=["tesseract", "stdin", "stdout", "-l", "eng", "--psm", "6"]
    if mrz:
        args.extend(["-c","tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789<"])
    result = subprocess.run(
        args+["tsv"],
        input=png.getvalue(), stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        timeout=max(1, timeout), check=True, env={**os.environ, "OMP_THREAD_LIMIT": "2"},
    )
    tsv = result.stdout.decode("utf-8", errors="replace")
    reader = csv.DictReader(io.StringIO(tsv), delimiter="\t")
    line_groups = {}
    confidences = []
    for word in reader:
        raw = (word.get("text") or "").strip()
        if not raw:
            continue
        try:
            conf = float(word["conf"])
            left, top, wide, high = [int(word[key]) for key in ("left", "top", "width", "height")]
        except (KeyError, TypeError, ValueError):
            continue
        if conf >= 0:
            confidences.append(conf)
        key = tuple(word.get(k) for k in ("block_num", "par_num", "line_num"))
        line_groups.setdefault(key, []).append((left, wide, high, raw))
    text_lines = []
    for words in line_groups.values():
        words.sort()
        typical = sorted([h for _,_,h,_ in words])[len(words)//2]
        chunks = []
        previous_right = 0
        for left,wide,high,raw in words:
            if chunks:
                gap = left - previous_right
                chunks.append("\t" if gap > max(typical * 1.5, 16) else " ")
            chunks.append(raw)
            previous_right = left + wide
        text_lines.append("".join(chunks))
    confidence = sum(confidences) / len(confidences) if confidences else 0
    low_fraction = sum(c < 65 for c in confidences) / len(confidences) if confidences else 1
    return "\n".join(text_lines), confidence, low_fraction


def _pdf_form_pages(data, filename, issues):
    """Read stored AcroForm widget values; pdfplumber only sees printed labels."""
    from pypdf import PdfReader
    results = {}
    reader = PdfReader(io.BytesIO(data), strict=False)
    if reader.is_encrypted:
        return results
    for page_no, page in enumerate(reader.pages[:PDF_MAX_PAGES], 1):
        pairs = []
        for ref in page.get("/Annots", []) or []:
            widget = ref.get_object()
            if widget.get("/Subtype") != "/Widget":
                continue
            name, value = widget.get("/T"), widget.get("/V")
            parent = widget.get("/Parent")
            for _ in range(8):
                if parent is None or (name is not None and value is not None):
                    break
                obj = parent.get_object()
                if name is None: name = obj.get("/T")
                if value is None: value = obj.get("/V")
                parent = obj.get("/Parent")
            if name is None or value is None:
                continue
            field = map_intake_header(str(name))
            if not field:
                field = map_intake_header(str(name).rsplit(".", 1)[-1])
            if field and _string(value) and str(value) not in ("/Off", "/Yes"):
                # Feed exact field labels through the same canonical parser.
                pairs.append([field, value])
        # Core identity must be present; blank or unrelated forms stay in normal
        # text/OCR fallback. Distinct repeated identities split within a page.
        fields = {row[0] for row in pairs}
        if not (fields & IDENTITY) or len(fields) < 2:
            continue
        page_records = []
        rec = _record(filename, f"Page {page_no} · Form fields", 1)
        for field, value in pairs:
            if field in ("full_name", "passport_number") and rec.get(field) and rec[field] != _string(value) and rec.get("passport_number") and rec.get("full_name"):
                page_records.append(rec)
                rec = _record(filename, f"Page {page_no} · Form fields", len(page_records) + 1)
            _put(rec, field, value, issues)
        if any(rec.get(key) for key in IDENTITY):
            page_records.append(rec)
        if page_records:
            results[page_no] = page_records
    return results


def _passport_records(text, filename, location, issues, mrz_text="", image_hint=False):
    recognized, rows, notices = parse_passport_text(text,mrz_text,image_hint)
    if not recognized:
        return False,[]
    # Mark records explicitly as passport sources; this marker also survives
    # the review dataframe and lets later AG chat turns associate pages.
    label = location + " · Passport copy"
    if image_hint:label += " OCR"
    recs=[]
    for i,row in enumerate(rows,1):
        record=_record(filename,label,i);record.update(row);recs.append(record)
    for severity,field,reason in notices:
        issues.append(_issue(severity,field,reason,_record(filename,label,"")))
    return True,recs


def _ocr_passport(image, timeout):
    """Use normal text plus an optional localized passport photograph pass."""
    deadline=time.monotonic()+timeout
    # Tall full-open passport photos are the troublesome case; attempt the
    # checksum-validated localized pass first, leaving other layouts unchanged.
    if image.height>=image.width*1.2:
        from modules.passport_photo import recover_open_photo
        recovered=recover_open_photo(image,min(deadline,time.monotonic()+27))
        if recovered:
            # Even incomplete core is safer than noisy whole-page OCR. Review
            # warnings below require users to confirm all OCR-derived fields.
            return recovered,"",75,.20
    remaining=deadline-time.monotonic()
    if remaining<=0:
        return "","",0,1
    text,confidence,low_fraction=_ocr_image(image,max(1,remaining))
    recognized,rows,notices=parse_passport_text(text,image_hint=True)
    mrz_text=""
    if time.monotonic()<deadline and (recognized or not rows):
        try:
            mrz_text,_,_=_ocr_image(image,max(1,deadline-time.monotonic()),mrz=True)
        except (subprocess.TimeoutExpired,subprocess.CalledProcessError,OSError):
            pass
    return text,mrz_text,confidence,low_fraction


def _parse_image(filename, data, issues):
    from PIL import Image, ImageOps
    if not shutil.which("tesseract"):
        issues.append(_issue("warning","input","Local Tesseract OCR unavailable; cannot read image",_record(filename,"Image","")))
        return []
    records=[]
    deadline=time.monotonic()+PDF_MAX_SECONDS
    try:
        with Image.open(io.BytesIO(data)) as img:
            if img.width*img.height>30_000_000:
                raise ValueError("oversized image")
            count=getattr(img,"n_frames",1)
            if count>PDF_MAX_OCR_PAGES:
                issues.append(_issue("warning","input","Image contains too many frames; split it into smaller files",_record(filename,"Image","")))
            for n in range(min(count,PDF_MAX_OCR_PAGES)):
                remaining=min(PDF_OCR_SECONDS*3,deadline-time.monotonic())
                if remaining<=0:
                    issues.append(_issue("warning","input","Image OCR time limit reached",_record(filename,"Image","")))
                    break
                img.seek(n)
                page=ImageOps.exif_transpose(img).convert("RGB")
                page.thumbnail((2400,2400))
                location=f"Image {n+1}"
                text,mrz_text,confidence,low_fraction=_ocr_passport(page,remaining)
                recognized,parsed=_passport_records(text,filename,location,issues,mrz_text,image_hint=True)
                if not recognized:
                    parsed=_pdf_parse_text(text,filename,location+" · OCR",issues)
                records.extend(parsed)
                if not parsed:
                    issues.append(_issue("warning","input","Image yielded no identifiable passenger record; verify or upload a clearer copy",_record(filename,location,"")))
                else:
                    reason=("Low-confidence OCR; verify all extracted values" if confidence<80 or low_fraction>.15 else
                            "OCR transcription; verify names, passport numbers, dates and addresses against the original copy")
                    issues.append(_issue("warning","input",reason,_record(filename,location,"")))
    except subprocess.TimeoutExpired:
        issues.append(_issue("warning","input","Image OCR timed out; use a clearer/smaller copy",_record(filename,"Image","")))
    except Exception as exc:
        issues.append(_issue("error","input",f"Cannot read image ({type(exc).__name__}); verify format and clarity",_record(filename,"Image","")))
    return records


def _parse_pdf(filename, data, issues):
    """Collect page-level candidates from text tables, forms and scanned pages."""
    import pdfplumber
    records = []
    ocr_count = 0
    deadline = time.monotonic() + PDF_MAX_SECONDS
    try:
        widget_records = _pdf_form_pages(data, filename, issues)
    except Exception:
        widget_records = {}
    try:
        with pdfplumber.open(io.BytesIO(data)) as document:
            count = len(document.pages)
            if count > PDF_MAX_PAGES:
                _pdf_issue(issues, filename, PDF_MAX_PAGES + 1, "warning",
                           f"PDF has {count} pages; only first {PDF_MAX_PAGES} were processed. Split the rest into smaller PDFs.")
            for page_num, page in enumerate(document.pages[:PDF_MAX_PAGES], 1):
                if time.monotonic() >= deadline:
                    _pdf_issue(issues, filename, page_num, "warning", "PDF time limit reached; this and later pages were not processed")
                    break
                if page_num in widget_records:
                    records.extend(widget_records[page_num])
                    continue
                page_results = []
                parsed_boxes = []
                try:
                    # Passport MRZ/labels take precedence over generic passenger
                    # form parsing so issue/expiry cannot be mistaken for travel.
                    passport_text=page.extract_text(layout=True) or ""
                    recognized,passport_rows=_passport_records(passport_text,filename,f"Page {page_num}",issues)
                    if recognized and passport_rows:
                        records.extend(passport_rows)
                        continue
                    if recognized and not page.images:
                        continue
                    if recognized:
                        # No extractable identity, but scanned content may contain
                        # the missing fields. Skip generic fallback for this page.
                        raise_passport_ocr=True
                    else:
                        raise_passport_ocr=False
                    # First try actual ruled tables. Once recognized, remove
                    # their glyphs from text extraction to prevent a second
                    # interpretation of the same rows.
                    for table_no, table in enumerate(page.find_tables() if not raise_passport_ocr else [], 1):
                        candidate_issues = []
                        matrix = table.extract()
                        candidate = _parse_matrix(matrix, filename, f"Page {page_num} · Table {table_no}", candidate_issues)
                        if candidate:
                            page_results.extend(candidate)
                            parsed_boxes.append(table.bbox)
                            issues.extend(candidate_issues)
                    if parsed_boxes:
                        def outside_table(obj):
                            if obj.get("object_type") != "char":
                                return True
                            try:
                                cx = (obj["x0"] + obj["x1"]) / 2
                                cy = (obj["top"] + obj["bottom"]) / 2
                            except KeyError:
                                return True
                            return not any(x0 <= cx <= x1 and top <= cy <= bottom for x0, top, x1, bottom in parsed_boxes)
                        remainder = page.filter(outside_table)
                    else:
                        remainder = page
                    remainder_text = remainder.extract_text(layout=True) or ""
                    candidate_issues = []
                    text_records = [] if raise_passport_ocr else _pdf_parse_text(remainder_text, filename, f"Page {page_num} · Text", candidate_issues)
                    # Spatial text extraction occasionally includes boundary glyphs.
                    # Suppress only records whose identity plus all non-empty fields
                    # already agree with a table record on this same page.
                    for record in text_records:
                        if any(_same_pdf_record(known, record) for known in page_results):
                            continue
                        page_results.append(record)
                    if text_records or (not page_results and candidate_issues):
                        issues.extend(candidate_issues)
                    if page_results:
                        records.extend(page_results)
                        continue
                    # A text page that couldn't be mapped may still contain a
                    # scanned form under a printed page heading or stamp.
                    image_area = sum(max(0, float(img.get("width", 0))) * max(0, float(img.get("height", 0)))
                                     for img in page.images)
                    has_scan = raise_passport_ocr or len(remainder_text.strip()) < 25 or image_area > page.width * page.height * .15
                    if not has_scan:
                        _pdf_issue(issues, filename, page_num, "warning",
                                   "Text exists on this PDF page but no recognizable passenger table or labeled form was found; review manually")
                        continue
                    if not shutil.which("tesseract"):
                        _pdf_issue(issues, filename, page_num, "warning", "Scanned page needs local Tesseract OCR; OCR engine is unavailable")
                        continue
                    if ocr_count >= PDF_MAX_OCR_PAGES:
                        _pdf_issue(issues, filename, page_num, "warning",
                                   f"OCR limit of {PDF_MAX_OCR_PAGES} scanned pages per PDF reached; split scanned pages into smaller PDFs", "OCR")
                        continue
                    ocr_count += 1
                    timeout = min(PDF_OCR_SECONDS, deadline - time.monotonic())
                    if timeout <= 0:
                        _pdf_issue(issues, filename, page_num, "warning", "PDF time limit reached before OCR; review page manually", "OCR")
                        continue
                    try:
                        image=_ocr_page_image(page)
                        ocr_text, confidence, low_fraction = _ocr_image(image,timeout)
                        ocr_issues = []
                        recognized, _, _ = parse_passport_text(ocr_text,image_hint=True)
                        mrz_text=""
                        if recognized or raise_passport_ocr:
                            try:
                                mrz_text,_,_=_ocr_image(image,min(PDF_OCR_SECONDS,max(1,deadline-time.monotonic())),mrz=True)
                            except (subprocess.TimeoutExpired,subprocess.CalledProcessError,OSError):
                                pass
                        recognized,ocr_records=_passport_records(ocr_text,filename,f"Page {page_num}",ocr_issues,mrz_text,image_hint=True)
                        if not recognized:
                            ocr_records = _pdf_parse_text(ocr_text, filename, f"Page {page_num} · OCR", ocr_issues)
                        issues.extend(ocr_issues)
                        if not ocr_records:
                            _pdf_issue(issues, filename, page_num, "warning", "OCR could not identify labeled passenger data; review the scanned page manually", "OCR")
                            continue
                        records.extend(ocr_records)
                        quality_warning = confidence < 80 or low_fraction > .15
                        _pdf_issue(issues, filename, page_num, "warning",
                                   ("Low-confidence OCR; every extracted value needs manual confirmation" if quality_warning else
                                    "OCR transcription; verify names, passport numbers, dates and all values against the original image"),
                                   "OCR")
                    except subprocess.TimeoutExpired:
                        _pdf_issue(issues, filename, page_num, "warning", "OCR time limit reached; review page manually", "OCR")
                    except (subprocess.CalledProcessError, OSError):
                        _pdf_issue(issues, filename, page_num, "warning", "Local OCR did not finish; verify engine/language pack and review page manually", "OCR")
                except Exception as exc:
                    _pdf_issue(issues, filename, page_num, "warning",
                               f"Could not parse PDF page ({type(exc).__name__}); review manually")
    except Exception as exc:
        issues.append(_issue("error", "input", f"Cannot read PDF: {type(exc).__name__}", _record(filename, "", "")))
    return records


def _same_pdf_record(table_record, text_record):
    """Suppress overlapping readings of the same glyphs without merging conflicts."""
    def norm(value):
        return " ".join(_string(value).upper().split())
    matching_identity = any(norm(table_record.get(k)) and norm(table_record.get(k)) == norm(text_record.get(k))
                            for k in ("passport_number", "full_name", "given_name"))
    if not matching_identity:
        return False
    return all(k in PROVENANCE or not norm(v) or norm(table_record.get(k)) == norm(v)
               for k, v in text_record.items())


def _parse_file(filename, data, issues):
    suffix = Path(filename).suffix.lower()
    records = []
    if suffix in (".xlsx", ".xls"):
        try:
            # Keep the lightweight read-only path for ordinary workbooks.
            # Where actual marked merged cells exist, use openpyxl metadata to
            # distinguish a deliberately spanning date from an ordinary blank.
            engine_kwargs = {}
            if suffix == ".xlsx":
                with zipfile.ZipFile(io.BytesIO(data)) as archive:
                    if any(b"<mergeCell " in archive.read(name) for name in archive.namelist()
                           if name.startswith("xl/worksheets/") and name.endswith(".xml")):
                        engine_kwargs["read_only"] = False
            with pd.ExcelFile(io.BytesIO(data), engine_kwargs=engine_kwargs) as book:
                epoch = getattr(book.book, "epoch", None)
                if suffix == ".xls":
                    epoch = MAC_EPOCH if getattr(book.book, "datemode", 0) else WINDOWS_EPOCH
                for sheet in book.sheet_names:
                    frame = book.parse(sheet, header=None, dtype=object, keep_default_na=False)
                    merged_vertical = {}
                    if engine_kwargs.get("read_only") is False:
                        for merged in book.book[sheet].merged_cells.ranges:
                            if merged.min_col == merged.max_col and merged.min_row < merged.max_row:
                                for row_num in range(merged.min_row + 1, min(merged.max_row, len(frame)) + 1):
                                    merged_vertical[(row_num, merged.min_col)] = merged.min_row
                    parsed = _parse_matrix(_spreadsheet_matrix(frame), filename, sheet, issues, epoch, merged_vertical)
                    records.extend(parsed)
                    if not parsed and any(_string(v) for row in frame.values.tolist() for v in row):
                        issues.append(_issue("warning", "input", "Worksheet has data but no recognizable passenger records", _record(filename, sheet, "")))
        except Exception as exc:
            issues.append(_issue("error", "input", f"Cannot read spreadsheet: {type(exc).__name__}", _record(filename, "", "")))
    elif suffix == ".pdf":
        records.extend(_parse_pdf(filename, data, issues))
    elif suffix in IMAGE_SUFFIXES:
        records.extend(_parse_image(filename,data,issues))
    elif suffix == ".docx":
        try:
            from docx import Document
            document = Document(io.BytesIO(data))
            for i, table in enumerate(document.tables, 1):
                matrix = [[c.text for c in row.cells] for row in table.rows]
                records.extend(_parse_matrix(matrix, filename, f"Table {i}", issues))
            text = "\n".join(paragraph.text for paragraph in document.paragraphs)
            records.extend(_parse_text(text, filename, "Paragraphs", issues))
        except Exception as exc:
            issues.append(_issue("error", "input", f"Cannot read document: {type(exc).__name__}", _record(filename, "", "")))
    elif suffix in (".csv", ".tsv", ".txt", ".md"):
        try:
            records.extend(_parse_text(data.decode("utf-8-sig"), filename, "Text", issues))
        except UnicodeError:
            issues.append(_issue("error", "input", "Text file is not UTF-8", _record(filename, "", "")))
    else:
        issues.append(_issue("error", "input", "Unsupported file format", _record(filename, "", "")))
    if not records:
        issues.append(_issue("warning", "input", "No recognizable passenger records; review file manually", _record(filename, "", "")))
    return records


def _gender(value):
    value = _string(value).upper().strip(".")
    if value in {"M", "MR", "MASTER", "MALE", "MSTR"}:
        return "MALE"
    if value in {"F", "MS", "MRS", "MISS", "FEMALE", "INF-F"}:
        return "FEMALE"
    return value


def _one_date(text, year=None):
    text = strip_date_wrapping_quotes(_string(text))
    if not text:
        return ""
    for fmt in ("%d %b %y", "%d %B %y", "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%d %B %Y",
                "%d-%B-%Y", "%d-%B-%y", "%d%b%Y", "%d%b%y", "%d %b, %Y", "%d/%b/%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%d/%m/%Y")
        except ValueError:
            pass
    if year is not None:
        for fmt in ("%d %b", "%d %B", "%d/%m", "%d-%m"):
            try:
                result = datetime.strptime(text, fmt).replace(year=year)
                return result.strftime("%d/%m/%Y")
            except ValueError:
                pass
    return _string(normalize_date(text, allow_partial=year is not None))


def _travel_range(value):
    """Recognize explicit spans, but never infer a numeric separator as a date span."""
    text = strip_date_wrapping_quotes(_string(value))
    parts = re.split(r"\s+(?:to|until|-)\s+|\s*[|–—]\s*", text, maxsplit=1, flags=re.I)
    if len(parts) != 2:
        # A plain hyphen is ambiguous unless each side is a complete date.
        complete = r"(?:\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[./-]\d{1,2}[./-]\d{2})"
        compact = re.fullmatch(rf"({complete})\s*-\s*({complete})", text)
        if not compact:
            return None
        parts = list(compact.groups())
    current_year = date.today().year
    start = _one_date(parts[0], current_year)
    try:
        start_dt = datetime.strptime(start, "%d/%m/%Y")
    except ValueError:
        return None
    end = _one_date(parts[1], start_dt.year)
    try:
        end_dt = datetime.strptime(end, "%d/%m/%Y")
    except ValueError:
        return None
    end_clean = strip_date_wrapping_quotes(parts[1])
    end_has_year = bool(re.search(r"\b(?:\d{2}|\d{4})$", end_clean)) and bool(
        re.search(r"(?:[a-zA-Z]|\d{1,2})[ ./-]+(?:\d{2}|\d{4})$", end_clean)
    )
    # Compact month names and ISO dates are independently complete too.
    end_has_year = end_has_year or bool(re.fullmatch(r"\d{1,2}[A-Za-z]{3,9}\d{2,4}|\d{4}-\d{1,2}-\d{1,2}", end_clean))
    # A two-component numeric date never contains a year.
    if re.fullmatch(r"\d{1,2}[/.-]\d{1,2}", parts[1].strip()):
        end_has_year = False
    if end_dt < start_dt and not end_has_year and end_dt.month < start_dt.month:
        end_dt = end_dt.replace(year=end_dt.year + 1)
    return start_dt.strftime("%d/%m/%Y"), end_dt.strftime("%d/%m/%Y")


def _normalize(rec, defaults, lookup, issues):
    row = {key: _string(rec.get(key)) for key in INTAKE_COLUMNS}
    if not row["full_name"]:
        row["full_name"] = " ".join(_string(rec.get(k)) for k in ("given_name", "middle_name", "surname") if _string(rec.get(k)))
    name = row["full_name"].upper()
    title = re.search(r"\b(MASTER|MSTR|MISS|MRS|MR|MS|INF-F)\b", name)
    if title:
        inferred = _gender(title.group(1))
        if not row["gender"]:
            row["gender"] = inferred
        elif _gender(row["gender"]) != inferred:
            issues.append(_issue("error", "gender", "Name title conflicts with supplied gender", row))
    row["full_name"] = re.sub(r"\b(?:MASTER|MSTR|MISS|MRS|MR|MS|INF-F)\b\.?", "", name)
    row["full_name"] = " ".join(row["full_name"].split())
    row["gender"] = _gender(row["gender"])
    row["passport_number"] = re.sub(r"\s+", "", row["passport_number"]).upper()

    span = _travel_range(row["start_date"])
    if span:
        range_start, range_end = span
        row["start_date"] = range_start
        if row["end_date"] and _one_date(row["end_date"]) != range_end:
            issues.append(_issue("error", "end_date", "Travel range conflicts with stated end date", row))
        else:
            row["end_date"] = range_end
    for field in ("start_date", "end_date", "dob"):
        row[field] = strip_date_wrapping_quotes(row[field])
        if not row[field] and defaults.get(field):
            row[field] = _string(defaults[field])
            issues.append(_issue("info", field, "Filled from explicit common default", row))
        row[field] = strip_date_wrapping_quotes(row[field])
        if field == "dob" and (re.fullmatch(r"\d{1,2}[/.-]\d{1,2}", row[field]) or re.fullmatch(r"\d{1,2} [A-Za-z]+", row[field])):
            issues.append(_issue("error", field, "DOB year missing", row))
        else:
            row[field] = _one_date(row[field], date.today().year if field != "dob" else None)
    for field in ("address_line_1", "cr_reference"):
        if not row[field] and defaults.get(field):
            row[field] = _string(defaults[field])
            issues.append(_issue("info", field, "Filled from explicit common default", row))
    nationality = _string(rec.get("nationality"))
    if nationality and nationality.upper() not in ("INDIA", "INDIAN"):
        issues.append(_issue("warning", "nationality", "Non-Indian or unspecified nationality supplied; verify eligibility and residence separately", row))
    destination = _string(rec.get("destination"))
    if destination:
        dest_text = "Destination: " + destination
        if dest_text not in row["remarks"]:
            row["remarks"] = "; ".join(x for x in (row["remarks"], dest_text) if x)
    combined = _string(rec.get("nominee_combined"))
    if combined:
        relation = r"(?:SPOUSE|WIFE|HUSBAND|MOTHER|FATHER|SON|DAUGHTER|SISTER|BROTHER|PARENT|GUARDIAN|SELF|LEGAL HEIR)"
        match = re.fullmatch(r"(.+?)\s*(?:[,/;:-]\s*(" + relation + r")|\(\s*(" + relation + r")\s*\))\s*", combined, re.I)
        if match:
            nominee, rel = match.group(1), match.group(2) or match.group(3)
            if not row["nominee"]:
                row["nominee"] = nominee.strip()
            if not row["nominee_relation"]:
                row["nominee_relation"] = rel.strip()
        else:
            if not row["nominee"]:
                row["nominee"] = combined
            issues.append(_issue("warning", "nominee_relation", "Combined nominee field needs relationship confirmation", row))
    if not row["pincode"]:
        match = re.search(r"\b\d{6}\b", row["address_line_1"])
        if match:
            row["pincode"] = match.group(0)
    if lookup and re.fullmatch(r"\d{6}", row["pincode"]):
        location = lookup.get_location(row["pincode"])
        for field in ("city", "district", "state", "country"):
            if not row[field] and location.get(field):
                row[field] = location[field]
            elif row[field] and location.get(field) and row[field].casefold() != location[field].casefold():
                issues.append(_issue("warning", field, "Stated location differs from PIN master; source retained", row))
    # Preserve locality-bearing address, do not strip substrings such as CITY.
    for field in ("city", "district", "state", "country", "nominee", "nominee_relation", "ifsc_code", "nominee_ifsc_code"):
        row[field] = row[field].upper()
    row["nominee_relation"] = RELATIONSHIP_MAP.get(row["nominee_relation"], row["nominee_relation"])
    emergency = row["emergency_contact_number"]
    if emergency and not row["emergency_contact_name"]:
        match = re.fullmatch(r"(.+?)\s*[-–—,:]\s*((?:\+91[ -]?)?[0-9][0-9 ()-]{8,15})", emergency)
        if match and re.search(r"[A-Za-z]", match.group(1)):
            digits = re.sub(r"\D", "", match.group(2))
            if len(digits) in (10, 12) and (len(digits) == 10 or digits.startswith("91")):
                row["emergency_contact_name"] = match.group(1).strip()
                row["emergency_contact_number"] = digits[-10:]
    for field in ("mobile_number", "phone_number", "emergency_contact_number"):
        value = row[field].strip()
        if value.startswith("+91"):
            value = value[3:]
        if re.fullmatch(r"[+()\s\-\d]+", value):
            row[field] = re.sub(r"\D", "", value)
    if not row["mobile_number"] and row["phone_number"]:
        row["mobile_number"] = row["phone_number"]
    row["email"] = _plain_cell(row["email"]).lower()
    for field in ("mobile_number", "email"):
        if (not row[field] or row[field] == DEFAULT_VALUES[field]) and defaults.get(field):
            row[field] = _string(defaults[field])
            issues.append(_issue("info", field, "Filled from explicit common default", row))
    for field in ("mobile_number", "email", "nominee", "nominee_relation"):
        if not row[field]:
            row[field] = DEFAULT_VALUES[field]
            issues.append(_issue("warning", field, "Portal fallback value inserted; confirm before issuance", row))
    if not row["past_illness"]:
        row["past_illness"] = DEFAULT_VALUES["past_illness"]
        issues.append(_issue("info", "past_illness", "Default NO inserted for missing Past Illness; confirm before issuance", row))
    return row


def _deduplicate(rows, issues):
    exact = {}
    retained = []
    compare = DOLPHIN_FIELDS + ["address_line_2", "phone_number"]
    for row in rows:
        trip_key = tuple(row[k] for k in ("passport_number", "start_date", "end_date"))
        signature = tuple(row.get(f, "") for f in compare)
        # Never collapse passengers across different trips or with uncertain dates.
        key = (trip_key, signature)
        try:
            complete_trip = bool(trip_key[0]) and datetime.strptime(trip_key[1], "%d/%m/%Y") <= datetime.strptime(trip_key[2], "%d/%m/%Y")
        except ValueError:
            complete_trip = False
        if complete_trip and key in exact:
            former = exact[key]
            for p in PROVENANCE:
                former[p] = "; ".join(dict.fromkeys((former[p] + "; " + row[p]).split("; ")))
            issues.append(_issue("info", "duplicate", "Exact duplicate consolidated; all source references retained", former))
            continue
        if complete_trip:
            exact[key] = row
        retained.append(row)
    return retained


def validate_intake(df):
    """Revalidate edited canonical records; returns one issue row per problem."""
    issues = []
    rows = [{k: _string(v) for k, v in row.items()} for row in df.to_dict("records")]
    groups = {}
    for i, row in enumerate(rows, 1):
        present = set()
        for field, message in validate_row(row, i - 1):
            issues.append(_issue("error", field, message.split(":")[0], row, i))
            present.add(field)
        for field in REQUIRED:
            if not row.get(field) and field not in present:
                issues.append(_issue("error", field, "Required field missing", row, i))
        if row.get("pincode") and not re.fullmatch(r"\d{6}", row["pincode"]):
            issues.append(_issue("warning", "pincode", "PIN is not six digits; verify as applicable", row, i))
        for field in ("mobile_number", "email"):
            if row.get(field) == DEFAULT_VALUES[field]:
                issues.append(_issue("warning", field, "Placeholder contact detail; confirm", row, i))
        key = tuple(row.get(k, "") for k in ("passport_number", "start_date", "end_date"))
        if all(key):
            groups.setdefault(key, []).append((i, row))
    for group in groups.values():
        if len(group) < 2:
            continue
        distinct = {tuple(row.get(f, "") for f in DOLPHIN_FIELDS) for _, row in group}
        for i, row in group:
            issues.append(_issue("error" if len(distinct) > 1 else "warning", "duplicate",
                                 "Conflicting records for same passport and trip; choose correct row manually" if len(distinct) > 1 else
                                 "Duplicate record for same passenger and trip", row, i))
    return pd.DataFrame(issues, columns=ISSUE_COLUMNS)


def combine_reviewed_intake(previous, incoming, previous_issues=None, incoming_issues=None):
    """Append newly parsed canonical rows while retaining edits and source notices.

    Collapse exact duplicates only when passport and confirmed trip agree;
    conflicting records remain separate and are revalidated for review.
    """
    merged = pd.concat([previous, incoming], ignore_index=True).fillna("")
    notices = []
    for report in (previous_issues, incoming_issues):
        if report is not None and not report.empty and "row_index" in report.columns:
            notices.extend(report[report["row_index"].isna()].to_dict("records"))
    rows=merge_passport_rows(merged.to_dict("records"),lambda severity,field,reason,row:notices.append(_issue(severity,field,reason,row)),
                             placeholders={k:DEFAULT_VALUES[k] for k in ("mobile_number","email","nominee","nominee_relation")})
    rows = _deduplicate(rows, notices)
    records = pd.DataFrame(rows, columns=merged.columns)
    source_issues = pd.DataFrame(notices, columns=ISSUE_COLUMNS)
    current = validate_intake(records)
    issues = pd.concat([source_issues, current], ignore_index=True).drop_duplicates()
    return records, issues


def collect_intake(files=(), pasted_text="", defaults=None, pin_master_path=None):
    """Parse all inputs in memory into editable canonical data and a source-aware issue report."""
    defaults = defaults or {}
    issues = []
    raw = []
    for file in files or ():
        try:
            name, payload = _read_file(file)
            raw.extend(_parse_file(name, payload, issues))
        except Exception as exc:
            issues.append(_issue("error", "input", f"Could not open file: {type(exc).__name__}"))
    if pasted_text.strip():
        parsed = _parse_text(pasted_text, "Pasted text", "Email / text", issues)
        raw.extend(parsed)
        if not parsed:
            issues.append(_issue("warning", "input", "Pasted text has no recognizable passenger structure; use labeled fields or a table"))
    lookup = None
    if pin_master_path:
        try:
            from modules.pax.lookup import PinLookup
            lookup = PinLookup(pin_master_path)
        except Exception as exc:
            issues.append(_issue("warning", "pincode", f"PIN master unavailable: {type(exc).__name__}"))
    raw=merge_passport_rows(raw,lambda severity,field,reason,row:issues.append(_issue(severity,field,reason,row)))
    rows = _deduplicate([_normalize(r, defaults, lookup, issues) for r in raw], issues)
    df = pd.DataFrame(rows, columns=INTAKE_COLUMNS).fillna("")
    report = pd.concat([pd.DataFrame(issues, columns=ISSUE_COLUMNS), validate_intake(df)], ignore_index=True)
    return df, report


def _shared_strings(payload):
    """Convert openpyxl inline strings into shared strings required by Dolphin."""
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cns = "http://schemas.openxmlformats.org/package/2006/content-types"
    rns = "http://schemas.openxmlformats.org/package/2006/relationships"
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"
    strings = []
    indices = {}
    count = 0
    source = zipfile.ZipFile(io.BytesIO(payload))
    out_buffer = io.BytesIO()
    with source, zipfile.ZipFile(out_buffer, "w", zipfile.ZIP_DEFLATED) as out:
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                root = ET.fromstring(data)
                for cell in root.iter(f"{{{main}}}c"):
                    if cell.get("t") != "inlineStr":
                        continue
                    inline = cell.find(f"{{{main}}}is")
                    if inline is None:
                        continue
                    value = "".join(t.text or "" for t in inline.iter(f"{{{main}}}t"))
                    if value not in indices:
                        indices[value] = len(strings)
                        strings.append(value)
                    cell.remove(inline)
                    cell.set("t", "s")
                    ET.SubElement(cell, f"{{{main}}}v").text = str(indices[value])
                    count += 1
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif item.filename == "[Content_Types].xml":
                root = ET.fromstring(data)
                ET.SubElement(root, f"{{{cns}}}Override", {"PartName": "/xl/sharedStrings.xml",
                    "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"})
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif item.filename == "xl/_rels/workbook.xml.rels":
                root = ET.fromstring(data)
                ids = {node.get("Id") for node in root}
                n = 1
                while f"rId{n}" in ids:
                    n += 1
                ET.SubElement(root, f"{{{rns}}}Relationship", {"Id": f"rId{n}", "Target": "sharedStrings.xml",
                    "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"})
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            if item.filename != "xl/sharedStrings.xml":
                out.writestr(item, data)
        sst = ET.Element(f"{{{main}}}sst", count=str(count), uniqueCount=str(len(strings)))
        for value in strings:
            text = ET.SubElement(ET.SubElement(sst, f"{{{main}}}si"), f"{{{main}}}t")
            if value != value.strip():
                text.set(xml_space, "preserve")
            text.text = value
        out.writestr("xl/sharedStrings.xml", ET.tostring(sst, encoding="utf-8", xml_declaration=True))
    return out_buffer.getvalue()


def export_dolphin_template(df, template, include_source_sheet=False):
    """Exact 37-column Sheet1, optionally followed by a reference-only source sheet column."""
    if isinstance(template, (str, Path)):
        workbook = load_workbook(template, keep_links=False)
    elif isinstance(template, bytes):
        workbook = load_workbook(io.BytesIO(template), keep_links=False)
    else:
        template.seek(0)
        workbook = load_workbook(template, keep_links=False)
    if workbook.sheetnames != ["Sheet1"]:
        raise ValueError("Dolphin template must have exactly one worksheet, Sheet1")
    sheet = workbook["Sheet1"]
    headers = [sheet.cell(1, i).value for i in range(1, 38)]
    if headers != DOLPHIN_HEADERS or any(sheet.cell(1, i).value is not None for i in range(38, sheet.max_column + 1)):
        raise ValueError("Dolphin template must retain the exact approved 37 headers")
    styles = [copy(sheet.cell(2, i)._style) for i in range(1, 38)]
    height = sheet.row_dimensions[2].height
    # Optional reference column is appended after, never interleaved with portal headers.
    if include_source_sheet:
        header = sheet.cell(1, 38, "SOURCE SHEET NAME")
        header._style = copy(sheet.cell(1, 37)._style)
        sheet.column_dimensions["AL"].width = 28
    # Delete old sample rows and their comments/hyperlinks. Keep headers and styles.
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)
    for row_index, row in enumerate(df.to_dict("records"), 2):
        if height:
            sheet.row_dimensions[row_index].height = height
        for col, field in enumerate(DOLPHIN_FIELDS, 1):
            cell = sheet.cell(row_index, col)
            cell._style = styles[col - 1]
            if field in ("start_date", "end_date", "dob"):
                # The template adds an Excel apostrophe prefix to date cells.
                # Keep the date style/format but clear that prefix, even on blanks.
                cell.quotePrefix = False
            # Keep the original address in editable intake records. Export the
            # street/locality only after current location columns are known.
            value = strip_address_suffix(row) if field == "address_line_1" else _string(row.get(field, ""))
            if field == "past_illness" and not value:
                value = DEFAULT_VALUES["past_illness"]
            if field in ("city", "district") and value == ".":
                value = ""
            if not value:
                continue
            if field in ("start_date", "end_date", "dob"):
                value = normalize_date(value, allow_partial=False)
                try:
                    parsed_date = datetime.strptime(value, "%d/%m/%Y")
                except ValueError:
                    continue  # invalid date remains visible in review; draft export blank
                if is_date_format(cell.number_format):
                    cell.value = parsed_date
                    continue
            cell.value = value
            # Do not let user data beginning '=' become a spreadsheet formula.
            cell.data_type = "s"
        if include_source_sheet:
            cell = sheet.cell(row_index, 38)
            cell.value = _string(row.get("source_sheet_name", row.get("SOURCE SHEET NAME", "")))
            cell.data_type = "s"
    reset_sheet_view(sheet)
    out = io.BytesIO()
    workbook.save(out)
    return _shared_strings(out.getvalue())


def export_global_csv(df, include_source_sheet=False):
    """Use legacy exporter; guard against spreadsheet formula execution on open."""
    safe = df.copy().fillna("")
    for col in safe.columns:
        safe[col] = safe[col].map(_string)
    result = export_old_portal(safe)
    if include_source_sheet:
        source = next((c for c in ("source_sheet_name", "SOURCE SHEET NAME") if c in safe.columns), None)
        result["SOURCE SHEET NAME"] = safe[source].to_numpy() if source else ""
    for col in result.columns:
        result[col] = result[col].map(lambda v: "'" + v if isinstance(v, str) and v.startswith(("=", "+", "-", "@", "\t", "\r")) else v)
    return result.to_csv(index=False).encode("utf-8-sig")
