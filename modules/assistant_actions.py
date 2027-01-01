"""Pure, deterministic in-chat action execution. No UI and no paid APIs.

All inputs and outputs are bytes or session-owned data; only the existing policy
downloader uses a temporary directory for the duration of a download.
"""
from __future__ import annotations

import io
import re
import shutil
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd
import pdfplumber
from pypdf import PdfReader, PdfWriter

from modules import policy_downloader as downloader
from modules import policy_report_merger as report_merger
from modules.universal_intake import (
    collect_intake, combine_reviewed_intake, export_dolphin_template, export_global_csv,
)

ROOT = Path(__file__).resolve().parents[1]
DOLPHIN_TEMPLATE = ROOT / "assets" / "dolphin-template.xlsx"
PIN_MASTER = ROOT / "pin_master.xlsx"
MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MIME_CSV = "text/csv"
MIME_PDF = "application/pdf"
MIME_ZIP = "application/zip"


def _output(name, data, mime):
    return {"name": name, "data": bytes(data), "mime": mime}


def _result(message, outputs=(), preview=None, **kwargs):
    return {"message": message, "outputs": list(outputs), "preview": preview, **kwargs}


def _csv(df):
    # Do not execute formulas supplied by input files when users open QC CSVs.
    def safe(v):
        if isinstance(v, str) and v.lstrip().startswith(("=", "+", "-", "@", "\t", "\r")):
            return "'" + v
        return v
    return df.apply(lambda col: col.map(safe)).to_csv(index=False).encode("utf-8-sig")


def _issue_output(issues, name="processing_issues.csv"):
    return [_output(name, _csv(issues), MIME_CSV)] if issues is not None and not issues.empty else []


def _basename(name):
    clean = downloader.clean_filename(Path(str(name).replace("\\", "/")).stem)
    return clean[:140].strip(". ") or "document"


def _unique(name, ext, used):
    stem = downloader.clean_filename(name)[:140].strip(". ") or "document"
    path = f"{stem}.{ext}"
    suffix = 2
    while path.casefold() in used:
        path = f"{stem}_{suffix}.{ext}"
        suffix += 1
    used.add(path.casefold())
    return path


def _bad_file(filename, reason):
    return {"source_file": str(filename), "issue": reason}


def _inputs(files):
    return [(str(name), bytes(data)) for name, data in files or ()]


def _read_pdf(data):
    reader = PdfReader(io.BytesIO(data), strict=False)
    if reader.is_encrypted:
        # Password management is outside this tool. Never attempt passwords.
        raise ValueError("Password-protected PDF")
    if not reader.pages:
        raise ValueError("PDF has no pages")
    return reader


def _error_reason(exc):
    # Keep tracebacks and raw user data out of chat. Specific safe errors help.
    if isinstance(exc, ValueError) and str(exc) in {"Password-protected PDF", "PDF has no pages"}:
        return str(exc)
    return f"{type(exc).__name__}; check the file format or try exporting it again"


def _write_pages(reader, start, stop):
    writer = PdfWriter()
    for i in range(start, stop):
        writer.add_page(reader.pages[i])
    data = io.BytesIO()
    writer.write(data)
    return data.getvalue()


def export_intake_result(records, issues, portal="Dolphin portal", include_source_sheet=False):
    """Export reviewed conversational records; unresolved notices remain visible."""
    if records is None or records.empty:
        return _result("No identifiable passenger records were found. Review the source notices and try clearer files or labeled details.",
                       _issue_output(issues, "intake_issues.csv"), preview=records, records=records, issues=issues)
    if portal not in ("Dolphin portal", "Global portal"):
        return _result("Choose Dolphin portal or Global portal.", preview=records, records=records, issues=issues)
    try:
        if portal == "Dolphin portal":
            data = export_dolphin_template(records, DOLPHIN_TEMPLATE, include_source_sheet=include_source_sheet)
            output = _output("Dolphin_Group_Policy.xlsx", data, MIME_XLSX)
        else:
            output = _output("Global_Portal.csv", export_global_csv(records, include_source_sheet=include_source_sheet), MIME_CSV)
    except Exception as exc:
        return _result(f"Passenger records were extracted, but export failed: {type(exc).__name__}. Review or retry.",
                       _issue_output(issues, "intake_issues.csv"), preview=records, records=records, issues=issues)
    errors = int((issues["severity"] == "error").sum()) if issues is not None and "severity" in issues.columns else 0
    warnings = int((issues["severity"] == "warning").sum()) if issues is not None and "severity" in issues.columns else 0
    label = "draft" if errors or warnings else "file"
    message = f"Prepared {portal} {label} for {len(records)} passenger record(s)."
    if errors or warnings:
        message += f" There are {errors} error(s) and {warnings} warning(s); review them before upload."
    else:
        message += " Review the extracted values before uploading."
    if include_source_sheet:
        message += " Included SOURCE SHEET NAME as the final reference column."
    if "source_sheet_name" in records.columns and records["source_sheet_name"].astype(str).str.contains("Passport copy",case=False,regex=False).any():
        missing_trip = any(field in records.columns and records[field].fillna("").astype(str).str.strip().eq("").any()
                           for field in ("start_date","end_date"))
        if missing_trip:
            message += (" Passport issue/expiry dates are not travel dates. Please provide the actual travel period, "
                        "e.g. Common start date: 10/01/2027 and Common end date: 24/01/2027 on separate lines, "
                        "or correct specific rows if the trips differ.")
    return _result(message, [output, *_issue_output(issues, "intake_issues.csv")],
                   preview=records, records=records, issues=issues)


def _intake(files, pasted_text, options):
    portal = options.get("portal", "Dolphin portal")
    records, issues = collect_intake(files, pasted_text=pasted_text,
                                    defaults=options.get("defaults") or {},
                                    pin_master_path=PIN_MASTER)
    return _export_with_batches(records, issues, options)


def _export_with_batches(records, issues, options):
    portal = options.get("portal", "Dolphin portal")
    include_source_sheet = bool(options.get("include_source_sheet"))
    result = export_intake_result(records, issues, portal, include_source_sheet=include_source_sheet)
    if options.get("batch_size") and result["outputs"] and records is not None and not records.empty:
        try:
            batch = int(options["batch_size"])
            if not 1 <= batch <= 10000:
                raise ValueError()
            if len(records) > batch and any(o["name"] in ("Dolphin_Group_Policy.xlsx", "Global_Portal.csv") for o in result["outputs"]):
                b = io.BytesIO()
                with zipfile.ZipFile(b, "w", zipfile.ZIP_DEFLATED) as archive:
                    for i, start in enumerate(range(0, len(records), batch), 1):
                        part = records.iloc[start:start+batch]
                        if portal == "Dolphin portal":
                            archive.writestr(f"batch_{i:03d}.xlsx", export_dolphin_template(part, DOLPHIN_TEMPLATE, include_source_sheet=include_source_sheet))
                        else:
                            archive.writestr(f"batch_{i:03d}.csv", export_global_csv(part, include_source_sheet=include_source_sheet))
                result["outputs"].append(_output("passenger_batches.zip", b.getvalue(), MIME_ZIP))
                result["message"] += f" Also prepared {(len(records)+batch-1)//batch} batches."
        except (TypeError, ValueError):
            result["message"] += " Batch size was invalid; the complete file is still available."
        except Exception as exc:
            result["message"] += f" Batch export failed ({type(exc).__name__}); the complete file is still available."
    return result


def append_intake_result(previous, previous_issues, files, pasted_text, options):
    """Parse only the new inputs and re-export the entire active intake batch."""
    incoming, incoming_issues = collect_intake(files, pasted_text=pasted_text,
                                               defaults=options.get("defaults") or {},
                                               pin_master_path=PIN_MASTER)
    if incoming.empty:
        result = _export_with_batches(previous, previous_issues, options)
        result["message"] = (f"No new passenger records were identified. Your existing {len(previous)} "
                             "record(s) are still available; try clearer files or paste the new details.")
        result["outputs"].extend(_issue_output(incoming_issues, "new_input_issues.csv"))
        result["append_failed"] = True
        result["additional_issues"] = incoming_issues
        return result
    records, issues = combine_reviewed_intake(previous, incoming, previous_issues, incoming_issues)
    result = _export_with_batches(records, issues, options)
    net = len(records)-len(previous)
    result["message"] = (f"Updated current batch: {len(previous)} existing + {net} net new = "
                         f"{len(records)} passenger record(s). " + result["message"])
    if net < len(incoming):
        result["message"] += " Exact duplicate records were consolidated."
    result["message"] += "\n\nKeep adding files or details here, or choose New batch for a separate workbook."
    return result


def _merge_reports(files, options):
    usable = []
    failures = []
    for name, data in files:
        if Path(name).suffix.lower() != ".xlsx":
            failures.append(_bad_file(name, "Policy reports must be XLSX"))
            continue
        try:
            # Read each source once as a preflight; one damaged workbook must not
            # prevent the valid reports from merging through the original tool.
            report_merger.read_policy_report(io.BytesIO(data))
            usable.append(io.BytesIO(data))
        except Exception as exc:
            failures.append(_bad_file(name, f"Could not read policy report ({type(exc).__name__})"))
    issues = pd.DataFrame(failures, columns=["source_file", "issue"])
    if not usable:
        return _result("No supported policy reports could be read. Upload XLSX reports with the required policy columns.",
                       _issue_output(issues), issues=issues)
    merged, summary = report_merger.merge_policy_reports(usable)
    if merged.empty:
        return _result("Readable workbooks contained no policy records.", _issue_output(issues), preview=merged, issues=issues)
    # The original export restores hyperlinks; prevent formula values in cells
    # while retaining hyperlink targets. The URL column is never shown in preview.
    safe = merged.copy()
    for col in safe.columns:
        if col != "Policy Path URL":
            safe[col] = safe[col].map(lambda v: "'" + v if isinstance(v, str) and v.startswith("=") else v)
    data = report_merger.export_merged_report(safe)
    message = (f"Merged {summary['files_uploaded']} report(s): {summary['rows_read']} input rows, "
               f"{summary['duplicates_removed']} duplicate policy rows removed, {summary['final_records']} final rows.")
    if failures:
        message += f" {len(failures)} file(s) could not be merged; partial result and issue report attached."
    return _result(message, [_output("Combined_Policy_Report.xlsx", data, MIME_XLSX), *_issue_output(issues)],
                   preview=merged.drop(columns=["Policy Path URL"], errors="ignore"), issues=issues)


def _merge_pdfs(files, options):
    failures = []
    preview = []
    writer = PdfWriter()
    for name, data in files:
        if Path(name).suffix.lower() != ".pdf":
            failures.append(_bad_file(name, "Not a PDF"))
            continue
        try:
            reader = _read_pdf(data)
            count = len(reader.pages)
            # A single input must succeed completely before it is appended.
            validated = PdfReader(io.BytesIO(_write_pages(reader, 0, count)))
            start = len(writer.pages) + 1
            for page in validated.pages:
                writer.add_page(page)
            preview.append({"source_file": name, "pages": count, "output_start_page": start, "output_end_page": len(writer.pages)})
        except Exception as exc:
            failures.append(_bad_file(name, _error_reason(exc)))
    issues = pd.DataFrame(failures, columns=["source_file", "issue"])
    if not preview:
        return _result("No readable PDFs were found.", _issue_output(issues), issues=issues)
    result = io.BytesIO()
    writer.write(result)
    message = f"Merged {len(preview)} PDF(s), preserving their input order and all {len(writer.pages)} pages."
    if failures:
        message += f" {len(failures)} input(s) could not be merged; check the issue report."
    return _result(message, [_output("Merged_Documents.pdf", result.getvalue(), MIME_PDF), *_issue_output(issues)],
                   preview=pd.DataFrame(preview), issues=issues)


def clean_policy_name_segment(raw: str) -> str:
    """
    Clean the raw text after 'Insured Name:' or similar into a proper name.
    - Drop tokens with digits (e.g. '2Date', 'Dat1e')
    - Stop at label tokens like DATE / BIRTH / DOB
    - Keep only A–Z tokens that look like names
    """
    if not raw:
        return ""

    tokens = re.split(r"\s+", raw.strip())
    cleaned_tokens: List[str] = []

    for tok in tokens:
        core = tok.strip(",:/()")
        if not core:
            continue

        up = core.upper()

        # Stop when we hit label-ish tokens
        if up in {"DATE", "DAT", "BIRTH", "DOB"}:
            break

        # Drop OCR garbage containing digits
        if re.search(r"\d", core):
            continue

        # Drop useless filler (from "Date of Birth")
        if up in {"OF"}:
            continue

        # Only keep alphabetic name-looking tokens
        if not re.match(r"^[A-Z][A-Z'-]*$", up):
            continue

        cleaned_tokens.append(core)

    if not cleaned_tokens:
        # Fallback – return trimmed raw if everything was filtered out
        return raw.strip()

    return " ".join(cleaned_tokens)


def extract_policy_metadata_from_text(full_text: str) -> Dict[str, str]:
    """
    Extract policy-level metadata from one policy's text:
      - Name
      - Assist No (travel/assist/certificate/card code)
      - Start Date
      - End Date
      - Date of Birth
      - Passport Number
    Handles both old 'TRAVEL PROTECTION CARD' PDFs and newer ICICI/Asego policies.
    """
    meta = {
        "Name": "",
        "Assist No": "",
        "Start Date": "",
        "End Date": "",
        "Date of Birth": "",
        "Passport Number": "",
    }

    def first_match(pattern: str, flags=re.IGNORECASE) -> str:
        m = re.search(pattern, full_text, flags)
        return m.group(1).strip() if m else ""

    # ----- Assist No / Certificate / Card code -----
    assist = ""

    # 1) Certificate No (prefer this; clean in certificate section)
    m = re.search(
        r"Certificate\s+No\s*[:.]?\s*([A-Z0-9]+)",
        full_text,
        flags=re.IGNORECASE,
    )
    if m:
        candidate = m.group(1).strip()
        if re.search(r"\d", candidate) and len(candidate) >= 5:
            assist = candidate

    # 2) Assist No
    if not assist:
        m = re.search(
            r"Assist\s*No\.?\s*[:.]?\s*([A-Z0-9]+)",
            full_text,
            flags=re.IGNORECASE,
        )
        if m:
            candidate = m.group(1).strip()
            if re.search(r"\d", candidate) and len(candidate) >= 5:
                assist = candidate

    # 3) Travel Protection Card line: ICxxxx right under the heading
    if not assist:
        m = re.search(
            r"Travel\s+Protection\s+Card\s*[\r\n]+([A-Z0-9]{5,})",
            full_text,
            flags=re.IGNORECASE,
        )
        if m:
            candidate = m.group(1).strip()
            if re.search(r"\d", candidate):
                assist = candidate

    meta["Assist No"] = assist

    # ----- Name -----
    name = ""

    # Primary: "Insured Name: <line>"
    m = re.search(
        r"Insured\s+Name\s*:\s*([^\r\n]+)",
        full_text,
        flags=re.IGNORECASE,
    )
    if m:
        name = clean_policy_name_segment(m.group(1))

    # Fallback: "Traveller" + next line on card
    if not name:
        m = re.search(
            r"Traveller\s*[\r\n]+([A-Za-z][A-Za-z\s\.'-]+)",
            full_text,
            flags=re.IGNORECASE,
        )
        if m:
            name = clean_policy_name_segment(m.group(1))

    # Very generic fallback: "Name: ..." but not "Name of ..."
    if not name:
        m = re.search(
            r"\bName\s*:\s*([^\r\n]+)",
            full_text,
            flags=re.IGNORECASE,
        )
        if m and "name of" not in m.group(0).lower():
            name = clean_policy_name_segment(m.group(1))

    meta["Name"] = name

    # ----- Start / End Date -----
    start_date = ""
    end_date = ""

    # 1) "Commencement Date: From: dd/mm/yyyy End Date: dd/mm/yyyy"
    m = re.search(
        r"Commencement\s+Date\s*:\s*From\s*:\s*([0-9/]+)\s*End\s*Date\s*:\s*([0-9/]+)",
        full_text,
        flags=re.IGNORECASE,
    )
    if not m:
        # 2) Card layout: Start Date\n<date> ... End Date\n<date>
        m = re.search(
            r"Start\s*Date\s*\n\s*([0-9/]+).*?End\s*Date\s*\n\s*([0-9/]+)",
            full_text,
            flags=re.IGNORECASE | re.DOTALL,
        )
    if not m:
        # 3) "Date of your travel : dd/mm/yyyy to dd/mm/yyyy"
        m = re.search(
            r"Date\s+of\s+your\s+travel\s*[:\-]?\s*([0-9/]+)\s*(?:to|-)\s*([0-9/]+)",
            full_text,
            flags=re.IGNORECASE,
        )

    if m:
        start_date = m.group(1).strip()
        end_date = m.group(2).strip()

    meta["Start Date"] = start_date
    meta["End Date"] = end_date

    # ----- Date of Birth -----
    meta["Date of Birth"] = first_match(
        r"Date\s+of\s+Birth.*?:\s*([0-9/]+)"
    )

    # ----- Passport Number -----
    meta["Passport Number"] = first_match(
        r"Passport\s+Number\s*[:\-]?\s*([A-Z0-9]+)"
    )

    return meta


def build_policy_filename(name: str, assist_no: str) -> str:
    """
    Build filename as 'Insured Full Name_AssistNo', cleaned for filesystem.
    """
    if name and assist_no:
        raw = f"{name}_{assist_no}"
    elif name:
        raw = name
    elif assist_no:
        raw = assist_no
    else:
        return "Policy"

    raw = re.sub(r'[\\/:"*?<>|]+', "", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    return raw.replace(" ", "_")

# -------------------------
# Invoice helpers
# -------------------------
def sanitize_invoice_name(name: str) -> str:
    """
    Clean up invoice filename: remove illegal characters, squeeze spaces.
    """
    name = name.strip()
    name = re.sub(r'[\\/:"*?<>|]+', "", name)
    name = re.sub(r"\s+", " ", name)
    return name or "Invoice"


def find_invoice_start_pages(pdf_bytes: bytes, trigger_text: str) -> List[int]:
    """
    Return 0-based page indices where a new invoice starts.

    We detect by presence of trigger_text (e.g. 'ADIONA TRAVELS PVT LTD'
    or 'Tax Invoice') in page text.
    """
    starts: List[int] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for i, page in enumerate(pdf.pages):
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            if trigger_text.upper() in text.upper():
                starts.append(i)
    return starts


def compute_invoice_ranges(start_pages: List[int], total_pages: int) -> List[Tuple[int, int]]:
    """
    Given 0-based start pages and total pages, return list of (start, end)
    page ranges (0-based, inclusive).
    """
    ranges: List[Tuple[int, int]] = []
    for idx, start in enumerate(start_pages):
        if idx < len(start_pages) - 1:
            end = start_pages[idx + 1] - 1
        else:
            end = total_pages - 1
        ranges.append((start, end))
    return ranges


def extract_invoice_metadata(pdf, start_idx: int, end_idx: int) -> Tuple[str, int, str, str]:
    """
    Extract invoice metadata from pages [start_idx, end_idx] using table extraction for robustness.
    Returns:
        invoice_no: str
        total_members: int
        first_member: str
        full_text: str
    """
    full_text = ""
    traveller_rows: List[Tuple[int, str]] = []

    for i in range(start_idx, end_idx + 1):
        page = pdf.pages[i]
        page_text = page.extract_text() or ""
        full_text += page_text + "\n"

        # Extract tables from the page
        try:
            tables = page.extract_tables() or []
        except Exception:
            tables = []

        for table in tables:
            if not table or len(table) < 2:
                # Need at least header + one row
                continue

            headers_raw = table[0]
            headers = [(cell or "").strip().lower() for cell in headers_raw]

            # --- Detect column indices dynamically ---
            sr_idx = -1
            name_idx = -1

            for col_idx, h in enumerate(headers):
                h_norm = " ".join(h.split())  # normalize spaces

                # Sr No column (handles 'sr no', 'sr. no', 's no', 's. no', etc)
                if sr_idx == -1 and (
                    ("sr" in h_norm and "no" in h_norm)
                    or "s. no" in h_norm
                    or "s. no." in h_norm
                    or "s.no" in h_norm
                ):
                    sr_idx = col_idx

                # Name column (handles traveller/member/passenger/insured variants)
                if name_idx == -1 and ("name" in h_norm) and (
                    "traveller" in h_norm
                    or "traveler" in h_norm
                    or "member" in h_norm
                    or "passenger" in h_norm
                    or "insured" in h_norm
                ):
                    name_idx = col_idx

            # If we cannot locate a name column, this is not the traveller table
            if name_idx == -1:
                continue

            # --- Parse data rows ---
            for row in table[1:]:
                if not row or len(row) <= name_idx:
                    continue

                # Sr No (optional; use 0 if missing/not numeric)
                sr_val = row[sr_idx] if (sr_idx != -1 and sr_idx < len(row)) else None
                sr_no = 0
                if sr_val is not None:
                    digits = re.sub(r"\D", "", str(sr_val))
                    if digits.isdigit():
                        sr_no = int(digits)

                # Name cell
                name_val = row[name_idx]
                if not name_val:
                    continue

                name = re.sub(r"\s+", " ", str(name_val).strip())
                if not name:
                    continue

                # Basic validation: only letters, spaces, dots, hyphens, apostrophes
                if not re.match(r"^[A-Za-z\s\.\'-]+$", name):
                    continue

                traveller_rows.append((sr_no, name))

    # --- Process extracted traveller rows ---
    if traveller_rows:
        # Prefer rows with sr_no > 0; if none, fallback to raw order
        rows_with_sr = [t for t in traveller_rows if t[0] > 0]
        if rows_with_sr:
            first_member = min(rows_with_sr, key=lambda x: x[0])[1]
            total_members = max(sr for sr, _ in rows_with_sr)
        else:
            first_member = traveller_rows[0][1]
            total_members = len(traveller_rows)
    else:
        first_member = ""
        total_members = 0

    # --- Extract invoice number from full_text (your existing logic) ---
    invoice_no = ""
    for pattern in [
        r"Invoice\s*no\.?\s*[:\-]?\s*([A-Za-z0-9\-\/]+)",
        r"Invoice\s*No\.?\s*[:\-]?\s*([A-Za-z0-9\-\/]+)",
    ]:
        m = re.search(pattern, full_text, flags=re.IGNORECASE)
        if m:
            invoice_no = m.group(1).strip()
            break

    return invoice_no, total_members, first_member, full_text


def _page_texts(data, reader):
    """Extract text for markers; preserve unreadable pages via the PDF reader."""
    failures = []
    texts = [""] * len(reader.pages)
    try:
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            for i, page in enumerate(pdf.pages):
                try:
                    texts[i] = page.extract_text() or ""
                except Exception:
                    failures.append(i + 1)
    except Exception:
        # Still permit pypdf fallback; neither parser is an OCR engine.
        failures = list(range(1, len(texts) + 1))
    for i, text in enumerate(texts):
        if text:
            continue
        try:
            texts[i] = reader.pages[i].extract_text() or ""
        except Exception:
            if i + 1 not in failures:
                failures.append(i + 1)
    return texts, sorted(set(failures))


def _split_ranges(mode, texts, pages_per_document, trigger):
    count = len(texts)
    if mode == "fixed":
        size = pages_per_document
        return [(i, min(i + size, count), "short final group" if min(i + size, count) - i < size else "")
                for i in range(0, count, size)]
    marker = "TRAVEL PROTECTION CARD" if mode == "card" else trigger
    marker = " ".join(marker.upper().split())
    starts = [i for i, text in enumerate(texts) if marker in " ".join(text.upper().split())]
    if not starts:
        return [(0, count, "Unclassified: no marker found")]
    ranges = []
    if starts[0] > 0:
        ranges.append((0, starts[0], "Unclassified: before first marker"))
    ranges.extend((start, starts[i + 1] if i + 1 < len(starts) else count, "")
                  for i, start in enumerate(starts))
    return ranges


def _split_pdfs(files, options):
    mode = options.get("split_mode", "fixed")
    if mode not in ("fixed", "card", "invoice"):
        return _result("Choose fixed pages, TRAVEL PROTECTION CARD, or invoice trigger mode.")
    trigger = str(options.get("trigger") or "").strip()
    if mode == "invoice" and not trigger:
        return _result("Enter the invoice start-page trigger, such as Tax Invoice, and try again.")
    try:
        size = int(options.get("pages_per_document", 4))
        if size < 1:
            raise ValueError()
    except (TypeError, ValueError):
        return _result("Pages per document must be a positive whole number.")
    manifest = []
    failures = []
    files_processed = 0
    documents = []
    used = set()
    for name, data in files:
        if Path(name).suffix.lower() != ".pdf":
            failures.append(_bad_file(name, "Not a PDF"))
            continue
        try:
            reader = _read_pdf(data)
        except Exception as exc:
            failures.append(_bad_file(name, _error_reason(exc)))
            continue
        texts, text_failures = _page_texts(data, reader)
        ranges = _split_ranges(mode, texts, size, trigger)
        if text_failures:
            failures.append(_bad_file(name, f"Text extraction failed on {len(text_failures)} page(s); all readable PDF pages are retained"))
        source_docs = []
        source_manifest = []
        try:
            for index, (start, stop, warning) in enumerate(ranges, 1):
                full_text = "\n".join(texts[start:stop])
                meta = {}
                if warning.startswith("Unclassified"):
                    filename = _unique(f"{_basename(name)}_Unclassified_{start+1}-{stop}", "pdf", used)
                elif mode == "invoice":
                    try:
                        with pdfplumber.open(io.BytesIO(data)) as pdf:
                            invoice_no, total, first_name, _ = extract_invoice_metadata(pdf, start, stop - 1)
                    except Exception:
                        invoice_no, total, first_name = "", 0, ""
                    meta = {"Invoice Number": invoice_no, "First Traveller": first_name, "Members": total or ""}
                    stem = f"{first_name} x {total}" if first_name and total else first_name or invoice_no or f"Invoice_{index}"
                    filename = _unique(f"{_basename(name)}_{sanitize_invoice_name(stem)}", "pdf", used)
                    if not invoice_no and not first_name:
                        warning = "Invoice boundary found but no invoice metadata identified"
                else:
                    meta = extract_policy_metadata_from_text(full_text)
                    stem = build_policy_filename(meta["Name"], meta["Assist No"])
                    if not meta["Name"] and not meta["Assist No"]:
                        stem = f"Policy_{index}"
                    filename = _unique(f"{_basename(name)}_{stem}", "pdf", used)
                body = _write_pages(reader, start, stop)
                source_docs.append((filename, body))
                row = {"source_file": name, "output_file": filename, "start_page": start+1, "end_page": stop,
                       "pages": stop-start, "status": warning or "processed", **meta}
                source_manifest.append(row)
                if warning:
                    failures.append(_bad_file(name, warning + f" (pages {start+1}–{stop})"))
            # No source output is silently incomplete. If split serialization
            # fails, retain that readable input unchanged and explain why.
            if sum(r["pages"] for r in source_manifest) != len(reader.pages):
                raise ValueError("Page count discrepancy")
        except Exception as exc:
            failed_name = _unique(f"{_basename(name)}_Unclassified", "pdf", used)
            source_docs = [(failed_name, data)]
            source_manifest = [{"source_file": name, "output_file": failed_name, "start_page": 1,
                                "end_page": len(reader.pages), "pages": len(reader.pages),
                                "status": "Retained original after split error"}]
            failures.append(_bad_file(name, "Split failed; original PDF retained unchanged"))
        documents.extend(source_docs)
        manifest.extend(source_manifest)
        files_processed += 1
    issues = pd.DataFrame(failures, columns=["source_file", "issue"])
    if not documents:
        return _result("No readable PDF documents could be split.", _issue_output(issues), issues=issues)
    summary = pd.DataFrame(manifest)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as archive:
        for filename, data in documents:
            archive.writestr(filename, data)
        archive.writestr("split_summary.csv", _csv(summary))
        if not issues.empty:
            archive.writestr("processing_issues.csv", _csv(issues))
    count = len(documents)
    identified = int((~summary["status"].str.startswith(("Unclassified", "Retained original"))).sum())
    message = (f"Processed {files_processed} PDF(s) into {count} file(s), preserving all {int(summary['pages'].sum())} "
               f"readable source pages. Identified {identified} split group(s).")
    if failures:
        message += f" {len(failures)} issue(s), including partial or unclassified groups, require review."
    return _result(message,
                   [_output("Split_Documents.zip", out.getvalue(), MIME_ZIP), _output("split_summary.csv", _csv(summary), MIME_CSV), *_issue_output(issues)],
                   preview=summary, issues=issues)


def _download_policies(files, options):
    frames = []
    source_failures = []
    for name, data in files:
        if Path(name).suffix.lower() != ".xlsx":
            source_failures.append(_bad_file(name, "Policy download reports must be XLSX"))
            continue
        try:
            frame = downloader.read_policy_links(io.BytesIO(data))
            if frame.empty:
                source_failures.append(_bad_file(name, "No records found"))
                continue
            frames.append(frame)
        except Exception as exc:
            source_failures.append(_bad_file(name, f"Could not read download report ({type(exc).__name__})"))
    input_issues = pd.DataFrame(source_failures, columns=["source_file", "issue"])
    if not frames:
        return _result("Upload a valid policy report with Policy Path hyperlinks.", _issue_output(input_issues), issues=input_issues)
    links = pd.concat(frames, ignore_index=True)
    policy_count, premium_total, missing_premium = downloader.get_download_summary(links)
    summary = (f"Total policies: {policy_count:,}\n\n"
               f"Total premium: {downloader.format_policy_premium(premium_total, missing_premium)}"
               "\n\nReport totals include all readable policy rows, regardless of PDF download success.")
    if source_failures:
        summary += f"\n\nTotals exclude {len(source_failures)} unreadable or empty input report(s)."
    # Keep external signed URLs out of preview and QC reports.
    preview = links.drop(columns=["url"], errors="ignore")
    if not links["is_valid"].any():
        invalid = links[["policy_number", "traveller_name", "validation_error"]].rename(columns={"validation_error": "reason"})
        return _result(summary + "\n\nNo valid policy hyperlinks were found; no network download was attempted.",
                       [*_issue_output(input_issues), _output("failure_report.csv", _csv(invalid), MIME_CSV)],
                       preview=preview, issues=input_issues)
    path = None
    try:
        path, downloaded, failed, elapsed, failures = downloader.download_policy_pdfs(
            links, hub_wise=bool(options.get("hub_wise", False)))
        path = Path(path)
        zip_name = path.name  # Keep the safe, Classic downloader-generated filename.
        zip_bytes = path.read_bytes()
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
            if archive.testzip():
                raise ValueError("Generated ZIP failed integrity check")
        failure_df = pd.DataFrame(failures, columns=["policy_number", "traveller_name", "reason"])
    except Exception as exc:
        return _result(summary + f"\n\nPolicy download could not finish ({type(exc).__name__}); no complete ZIP is available.",
                       _issue_output(input_issues), preview=preview, issues=input_issues)
    finally:
        if path is not None:
            # The existing downloader returns the path inside its own temporary
            # policy_download_* directory. Never remove anything else.
            try:
                folder = Path(path).parent
                if folder.name.startswith("policy_download_"):
                    shutil.rmtree(folder, ignore_errors=True)
            except OSError:
                pass
    message = summary + f"\n\nPolicy download finished: {downloaded} downloaded, {failed} failed."
    if source_failures:
        message += f" {len(source_failures)} input report(s) were unreadable."
    if downloaded == 0:
        message += " The ZIP includes the failure report; no policy PDFs were downloaded."
    return _result(message, [_output(zip_name, zip_bytes, MIME_ZIP),
                             *_issue_output(failure_df, "failure_report.csv"), *_issue_output(input_issues)],
                   preview=preview, issues=input_issues)


def execute_action(route, files, pasted_text="", options=None):
    """Execute the selected tool directly; no navigation, model calls or side effects
    besides the explicitly requested policy download.
    """
    key = getattr(route, "key", route)
    opts = dict(options or {})
    try:
        items = _inputs(files)
        if key == "intake":
            return _intake(items, pasted_text or "", opts)
        if key == "report_merger":
            return _merge_reports(items, opts)
        if key == "merge":
            return _merge_pdfs(items, opts)
        if key == "split":
            return _split_pdfs(items, opts)
        if key == "policy":
            return _download_policies(items, opts)
        return _result("Choose one supported operation before processing.")
    except Exception as exc:
        return _result(f"Operation could not finish ({type(exc).__name__}). Check the inputs and retry.")
