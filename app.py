import streamlit as st
from pypdf import PdfReader, PdfWriter
import pdfplumber
import io
import os
import zipfile
import re
import time
import math
import tempfile
import pandas as pd
from pathlib import Path
from typing import Any, Tuple, Dict, List
from modules.pax.pipeline import process_file
from openpyxl.styles import PatternFill
from datetime import date
from copy import copy



# -------------------------
# Page config + CSS
# -------------------------
st.set_page_config(
    page_title="Operations Toolkit",
    page_icon="🧰",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
      .stApp { background: #F7F7F7; }
      .block-container {
          max-width: 1320px;
          padding-top: 2rem;
          padding-bottom: 2rem;
      }
      [data-testid="stSidebar"] {
          border-right: 1px solid #D9D9D9;
          background: #F7F7F7;
      }
      [data-testid="stSidebarContent"] { background: #F7F7F7; }
      @media (min-width: 768px) {
          [data-testid="stSidebar"][data-collapsed="false"] {
              width: 16.875rem !important;
              min-width: 16.875rem !important;
              max-width: 16.875rem !important;
          }
      }
      [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
          gap: .38rem;
      }
      [data-testid="stSidebar"] .stButton button {
          justify-content: flex-start;
          min-height: 2.6rem;
          text-align: left;
          padding-inline: .85rem;
      }
      [data-testid="stVerticalBlockBorderWrapper"] {
          background: #FFFFFF;
          border-radius: .85rem;
      }
      .tool-hero {
          border: 1px solid #D9D9D9;
          border-top: 4px solid #0F766E;
          background: #FFFFFF;
          border-radius: 1rem;
          padding: 1.4rem 1.6rem;
          margin-bottom: .75rem;
      }
      .tool-hero .eyebrow {
          font-size: .75rem;
          letter-spacing: .12em;
          font-weight: 700;
          text-transform: uppercase;
          color: #0F766E;
      }
      .tool-hero h1 {
          font-size: clamp(1.8rem, 4vw, 2.6rem);
          margin: .3rem 0 .45rem;
          padding: 0;
          color: #262730;
          line-height: 1.16;
      }
      .tool-hero p {
          margin: 0;
          color: #5F6368;
          max-width: 55rem;
          font-size: .98rem;
          line-height: 1.52;
      }
      .tool-kicker {
          font-size: .78rem;
          font-weight: 700;
          letter-spacing: .06em;
          color: #0F766E;
          text-transform: uppercase;
      }
      .footer {
          color: #5F6368;
          text-align: center;
          margin-top: 1.25rem;
          font-size: .82rem;
      }
      @media (max-width: 640px) {
          .block-container { padding-top: 1.5rem; padding-inline: 1rem; }
          .tool-hero { padding: 1rem; }
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# -------------------------
# Navigation + session
# -------------------------
# A per-browser-session layout preference; never changes another user's app.
# Explicit query URLs also let new users bookmark the familiar interface.
if "interface_mode" not in st.session_state:
    st.session_state["interface_mode"] = "classic" if st.query_params.get("view") == "classic" else "v2"
CLASSIC_MODE = st.session_state["interface_mode"] == "classic"
CLASSIC_ROUTES = {"home", "csv", "policy", "report_merger", "split", "merge"}


def switch_interface():
    classic = st.session_state.get("interface_mode") == "classic"
    st.session_state["interface_mode"] = "v2" if classic else "classic"
    st.query_params["view"] = st.session_state["interface_mode"]
    # Preserve the screen on the five shared tools. A v2-only screen has no
    # classic equivalent, so go home rather than showing an inaccessible page.
    if not classic and st.session_state.get("page") not in CLASSIC_ROUTES:
        st.session_state["page"] = "home"

if CLASSIC_MODE:
    st.markdown("""<style>
      .stApp {background: #F7F7F7; color: #262730;}
      .block-container {max-width: 760px; padding-top: 2.5rem; padding-bottom: .5rem;}
      [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"] {display: none;}
      .stButton button[kind="secondary"] {background: #fff; color: #31333F; border: 1px solid #D6D6D6;}
      h1,h2,h3 {color: #262730;}
      div[data-testid="stVerticalBlock"] {gap: .6rem;}
    </style>""", unsafe_allow_html=True)

# Keep this control in the main content, so it is available even when the
# sidebar is collapsed or hidden and on both desktop and mobile.
_, switch_col = st.columns([3, 2])
with switch_col:
    st.button("Switch to V2" if CLASSIC_MODE else "Switch to Classic", key="switch_interface_mode", on_click=switch_interface, use_container_width=True,
              help="Change only your layout. Finish or download work in a v2-only tool before switching to Classic.")
    st.caption("Classic view · same tools" if CLASSIC_MODE else "V2 workspace · switch anytime")

if "page" not in st.session_state:
    st.session_state["page"] = "home" if CLASSIC_MODE else "assistant"

if "invoice_result" not in st.session_state:
    st.session_state["invoice_result"] = None

if "csv_formatter_result" not in st.session_state:
    st.session_state["csv_formatter_result"] = None

if "merger_uploader_key" not in st.session_state:
    st.session_state["merger_uploader_key"] = 0    

if "policy_download_result" not in st.session_state:
    st.session_state["policy_download_result"] = None

if "policy_upload_digest" not in st.session_state:
    st.session_state["policy_upload_digest"] = None

def go_home():
    st.session_state["page"] = "home"

def go_split():
    st.session_state["page"] = "split"

def go_merge():
    st.session_state["page"] = "merge"

def go_csv():
    st.session_state["page"] = "csv"

def go_report_merger():
    st.session_state["page"] = "report_merger"    

def go_policy():
    st.session_state["page"] = "policy"

def navigate(page):
    st.session_state["page"] = page


# Keep a single source of truth for navigation so shortcuts, home cards and
# sidebar controls all reflect the active screen immediately on a rerun.
NAV_GROUPS = (
    ("Workspace", (
        ("home", "Overview"),
        ("assistant", "AG · AI Assistant"),
        ("intake", "Universal Passenger Intake"),
    )),
    ("Policy operations", (
        ("csv", "Portal Data Formatter"),
        ("policy", "Policy Downloader"),
        ("report_merger", "Policy Report Merger"),
    )),
    ("Document tools", (
        ("split", "Split PDF"),
        ("merge", "Merge PDF"),
    )),
)
NAV_LABELS = {route: label for _, routes in NAV_GROUPS for route, label in routes}

if st.session_state["page"] not in NAV_LABELS or (CLASSIC_MODE and st.session_state["page"] not in CLASSIC_ROUTES):
    st.session_state["page"] = "home"

if not CLASSIC_MODE:
    with st.sidebar:
        st.markdown("### 🧰 Operations Toolkit")
        st.caption("WORKSPACE")
        for group, routes in NAV_GROUPS:
            if group.strip().lower() != "workspace":
                st.caption(group.upper())
            for route, label in routes:
                st.button(
                    label,
                    key=f"navigation_{route}",
                    type="primary" if st.session_state["page"] == route else "secondary",
                    use_container_width=True,
                    on_click=navigate,
                    args=(route,),
                )
        st.divider()
        st.caption("Use the tool that matches your input and review the generated files before exporting.")
        st.caption("Made by AG with ❤️")

    if st.session_state["page"] != "home":
        st.caption(f"Operations Toolkit  /  {NAV_LABELS[st.session_state['page']]}")

else:
    st.markdown("# 🚀 Operations Toolkit")

# -------------------------
# Helper functions (generic)
# -------------------------
def human_size(nbytes: int) -> str:
    if nbytes == 0:
        return "0 B"
    sizes = ("B", "KB", "MB", "GB", "TB")
    i = int(math.floor(math.log(nbytes, 1024)))
    p = math.pow(1024, i)
    s = round(nbytes / p, 2)
    return f"{s} {sizes[i]}"

def get_unique_name(name: str, existing_names: Dict[str, int]) -> str:
    if name not in existing_names:
        existing_names[name] = 0
        return name
    existing_names[name] += 1
    return f"{name}_{existing_names[name]}"

def safe_pdfplumber_open(uploaded_file) -> io.BytesIO:
    return io.BytesIO(uploaded_file.getvalue())


NEW_PORTAL_FIELD_TO_COLUMN = {
    "start_date": "Start Date(DD/MM/YYYY)*",
    "end_date": "End Date(DD/MM/YYYY)*",
    "passport_number": "Passport Number*",
    "full_name": "Name*",
    "gender": "Gender*",
    "dob": "Date of Birth(DD/MM/YYYY)*",
    "nominee": "Nominee*",
    "nominee_relation": "Relationship*",
    "address_line_1": "Address*",
    "pincode": "Pincode*",
    "city": "City*",
    "district": "District*",
    "state": "State*",
    "country": "Country*",
    "mobile_number": "Mobile Number (Without Code)*",
    "email": "Email Address*",
    "remarks": "Remarks",
    "cr_reference": "CR Reference Number",
    "past_illness": "Past Illness",
    "emergency_contact_name": "Emergency Contact Person",
    "emergency_contact_number": "Emergency Contact Number",
    "emergency_email": "Emergency Email ID",
    "gst_number": "GST Number",
    "gst_state": "GST State",
}

OLD_PORTAL_FIELD_TO_COLUMN = {
    "start_date": "Commence Date",
    "end_date": "End Date",
    "full_name": "Name",
    "passport_number": "Passport Number",
    "dob": "Dob",
    "address_line_1": "Address",
    "address_line_2": "Address 2",
    "pincode": "Pincode",
    "city": "City",
    "district": "District",
    "state": "State",
    "country": "Country",
    "phone_number": "Phone Number",
    "mobile_number": "Mobile Number",
    "nominee": "Nominee",
    "nominee_relation": "Relation",
    "past_illness": "Past Illness",
    "email": "Emailaddess",
    "cr_reference": "CR",
    "gst_number": "Gstno",
}


def clean_download_name(name: str, extension: str) -> str:
    cleaned = re.sub(r'[\\/:"*?<>|]+', "", name or "").strip()
    cleaned = re.sub(r"\s+", "_", cleaned)
    if not cleaned:
        cleaned = "formatted_output"
    return f"{cleaned}.{extension}"


def build_highlighted_excel(
    df: pd.DataFrame,
    error_report: pd.DataFrame,
    portal_key: str
) -> bytes:

    output = io.BytesIO()

    # ----------------------------
    # DOLPHIN PORTAL
    # ----------------------------
    
    if portal_key == "new":
        from modules.universal_intake import DOLPHIN_HEADERS, DOLPHIN_FIELDS, export_dolphin_template
        canonical = df.rename(columns=dict(zip(DOLPHIN_HEADERS, DOLPHIN_FIELDS)))
        return export_dolphin_template(canonical, Path(__file__).resolve().parent / "assets" / "dolphin-template.xlsx")

    # ----------------------------
    # GLOBAL PORTAL
    # ----------------------------
    sheet_name = "Global Upload"

    field_map = OLD_PORTAL_FIELD_TO_COLUMN

    yellow_fill = PatternFill(
        fill_type="solid",
        fgColor="FFF2CC"
    )

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False,
            sheet_name=sheet_name
        )

        worksheet = writer.book[sheet_name]
        from modules.excel_view import reset_sheet_view
        reset_sheet_view(worksheet)



        column_positions = {
            cell.value: cell.column
            for cell in worksheet[1]
            if cell.value
        }

        if (
            error_report is not None
            and not error_report.empty
        ):

            for _, error in error_report.iterrows():

                export_column = field_map.get(
                    str(error.get("field", ""))
                )

                excel_column = column_positions.get(
                    export_column
                )

                if not excel_column:
                    continue

                try:
                    excel_row = (
                        int(error.get("row_index", 0))
                        + 1
                    )
                except (
                    TypeError,
                    ValueError
                ):
                    continue

                if (
                    excel_row > 1
                    and excel_row <= worksheet.max_row
                ):
                    worksheet.cell(
                        row=excel_row,
                        column=excel_column
                    ).fill = yellow_fill

    

    output.seek(0)

    return output.getvalue()
   

# -------------------------
# Policy metadata helpers
# -------------------------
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


# -------------------------
# CSV formatter
# -------------------------

def run_csv_formatter():
    st.header("📄 Format Portal File" if CLASSIC_MODE else "Portal Data Formatter")
    if not CLASSIC_MODE:
        st.caption("Upload an Excel workbook, configure shared values, review the result, and export.")
    st.button("⬅️ Back to Home", on_click=go_home)

    if not CLASSIC_MODE:
        st.subheader("1 · Select your input and portal")
    uploaded_file = st.file_uploader(
        "Upload Excel File",
        type=["xlsx", "xls"]
    )

    current_file_name: Any | None = (
    uploaded_file.name
    if uploaded_file
    else None
    )

    previous_file_name: Any | None = st.session_state.get(
        "csv_formatter_filename"
    )

    if current_file_name != previous_file_name:
        st.session_state.pop(
            "csv_formatter_result",
            None
        )

    st.session_state["csv_formatter_filename"] = (
        current_file_name
    )

    portal_type = st.selectbox(
        "Select Portal Type",
        ["Dolphin portal", "Global portal"]
    )

    st.subheader("Batch Splitter" if CLASSIC_MODE else "2 · Output options")

    split_batches = st.checkbox(
    "Split Into Batches",
    value=False
    )

    batch_size = 150

    if split_batches:
        batch_size = st.number_input(
            "Batch Size",
            min_value=1,
            value=150,
            step=1
        )

    st.subheader("Global Defaults (Optional)" if CLASSIC_MODE else "3 · Common passenger details (optional)")
    st.caption("These shared details are applied by the formatter when the corresponding passenger values are missing.")

    global_start_date = st.date_input("Common start date",value=None,format="DD/MM/YYYY")

    global_end_date = st.date_input("Common end date",value=None,min_value=global_start_date,format="DD/MM/YYYY")

    global_address = st.text_area("Common address")
    global_cr = st.text_input("CR Reference Number")
    include_source_sheet = st.checkbox( 
        "Include Source Sheet Name (Reference Only)", 
        value=False, 
        help=( 
            "Adds SOURCE SHEET NAME column in the " 
            "formatted output for reference. " 
            "This column is not intended for portal upload." 
            ) 
        )

    import hashlib
    settings_signature = (
        hashlib.sha256(uploaded_file.getvalue()).hexdigest() if uploaded_file else None,
        portal_type, split_batches, batch_size, str(global_start_date), str(global_end_date),
        global_address, global_cr, include_source_sheet,
    )
    if st.session_state.get("csv_formatter_signature") != settings_signature:
        st.session_state.pop("csv_formatter_result", None)
        st.session_state["csv_formatter_signature"] = settings_signature
    if uploaded_file:
        if st.button("Process File", type="primary"):

            with st.spinner(
                "Formatting data and validating records..."
                ):

                with tempfile.NamedTemporaryFile(
                    delete=False,
                    suffix=Path(uploaded_file.name).suffix,
                ) as tmp:
                    tmp.write(uploaded_file.getvalue())
                    input_path = tmp.name

                try:
                    pin_master_path = "pin_master.xlsx"

                    portal_key = {
                        "Dolphin portal": "new",
                        "Global portal": "old",
                    }[portal_type]

                    original_file_name = (
                        Path(uploaded_file.name).stem.replace(" ", "_")
                    )

                    final_export, error_report = process_file(
                        input_path,
                        pin_master_path=pin_master_path,
                        portal_type=portal_key,
                        global_start_date=global_start_date.strftime("%d/%m/%Y") if global_start_date else None,
                        global_end_date=global_end_date.strftime("%d/%m/%Y") if global_end_date else None,
                        global_address=global_address or None,
                        global_cr=global_cr or None,
                        include_source_sheet=include_source_sheet,
                    )
                finally:
                    if os.path.exists(input_path):
                        os.remove(input_path)

                batch_files = []
                batch_summary = []

            if split_batches:

                total_rows = len(final_export)

                for idx, start in enumerate(
                    range(0, total_rows, batch_size),
                    start=1
                ):

                    batch_df = final_export.iloc[
                        start:start + batch_size
                    ]

                    batch_df = batch_df.copy()

                    if "SOURCE SHEET NAME" in batch_df.columns:
                        batch_df = batch_df.drop(
                            columns=["SOURCE SHEET NAME"]
                        )

                    batch_name = (
                        f"{original_file_name}"
                        f"_BATCH_{idx}"
                        f"_{len(batch_df)}_PAX.xlsx"
                    )

                    batch_files.append(
                        {       
                            "name": batch_name,
                            "data": batch_df.copy()
                        }
                    )

                    batch_summary.append(
                        {
                            "name": batch_name,
                            "records": len(batch_df)
                        }
                    )

            st.session_state["csv_formatter_result"] = {
                "final_export": final_export,
                "error_report": error_report,
                "portal_key": portal_key,
                "portal_type": portal_type,
                "batch_files": batch_files,
                "batch_summary": batch_summary,
                "split_batches": split_batches,
                "batch_size": batch_size,
                "original_file_name": original_file_name,
            }

    result = st.session_state.get("csv_formatter_result")
    if result:
        final_export = result["final_export"]
        error_report = result["error_report"]
        portal_key = result["portal_key"]

        original_file_name = result.get(
            "original_file_name",
            "OUTPUT"
        )

        batch_files = result.get("batch_files",[])

        batch_summary = result.get( "batch_summary", [])

        split_batches = result.get( "split_batches", False)

        batch_size = result.get( "batch_size", 150)

        st.success("Processing Complete")

        if split_batches:
            st.subheader("Batch Summary")

            st.write(
                f"Total Records: {len(final_export)}"
            )

            st.write(
                f"Batch Size: {batch_size}"
            )

            st.write(
                f"Total Batches: {len(batch_summary)}"
            )

            

            for batch in batch_summary:

                st.write(batch["name"])

        st.subheader("Preview" if CLASSIC_MODE else "4 · Review and export")
        st.caption("Preview of the first five records. Check the separate error report before uploading the portal file.")
        st.dataframe(final_export.head(), use_container_width=True)



        highlighted_xlsx = build_highlighted_excel(final_export, error_report, portal_key)

        if portal_key == "new":
            st.download_button(
                "Download Dolphin Portal XLSX",
                highlighted_xlsx,
                file_name=f"{original_file_name}_FORMATTED.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            
            st.download_button(
                "Download Global Portal CSV",
                final_export.to_csv(index=False),
                file_name=f"{original_file_name}_GLOBAL.csv",
                mime="text/csv",
            )

        st.download_button(
            "Download Error Report",
            error_report.to_csv(index=False),
            file_name=f"{original_file_name}_ERROR_REPORT.csv",
            mime="text/csv",
        )

        if split_batches:
            st.subheader("Batch Downloads")

            for batch in batch_files:

                if portal_key == "new":

                    batch_output = build_highlighted_excel(batch["data"], pd.DataFrame(), "new")

                    st.download_button(
                        label=batch["name"],
                        data=batch_output,
                        file_name=batch["name"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

                else:

                    csv_name = batch["name"].replace(
                        ".xlsx",
                        ".csv"
                    )

                    st.download_button(
                        label=csv_name,
                        data=batch["data"].to_csv(index=False),
                        file_name=csv_name,
                        mime="text/csv"
                    )
    st.markdown("---")
    st.markdown(
        "<div class='footer'>Made by AG with ❤️</div>",
        unsafe_allow_html=True
        )


# -------------------------
# Home workspace
# -------------------------
def tool_card(route, title, description, input_type, output_type):
    with st.container(border=True):
        st.markdown(f"#### {title}")
        st.write(description)
        st.caption(f"Input · {input_type}  |  Output · {output_type}")
        st.button(
            f"Open {title}",
            key=f"home_{route}",
            use_container_width=True,
            on_click=navigate,
            args=(route,),
            type="primary" if route in ("assistant", "intake") else "secondary",
        )


if st.session_state["page"] == "home" and CLASSIC_MODE:
    st.caption("Automation tools for policy operations, downloads and reporting.")
    st.markdown("### ⚙️ Operations Tools")
    columns = st.columns(3)
    classic_operations = (
        ("csv", "📊 Format CSV", "Format Excel data into portal-ready files."),
        ("policy", "⬇️ Download PDFs", "Download issued policy PDFs."),
        ("report_merger", "🔀 Merge Policy Reports", "Merge multiple policy reports into one file."),
    )
    for column, (route, label, caption) in zip(columns, classic_operations):
        with column:
            st.button(label, key=f"classic_home_{route}", use_container_width=True, on_click=navigate, args=(route,))
            st.caption(caption)
    st.markdown("### 📄 Document Tools")
    columns = st.columns(2)
    for column, (route, label, caption) in zip(columns, (
        ("split", "🪓 Split PDF", "Split combined PDFs into individual policy PDFs."),
        ("merge", "📎 Merge PDF", "Merge multiple PDFs into a single file."),
    )):
        with column:
            st.button(label, key=f"classic_home_{route}", use_container_width=True, on_click=navigate, args=(route,))
            st.caption(caption)
    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)

elif st.session_state["page"] == "home":
    st.markdown(
        """
        <section class="tool-hero">
            <div class="eyebrow">Your operations workspace</div>
            <h1>Less manual work. More accurate outputs.</h1>
            <p>Intake passenger details, format insurance data for portals, consolidate reports,
            and generate the documents you need in one place.</p>
        </section>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Start a workflow")
    assistant_col, intake_col = st.columns(2, gap="medium")
    with assistant_col:
        tool_card(
            "assistant", "AG · AI Assistant",
            "Attach files or paste data, ask for a task and download results directly in chat.",
            "Files, pasted data, command", "Processed files in chat",
        )
    with intake_col:
        tool_card(
            "intake", "Universal Passenger Intake",
            "Collect information from different passenger sources, review records and prepare the portal file.",
            "Excel, Word, PDF or text", "Reviewed passenger workbook",
        )

    st.markdown("### Policy operations")
    formatter_col, downloader_col, merger_col = st.columns(3, gap="medium")
    with formatter_col:
        tool_card(
            "csv", "Portal Data Formatter",
            "Format and validate Excel passenger records for Dolphin or Global portal upload.",
            "Excel workbook", "Portal file + QC report",
        )
    with downloader_col:
        tool_card(
            "policy", "Policy Downloader",
            "Download issued policy PDFs individually or group them by hub.",
            "Policy report", "ZIP + failure report",
        )
    with merger_col:
        tool_card(
            "report_merger", "Policy Report Merger",
            "Combine multiple policy reports into a single Excel workbook.",
            "Excel reports", "Combined report",
        )

    st.markdown("### Document tools")
    split_col, merge_col = st.columns(2, gap="medium")
    with split_col:
        tool_card(
            "split", "Split PDF",
            "Split combined policies or invoices and download the individual files.",
            "Merged PDF", "ZIP of PDF files",
        )
    with merge_col:
        tool_card(
            "merge", "Merge PDF",
            "Combine separate PDF files into one document in upload order.",
            "Multiple PDFs", "Merged PDF",
        )

    st.divider()
    st.caption("Made by AG with ❤️")

# The new modules are loaded only when their respective pages are opened.
if st.session_state["page"] == "intake":
    from modules.intake_ui import render_intake
    render_intake()

if st.session_state["page"] == "assistant":
    from modules.assistant_ui import render_assistant
    render_assistant()


# -------------------------
# Split page
# -------------------------
if st.session_state["page"] == "split":
    st.header("Split PDF")
    if not CLASSIC_MODE:
        st.caption("Upload a combined policy or invoice PDF, choose a splitting method and export the result.")
    st.button("⬅️ Back to Home", on_click=go_home)

    split_feature = st.radio(
        "What do you want to split?",
        ["Policies (existing)", "Invoices (Asego Global)"],
        index=0
    )

    # -------------------------
    # POLICY SPLITTER
    # -------------------------
    if split_feature == "Policies (existing)":
        uploaded_file = st.file_uploader("Upload merged policy PDF", type=["pdf"])
        st.write("")

        split_mode = st.radio(
            "Choose split method:",
            ["Fixed number of pages", "Detect by TRAVEL PROTECTION CARD"],
            index=0
        )

        pages_per_policy = None
        if split_mode == "Fixed number of pages":
            pages_per_policy = st.number_input("Enter pages per policy:", min_value=1, value=4)

        debug_policies = st.checkbox(
            "Debug policies: show parsed text and metadata",
            value=False
        )

        run = st.button("▶️ Run Splitter")

        if run:
            if not uploaded_file:
                st.error("Please upload a PDF file first.")
            else:
                start_time = time.time()

                reader = PdfReader(uploaded_file)
                total_pages = len(reader.pages)
                file_size = len(uploaded_file.getvalue())
                st.info(f"File info — Pages: {total_pages} • Size: {human_size(file_size)}")
                st.write("")

                pdf_bytes_for_plumber = safe_pdfplumber_open(uploaded_file)
                policies: List[Tuple[str, io.BytesIO]] = []
                name_counter: Dict[str, int] = {}
                policy_summary_rows: List[Dict[str, object]] = []
                policy_texts: List[str] = []
                policy_meta_list: List[Dict[str, str]] = []

                progress = st.progress(0.0)
                status = st.empty()
                pages_processed = 0

                # Mode 1: Detect by TRAVEL PROTECTION CARD
                if split_mode == "Detect by TRAVEL PROTECTION CARD":
                    current_writer = None
                    current_text_parts: List[str] = []

                    try:
                        with pdfplumber.open(pdf_bytes_for_plumber) as pdf:
                            for i, page in enumerate(pdf.pages):
                                try:
                                    text = page.extract_text() or ""
                                except Exception:
                                    text = ""

                                pages_processed += 1
                                progress.progress(pages_processed / total_pages)
                                status.text(f"Processing page {pages_processed} / {total_pages}")

                                is_new_card = "TRAVEL PROTECTION CARD" in text.upper()

                                if is_new_card:
                                    # finalize previous policy
                                    if current_writer is not None and current_text_parts:
                                        full_text = "\n".join(current_text_parts)
                                        meta = extract_policy_metadata_from_text(full_text)

                                        base_name = build_policy_filename(
                                            meta.get("Name", ""),
                                            meta.get("Assist No", "")
                                        )
                                        unique_name = get_unique_name(base_name, name_counter)

                                        buf = io.BytesIO()
                                        current_writer.write(buf)
                                        buf.seek(0)
                                        policies.append((unique_name, buf))

                                        policy_summary_rows.append({
                                            "#": len(policy_summary_rows) + 1,
                                            "Filename": f"{unique_name}.pdf",
                                            "Name": meta.get("Name", ""),
                                            "Assist No": meta.get("Assist No", ""),
                                            "Start Date": meta.get("Start Date", ""),
                                            "End Date": meta.get("End Date", ""),
                                            "Date of Birth": meta.get("Date of Birth", ""),
                                            "Passport Number": meta.get("Passport Number", ""),
                                        })
                                        policy_texts.append(full_text)
                                        policy_meta_list.append(meta)

                                    # start new policy
                                    current_writer = PdfWriter()
                                    current_writer.add_page(reader.pages[i])
                                    current_text_parts = [text]
                                else:
                                    if current_writer is not None:
                                        current_writer.add_page(reader.pages[i])
                                        current_text_parts.append(text)

                            # finalize last policy
                            if current_writer is not None and current_text_parts:
                                full_text = "\n".join(current_text_parts)
                                meta = extract_policy_metadata_from_text(full_text)

                                base_name = build_policy_filename(
                                    meta.get("Name", ""),
                                    meta.get("Assist No", "")
                                )
                                unique_name = get_unique_name(base_name, name_counter)

                                buf = io.BytesIO()
                                current_writer.write(buf)
                                buf.seek(0)
                                policies.append((unique_name, buf))

                                policy_summary_rows.append({
                                    "#": len(policy_summary_rows) + 1,
                                    "Filename": f"{unique_name}.pdf",
                                    "Name": meta.get("Name", ""),
                                    "Assist No": meta.get("Assist No", ""),
                                    "Start Date": meta.get("Start Date", ""),
                                    "End Date": meta.get("End Date", ""),
                                    "Date of Birth": meta.get("Date of Birth", ""),
                                    "Passport Number": meta.get("Passport Number", ""),
                                })
                                policy_texts.append(full_text)
                                policy_meta_list.append(meta)
                    except Exception as e:
                        st.error("Error while parsing policy PDF.")
                        st.exception(e)

                # Mode 2: Fixed number of pages
                else:
                    num_policies = (total_pages + pages_per_policy - 1) // pages_per_policy
                    try:
                        with pdfplumber.open(pdf_bytes_for_plumber) as pdf:
                            for i in range(num_policies):
                                start_idx = i * pages_per_policy
                                end_idx = min(start_idx + pages_per_policy, total_pages)

                                writer = PdfWriter()
                                texts: List[str] = []
                                for j in range(start_idx, end_idx):
                                    writer.add_page(reader.pages[j])
                                    pages_processed += 1
                                    progress.progress(pages_processed / total_pages)
                                    status.text(f"Gathering pages: {pages_processed} / {total_pages}")
                                    try:
                                        t = pdf.pages[j].extract_text() or ""
                                    except Exception:
                                        t = ""
                                    texts.append(t)

                                full_text = "\n".join(texts)
                                if full_text.strip():
                                    meta = extract_policy_metadata_from_text(full_text)
                                else:
                                    meta = {
                                        "Name": "",
                                        "Assist No": "",
                                        "Start Date": "",
                                        "End Date": "",
                                        "Date of Birth": "",
                                        "Passport Number": "",
                                    }

                                base_name = build_policy_filename(
                                    meta.get("Name", ""),
                                    meta.get("Assist No", "")
                                )
                                unique_name = get_unique_name(base_name, name_counter)

                                buf = io.BytesIO()
                                writer.write(buf)
                                buf.seek(0)
                                policies.append((unique_name, buf))

                                policy_summary_rows.append({
                                    "#": len(policy_summary_rows) + 1,
                                    "Filename": f"{unique_name}.pdf",
                                    "Name": meta.get("Name", ""),
                                    "Assist No": meta.get("Assist No", ""),
                                    "Start Date": meta.get("Start Date", ""),
                                    "End Date": meta.get("End Date", ""),
                                    "Date of Birth": meta.get("Date of Birth", ""),
                                    "Passport Number": meta.get("Passport Number", ""),
                                })
                                policy_texts.append(full_text)
                                policy_meta_list.append(meta)
                    except Exception as e:
                        st.error("Error while processing policy PDF.")
                        st.exception(e)

                progress.progress(1.0)
                status.text("Finalizing...")
                runtime = time.time() - start_time

                if policies:
                    st.success(f"✅ Split complete — {len(policies)} policy files created.")
                    st.write(f"⏱ Runtime: {runtime:.2f} seconds")

                    df = pd.DataFrame(policy_summary_rows) if policy_summary_rows else pd.DataFrame(
                        [(i + 1, name) for i, (name, _) in enumerate(policies)],
                        columns=["#", "Filename"]
                    )
                    st.dataframe(df, use_container_width=True)

                    if debug_policies and policy_texts:
                        st.markdown("#### Debug: raw text and parsed metadata (policies)")
                        for row, text_block, meta in zip(policy_summary_rows, policy_texts, policy_meta_list):
                            with st.expander(f"Policy {row['#']} – {row['Filename']}"):
                                st.write("Parsed metadata:", meta)
                                st.text(text_block[:4000])

                    # ZIP download
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w") as zf:
                        for name, buf in policies:
                            zf.writestr(f"{name}.pdf", buf.getvalue())
                    zip_buffer.seek(0)
                    zip_filename = f"{policies[0][0]}_x_{len(policies)}.zip"
                    st.download_button(
                        "⬇️ Download ZIP",
                        data=zip_buffer,
                        file_name=zip_filename,
                        mime="application/zip"
                    )
                else:
                    st.error("No policies were produced. Check file and split settings.")

        st.markdown("<hr>", unsafe_allow_html=True)
        st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)

    # -------------------------
    # INVOICE SPLITTER (Asego Global)
    # -------------------------
    if split_feature == "Invoices (Asego Global)":
        uploaded_file = st.file_uploader(
            "Upload merged invoices PDF",
            type=["pdf"],
            key="invoice_file"
        )

        trigger_text = st.text_input(
            "Text that marks start of each invoice (client name / header)",
            value="",
            placeholder="e.g. ADIONA TRAVELS PVT LTD or Tax Invoice",
            help="Each time this text appears on a new page, a new invoice is assumed to start.",
            key="invoice_trigger"
        )

        debug_mode = st.checkbox(
            "Debug invoices (show raw text per invoice)",
            value=False,
            key="invoice_debug"
        )

        run_invoice = st.button("▶️ Run Invoice Splitter", key="run_invoice")

        if run_invoice:
            if not uploaded_file:
                st.error("Please upload a PDF file first.")
            elif not trigger_text.strip():
                st.error("Please enter a trigger text to detect invoice starts.")
            else:
                start_time = time.time()

                raw_bytes = uploaded_file.getvalue()
                reader = PdfReader(io.BytesIO(raw_bytes))
                total_pages = len(reader.pages)
                file_size = len(raw_bytes)

                st.info(f"File info — Pages: {total_pages} • Size: {human_size(file_size)}")
                st.write("")

                # Detect invoice start pages
                start_pages_0 = find_invoice_start_pages(raw_bytes, trigger_text)
                if not start_pages_0:
                    st.error("No invoice start pages found using the given trigger text.")
                    st.stop()

                ranges = compute_invoice_ranges(start_pages_0, total_pages)

                invoices: List[Tuple[str, bytes]] = []
                summary_rows: List[Dict[str, object]] = []
                texts_per_invoice: List[str] = []
                name_counter: Dict[str, int] = {}

                progress = st.progress(0.0)
                status = st.empty()
                pages_processed = 0

                try:
                    with pdfplumber.open(io.BytesIO(raw_bytes)) as pdf:
                        for idx, (start_idx, end_idx) in enumerate(ranges, start=1):
                            writer = PdfWriter()
                            for j in range(start_idx, end_idx + 1):
                                writer.add_page(reader.pages[j])
                                pages_processed += 1
                                progress.progress(pages_processed / total_pages)
                                status.text(f"Processing pages: {pages_processed} / {total_pages}")

                            invoice_no, total_members, first_member, full_text = extract_invoice_metadata(
                                pdf, start_idx, end_idx
                            )

                            # STRICT requirement:
                            # filename = first pax full name x total pax
                            if first_member and total_members > 0:
                                base_name = f"{first_member} x {total_members}"
                            elif first_member:
                                base_name = first_member
                            elif invoice_no:
                                base_name = f"Invoice_{invoice_no}"
                            else:
                                base_name = f"Invoice_{idx}"

                            base_name = sanitize_invoice_name(base_name)
                            unique_name = get_unique_name(base_name, name_counter)

                            buf = io.BytesIO()
                            writer.write(buf)
                            data_out = buf.getvalue()
                            invoices.append((unique_name, data_out))
                            texts_per_invoice.append(full_text)

                            summary_rows.append({
                                "#": idx,
                                "Filename": f"{unique_name}.pdf",
                                "Invoice Number": invoice_no,
                                "Members (pax)": total_members if total_members > 0 else "",
                                "Pages": (end_idx - start_idx + 1),
                            })
                except Exception as e:
                    st.error("Error while processing invoice PDF.")
                    st.exception(e)
                    st.stop()

                progress.progress(1.0)
                status.text("Finalizing...")
                runtime = time.time() - start_time

                if invoices:
                    st.success(f"✅ Split complete — {len(invoices)} invoice files created.")
                    st.write(f"⏱ Runtime: {runtime:.2f} seconds")

                    # Summary table
                    df = pd.DataFrame(summary_rows)
                    st.dataframe(df, use_container_width=True)

                    # Debug (optional)
                    if debug_mode:
                        st.markdown("#### Debug: raw text per invoice")
                        for row, text_block in zip(summary_rows, texts_per_invoice):
                            with st.expander(f"Invoice {row['#']} – {row['Filename']}"):
                                st.text(text_block[:4000])

                    # CSV download
                    csv_bytes = df.to_csv(index=False).encode("utf-8")
                    st.download_button(
                        "⬇️ Download CSV summary",
                        data=csv_bytes,
                        file_name="invoice_summary.csv",
                        mime="text/csv",
                        key="invoice_csv"
                    )

                    # ZIP of invoices
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w") as zf:
                        for name, data_out in invoices:
                            zf.writestr(f"{name}.pdf", data_out)
                    zip_buffer.seek(0)
                    st.download_button(
                        "⬇️ Download ZIP of invoices",
                        data=zip_buffer,
                        file_name=f"invoices_x_{len(invoices)}.zip",
                        mime="application/zip",
                        key="invoice_zip"
                    )
                else:
                    st.error("No invoices were produced. Check file and trigger text.")

        st.markdown("<hr>", unsafe_allow_html=True)
        st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)

# -------------------------
# Merge page
# -------------------------
if st.session_state["page"] == "merge":
    st.header("Merge PDF")
    st.caption("Upload PDF files in the order they should appear in the combined document.")
    st.button("⬅️ Back to Home", on_click=go_home)

    uploaded_files = st.file_uploader(
        "Upload PDFs to merge (in desired order)",
        type=["pdf"],
        accept_multiple_files=True
    )
    merge_prefix = st.text_input("Optional output filename (without extension)", value="merged")
    merge_run = st.button("▶️ Merge PDFs")

    if merge_run:
        if not uploaded_files:
            st.error("Please upload one or more PDF files to merge.")
        else:
            start_time = time.time()
            progress = st.progress(0.0)
            status = st.empty()
            writer = PdfWriter()
            total_pages, pages_done, processed = 0, 0, 0

            for f in uploaded_files:
                try:
                    r = PdfReader(f)
                    total_pages += len(r.pages)
                except Exception:
                    pass

            for f in uploaded_files:
                try:
                    r = PdfReader(f)
                except Exception as e:
                    st.warning(f"Could not read {f.name}: {e}")
                    continue
                for p in r.pages:
                    writer.add_page(p)
                    pages_done += 1
                    if total_pages > 0:
                        progress.progress(pages_done / total_pages)
                        status.text(f"Merging pages: {pages_done} / {total_pages}")
                processed += 1

            merged_buf = io.BytesIO()
            writer.write(merged_buf)
            merged_buf.seek(0)
            runtime = time.time() - start_time
            st.success(f"✅ Merged {processed} files into one.")
            st.write(f"Pages: {pages_done} • Runtime: {runtime:.2f} seconds")
            st.download_button(
                "⬇️ Download merged PDF",
                data=merged_buf.getvalue(),
                file_name=f"{merge_prefix}.pdf",
                mime="application/pdf"
            )

    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)

# CSV page

if st.session_state["page"] == "csv":

    run_csv_formatter()

# -------------------------
# Policy Downloader page
# -------------------------
if st.session_state["page"] == "policy":

    st.header("Policy Downloader")
    st.caption("Upload a policy report, review its links, and download the PDF bundle.")

    st.button(
        "⬅️ Back to Home",
        on_click=go_home
    )

    uploaded_file = st.file_uploader(
        "Upload Asego Policy Report",
        type=["xlsx"]
    )

    hub_wise_download = st.checkbox(
        "Create Hub-wise Folders",
        help=(
            "Reads Hub Name column and "
            "creates separate folders."
        )
    )

    

    link_df = None
    upload_digest = None
    if uploaded_file:
        import hashlib
        import shutil
        from modules.policy_downloader import (
            get_download_summary,
            format_policy_premium,
            read_policy_file,
            read_policy_links,
        )

        upload_bytes = uploaded_file.getvalue()
        upload_digest = hashlib.sha256(upload_bytes).hexdigest()
        if st.session_state.get("policy_upload_digest") != upload_digest:
            st.session_state["policy_upload_digest"] = upload_digest
            st.session_state["policy_download_result"] = None

        try:
            df = read_policy_file(uploaded_file)
            link_df = read_policy_links(uploaded_file)
        except Exception as exc:
            st.error(f"Could not read policy workbook: {exc}")
            link_df = None
        else:
            policies, charges, missing_premium = get_download_summary(link_df)
            charges_text = format_policy_premium(charges, missing_premium)
            col1, col2 = st.columns(2)
            with col1:
                st.metric("Policies Issued", policies)
            with col2:
                st.metric("Charges", charges_text)

            st.text_area(
                "Mail Summary",
                f"Policies Issued: {policies}\nCharges: {charges_text}",
                height=100,
            )
            valid_count = int(link_df["is_valid"].sum()) if not link_df.empty else 0
            invalid_count = len(link_df) - valid_count
            metric_cols = st.columns(3)
            metric_cols[0].metric("Records Found", len(link_df))
            metric_cols[1].metric("Valid PDF Links", valid_count)
            metric_cols[2].metric("Invalid Records", invalid_count)
            st.dataframe(df.head())
            if invalid_count:
                st.warning("Some rows are invalid and will be included in the failure report.")
                st.dataframe(link_df.loc[~link_df["is_valid"], [
                    "policy_number", "traveller_name", "validation_error",
                ]])

    if uploaded_file and link_df is not None and st.button(
        "⬇ Download Policy PDFs",
        disabled=link_df.empty,
    ):
        import shutil
        from modules.policy_downloader import download_policy_pdfs

        progress_bar = st.progress(0.0)
        status_box = st.empty()

        def update_progress(current, total, elapsed, eta):
            progress_bar.progress(min(current / total, 1.0) if total else 1.0)
            status_box.info(
                f"Downloading: {current}/{total} • Elapsed: {int(elapsed)} sec • "
                f"Estimated remaining: {int(eta)} sec"
            )

        zip_path = None
        try:
            zip_path, ok, fail, total_time, failures = download_policy_pdfs(
                link_df,
                progress_callback=update_progress,
                hub_wise=hub_wise_download,
            )
            result = {
                "upload_digest": upload_digest,
                "zip_data": zip_path.read_bytes(),
                "zip_name": zip_path.name,
                "downloaded": ok,
                "failed": fail,
                "elapsed": total_time,
                "failures": failures,
            }
            st.session_state["policy_download_result"] = result
        except Exception as exc:
            st.error(f"Policy PDF download did not complete: {exc}")
        finally:
            if zip_path is not None:
                shutil.rmtree(zip_path.parent, ignore_errors=True)

    download_result = st.session_state.get("policy_download_result")
    if download_result:
        # Keep the completed ZIP in session state and render this widget outside
        # the start-download button branch so it survives the widget's rerun.
        st.success(
            f"✅ Completed • Downloaded: {download_result['downloaded']} • "
            f"Failed: {download_result['failed']} • "
            f"Elapsed: {int(download_result['elapsed'])} sec"
        )
        st.download_button(
            label="📦 Download ZIP",
            data=download_result["zip_data"],
            file_name=download_result["zip_name"],
            mime="application/zip",
            key="policy_zip_download",
        )
        failures = download_result.get("failures", [])
        if failures:
            failure_csv = pd.DataFrame(failures).to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="📄 Download failure report",
                data=failure_csv,
                file_name="policy_download_failures.csv",
                mime="text/csv",
                key="policy_failure_report_download",
            )

    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)


# -------------------------
# Policy Details Merger page
# -------------------------
if st.session_state["page"] == "report_merger":

    st.header("Policy Report Merger")
    st.caption("Combine Excel policy reports and review the merged record count before downloading.")

    st.button(
        "⬅️ Back to Home",
        on_click=go_home
    )

       

    uploaded_files = st.file_uploader(
        "Upload Policy Reports",
        type=["xlsx"],
        accept_multiple_files=True,
        key=f"merger_{st.session_state['merger_uploader_key']}"
    )

    if st.button("🔄 Reset Merger"):

        st.session_state["merger_uploader_key"] += 1

        st.rerun()

    if uploaded_files:

        from modules.policy_report_merger import (
            merge_policy_reports,
            export_merged_report
        )

        merged_df, summary = merge_policy_reports(
            uploaded_files
        )

        st.metric(
            "Files Uploaded",
            summary["files_uploaded"]
        )

        col1, col2, col3 = st.columns(3)

        with col1:
            st.metric(
                "Rows Read",
                summary["rows_read"]
            )

        with col2:
            st.metric(
                "Duplicates Removed",
                summary["duplicates_removed"]
            )

        with col3:
            st.metric(
                "Final Records",
                summary["final_records"]
            )

        st.dataframe(
            merged_df.head(20),
            use_container_width=True
        )

        st.download_button(
            "📥 Download Merged Report",
            export_merged_report(
                merged_df
            ),
            file_name="Combined_Policy_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div class='footer'>Made by AG with ❤️</div>", unsafe_allow_html=True)
