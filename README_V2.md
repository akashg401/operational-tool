# Operations Toolkit v2 — proposed upgrade

This update is based on the public `akashg401/operational-tool` main commit `eba7a6c`. Existing policy downloads, report merging, policy/invoice PDF splitting, PDF merging and the original formatter remain available. The new home screen, navigation, universal intake and assistant use Streamlit and free/open-source dependencies; there are no mandatory paid API keys, subscriptions, databases, or hosting changes.

## Apply the update (Windows PowerShell)

Back up your local working tree (including uncommitted changes), then run in your existing repository. Do not discard your local work. If the source branch has changed since the reviewed commit, inspect conflicts rather than forcing the patch.

```powershell
git status
git apply --check C:\path\to\operations-toolkit-v2.patch
git apply C:\path\to\operations-toolkit-v2.patch
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python -m streamlit run app.py
```

Test locally with *synthetic* data. Once satisfied, inspect the diff and publish using your normal Git/Streamlit process. Use the main branch for production and a review branch for proposed changes. The development copy passed synthetic 150- and 700-row intake and export checks. A second `updated-files.zip` is included for manual overlay if Git patch application is not suitable; copy only its changed files, keep the directory structure and inspect changes before committing.

## Classic / V2 interface switch

New V2 sessions open directly in **AG**, the chat assistant. Use **Switch to Classic** at the top of any page for the familiar five-tool layout. Select **Switch to V2** to return to the full dashboard. This is a personal browser-session preference, not a server rollback. The five shared tools keep the corrected formatting, validation, and export behavior in both layouts; finish or download work in a V2-only tool before switching. A bookmark ending in `?view=classic` opens the classic home for training.

## Features

- **Universal Passenger Intake:** multiple XLSX/XLS documents and sheets, DOCX tables/paragraphs, PDF tables, fillable AcroForm values and labeled text, scanned PDF OCR, pasted labeled email/Markdown/TSV/CSV data. Unknown formats are flagged, not silently treated as valid passengers. Source filenames/sheets/pages/rows are shown. Exact duplicate passengers for the same confirmed trip are merged; conflicting records stay in review. Common defaults are optional, not prefilled with today's date. Blank Past Illness defaults to NO; any stated value is retained and defaulted medical declarations should be reviewed before issuance. A compiled snapshot of the public static PIN master accelerates lookup; changes to the XLSX are detected by its SHA-256, and the updated workbook takes precedence. Only reference data is cached. Known legacy defaults are flagged. Review and edit the data grid, review validation errors, remove a conflicting row only after verifying its source, and download a draft or formatted portal file.
- **Passport copy intake in AG:** Attach multiple searchable/scanned PDF passport copies or JPEG/JPG/PNG/WebP/TIFF/BMP images together with other passenger inputs. Ask AG to extract passport copies to Dolphin or Global portal format. It reads clearly printed fields and ICAO TD3 MRZ data locally; MRZ check digits are checked where readable. If details and address pages arrive in different files or separate turns of the same AG batch, exact normalized current passport numbers are used to associate them, never filename order or similar names. On an unmistakable Indian passport address page, a unique standalone passport-shaped number may be accepted for review, excluding old passport/file numbers. Ambiguous or conflicting pages remain separate or are withheld with a warning. Country refers to residence, not issuing country/nationality; passport issue and expiry dates are never travel dates. Missing trip dates remain blank until you supply the actual dates (e.g. `Common start date: DD/MM/YYYY` and `Common end date: DD/MM/YYYY` on separate lines). Explicit common details fill missing values only. Review every extracted identity and address before downloading; an incomplete file is a draft. The passport pipeline uses local English Tesseract OCR in memory, with no paid API or persistent passport store. AG retains the current batch and generated outputs in the current Streamlit session; clear the chat when finished.
- **Dolphin template:** approved 37-column Sheet1, exact headings/order/style. Template asset uses the latest blank workbook and contains no passenger values. The output includes shared strings to address the documented portal compatibility concern. Actual issuance through Dolphin has not been tested. Global CSV retains legacy schema. Both the new intake and old Dolphin formatter now use the approved template.
- **UI:** neutral gray background and matching 10% narrower desktop sidebar, white cards, charcoal text and teal actions; navigation sidebar, wider workspace, guided input → configure → review → export.
- **AG AI Assistant:** Chat with multiple files and pasted data in a single composer. All five supported operations execute within chat, with clickable clarification choices for missing portal, split method, invoice trigger or folder structure; downloadable results and validation reports stay in chat. Errors and warnings are shown with their field and source details before downloads, with informational defaults separated. Exported Excel workbooks open at A1. Compatible multi-step requests such as merging policy reports and downloading the linked policy PDFs run in sequence in chat; AG asks whether the requested download is the merged workbook or PDFs when the wording is ambiguous. An intake batch remains active after the first workbook is prepared: attach more files or paste more passenger details to append them, preserving earlier corrections and consolidating exact duplicates. Choose New batch to start a separate workbook. Review every generated file before use. No policy is issued, payment made or email sent. Ambiguous or unsupported requests require an explicit selection.

## Open-source AI (no paid API)

The assistant uses Apache-2.0 licensed HuggingFaceTB/SmolLM2-135M-Instruct with quantized ONNX weights for local CPU inference. The public model weights are downloaded once when needed; no paid inference API or account is required, and passenger files are not transmitted to a model provider. The small model interprets the instruction, not passenger fields; deterministic Python handles the actual data processing. Suggested routes from unclear commands require confirmation. If the model cannot load, explicit supported commands continue working through the deterministic classifier.

Source: https://huggingface.co/HuggingFaceTB/SmolLM2-135M-Instruct

## Known limitations

- PDF intake supports recognizable tables, stored AcroForm widget values and explicit field/value labels. Numbered vertical email/Markdown tables and mailto links are read as passenger fields. The supplemental public PIN reference fills only missing master entries. Each PDF can process up to 60 pages (8 scanned pages for OCR); split longer documents and review any time-limit notices. Scans use free local Tesseract English OCR; install Tesseract locally and ensure the executable is on PATH. Streamlit Community Cloud uses packages.txt. Unrecognized PDF layouts, unreadable scans, and ambiguous fields are reported for review; OCR is not guaranteed accurate and never bypasses validation. No paid OCR service or external AI API is used.
- Passport OCR is English-only, with a bounded page/time budget. Clean, upright images work best; handwriting, glare, blur, non-TD3 MRZ layouts, partial pages and multiple identifiers may require manual input. Verified MRZ number and DOB check digits do not verify the unchecksummed MRZ name, gender, or address, nor prove document authenticity. A two-digit birth year is inferred only where one plausible century exists and always flagged for confirmation; an ambiguous century stays blank. Do not rely on the tool for identity verification. Use only with approved handling of real customer data.
- PIN lookup is based on the currently bundled master. Verify district/city discrepancies and expand the master using approved non-sensitive test data.
- Security hardening is not part of this release. Do not expose real insurance records through public hosting without approval. This tool is a data preparation workflow, not an issuance/medical/underwriting decision engine.

Rebuild the optional compiled PIN snapshot after an approved master update: `python -m modules.pax.lookup pin_master.xlsx`.
