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

Use **Switch to Classic** at the top of any page for the familiar five-tool layout. Select **Switch to V2** to return to the full dashboard. This is a personal browser-session preference, not a server rollback. The five shared tools keep the corrected formatting, validation, and export behavior in both layouts; finish or download work in a V2-only tool before switching. A bookmark ending in `?view=classic` opens the classic home for training.

## Features

- **Universal Passenger Intake:** multiple XLSX/XLS documents and sheets, DOCX tables/paragraphs, PDF tables and labeled text, scanned PDF OCR, pasted labeled email/Markdown/TSV/CSV data. Unknown formats are flagged, not silently treated as valid passengers. Source filenames/sheets/pages/rows are shown. Exact duplicate passengers for the same confirmed trip are merged; conflicting records stay in review. Common defaults are optional, not prefilled with today's date. A compiled snapshot of the public static PIN master accelerates lookup; changes to the XLSX are detected by its SHA-256, and the updated workbook takes precedence. Only reference data is cached. Known legacy defaults are flagged. Review and edit the data grid, review validation errors, remove a conflicting row only after verifying its source, and download a draft or formatted portal file.
- **Dolphin template:** approved 37-column Sheet1, exact headings/order/style. Template asset uses the latest blank workbook and contains no passenger values. The output includes shared strings to address the documented portal compatibility concern. Actual issuance through Dolphin has not been tested. Global CSV retains legacy schema. Both the new intake and old Dolphin formatter now use the approved template.
- **UI:** neutral gray background, white cards, charcoal text and teal actions; navigation sidebar, wider workspace, guided input → configure → review → export.
- **Operations Assistant:** free intent-based routing for five supported operations; execute universal intake, PDF merging, and report merging within the assistant. It opens the existing dedicated screens for PDF splitting and downloading because these require method and link settings. Review every generated file before use. No policy is issued, payment made or email sent. Ambiguous or unsupported requests require an explicit selection.

## Optional true local AI (no paid API)

The hosted baseline is a rule-based workflow router, **not a full conversational LLM**. If running this toolkit on a computer where you have installed Ollama, you can enable a small local open-weight instruction model to classify unclear workflow requests. It is optional and does not alter existing deterministic processing or validation. The cloud free tier should leave this disabled; it cannot reach your laptop's loopback interface. Only the instruction text (not attachment bytes) is sent to the local model. Use the approved local environment for any business data.

Install Ollama from https://ollama.com/ if appropriate, then in PowerShell:

```powershell
ollama pull qwen2.5:1.5b
$env:TOOLKIT_LOCAL_AI = '1'
python -m streamlit run app.py
```

Ollama must be running on `127.0.0.1:11434`. The selected local model is approximately 1 GB to download, and inference uses your existing computer resources; no external paid API account is required. If absent or unavailable, the app falls back to asking the user to choose a workflow. The local model response is restricted to a supported route and cannot execute code or directly issue insurance. Actual model inference is not verified on this development environment; the core route classifier is tested.

Sources: https://docs.ollama.com/capabilities/structured-outputs and https://ollama.com/library/qwen2.5:1.5b

## Known limitations

- PDF intake supports recognizable tables and explicit field/value labels. Each PDF can process up to 60 pages (8 scanned pages for OCR); split longer documents and review any time-limit notices. Scans use free local Tesseract English OCR; install Tesseract locally and ensure the executable is on PATH. Streamlit Community Cloud uses packages.txt. Unrecognized PDF layouts, unreadable scans, and ambiguous fields are reported for review; OCR is not guaranteed accurate and never bypasses validation. No paid OCR service or external AI API is used.
- PIN lookup is based on the currently bundled master. Verify district/city discrepancies and expand the master using approved non-sensitive test data.
- Security hardening is not part of this release. Do not expose real insurance records through public hosting without approval. This tool is a data preparation workflow, not an issuance/medical/underwriting decision engine.

Rebuild the optional compiled PIN snapshot after an approved master update: `python -m modules.pax.lookup pin_master.xlsx`.
