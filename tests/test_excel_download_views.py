"""Check actual XLSX exports; synthetic rows only."""
import io
from pathlib import Path
import unittest
from xml.etree import ElementTree as ET
import zipfile

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.views import Selection

from modules.excel_view import reset_sheet_view
from modules.policy_report_merger import export_merged_report
from modules.universal_intake import DOLPHIN_HEADERS, ISSUE_COLUMNS, export_dolphin_template

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / 'assets' / 'dolphin-template.xlsx'
NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def assert_saved_a1(test, payload, name):
    workbook = load_workbook(io.BytesIO(payload))
    sheet = workbook[name]
    test.assertEqual(workbook.active.title, name)
    test.assertEqual(sheet.sheet_view.topLeftCell, 'A1')
    test.assertEqual(sheet.sheet_view.selection[0].activeCell, 'A1')
    test.assertEqual(str(sheet.sheet_view.selection[0].sqref), 'A1')
    # Ensure the exact persisted XML also agrees, not merely openpyxl defaults.
    with zipfile.ZipFile(io.BytesIO(payload)) as archive:
        root = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
    view = root.find('s:sheetViews/s:sheetView', NS)
    selection = view.find('s:selection', NS)
    test.assertEqual(view.get('topLeftCell'), 'A1')
    test.assertEqual(selection.get('activeCell'), 'A1')
    test.assertEqual(selection.get('sqref'), 'A1')
    return sheet


class ExcelDownloadViewTests(unittest.TestCase):
    def test_dolphin_download_bundled_template(self):
        record = pd.DataFrame([{'passport_number': 'A1234567', 'full_name': 'SYNTHETIC TEST'}])
        sheet = assert_saved_a1(self, export_dolphin_template(record, TEMPLATE), 'Sheet1')
        self.assertEqual([cell.value for cell in sheet[1]], DOLPHIN_HEADERS)
        self.assertEqual(sheet['C2'].value, 'A1234567')
        self.assertEqual(sheet['D2'].value, 'SYNTHETIC TEST')

    def test_dolphin_download_previously_scrolled_template_preserves_format(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Sheet1'
        sheet.append(DOLPHIN_HEADERS)
        sheet['A2'].number_format = 'dd/mm/yyyy'
        sheet.column_dimensions['A'].width = 29
        sheet.sheet_view.topLeftCell = 'AC1'
        sheet.sheet_view.selection = [Selection(activeCell='AL4', sqref='AL4')]
        raw = io.BytesIO()
        workbook.save(raw)
        data = export_dolphin_template(pd.DataFrame([{'start_date': '29/01/2027'}]), raw.getvalue())
        exported = assert_saved_a1(self, data, 'Sheet1')
        self.assertEqual(exported['A2'].number_format, 'dd/mm/yyyy')
        self.assertEqual(exported.column_dimensions['A'].width, 29)

    def test_report_merger_download_preserves_hyperlink(self):
        records = pd.DataFrame([{'Policy Number': 'SYNTH001', 'Policy Path': 'Open',
                                 'Policy Path URL': 'https://example.invalid/synthetic.pdf'}])
        sheet = assert_saved_a1(self, export_merged_report(records), 'Policy Details')
        self.assertEqual(sheet['A2'].value, 'SYNTH001')
        self.assertEqual(sheet['B2'].hyperlink.target, 'https://example.invalid/synthetic.pdf')

    def test_assistant_dolphin_full_and_batched_xlsx(self):
        from modules.assistant_actions import _export_with_batches
        records = pd.DataFrame([{'passport_number': 'A1234567'}, {'passport_number': 'B1234567'}])
        result = _export_with_batches(records, pd.DataFrame(columns=ISSUE_COLUMNS),
                                      {'portal': 'Dolphin portal', 'batch_size': 1})
        outputs = {item['name']: item['data'] for item in result['outputs']}
        assert_saved_a1(self, outputs['Dolphin_Group_Policy.xlsx'], 'Sheet1')
        with zipfile.ZipFile(io.BytesIO(outputs['passenger_batches.zip'])) as archive:
            self.assertEqual(set(archive.namelist()), {'batch_001.xlsx', 'batch_002.xlsx'})
            for name in archive.namelist():
                assert_saved_a1(self, archive.read(name), 'Sheet1')

    def test_sheet_view_keeps_freeze_panes(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.freeze_panes = 'B2'
        sheet.sheet_view.topLeftCell = 'J10'
        reset_sheet_view(sheet)
        buffer = io.BytesIO()
        workbook.save(buffer)
        exported = assert_saved_a1(self, buffer.getvalue(), 'Sheet')
        self.assertEqual(exported.freeze_panes, 'B2')
        self.assertEqual(exported.sheet_view.pane.activePane, 'topLeft')


if __name__ == '__main__':
    unittest.main()
