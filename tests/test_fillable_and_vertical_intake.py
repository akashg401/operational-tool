"""Regression tests use synthetic data only; no passenger records in Git."""
import io
import tempfile
import unittest
from pathlib import Path
from pypdf import PdfWriter
from pypdf.generic import ArrayObject, DictionaryObject, NameObject, TextStringObject, NumberObject
from openpyxl import Workbook, load_workbook
from modules.universal_intake import collect_intake, export_dolphin_template, DOLPHIN_HEADERS
from modules.pax.lookup import PinLookup
from modules.pax.normalizer import normalize_dataframe
from modules.pax.exporter import export_old_portal, export_new_portal
import pandas as pd


def make_fillable(passport='ZZ123456', nominee='SYNTHETIC NOMINEE, FATHER'):
    writer=PdfWriter()
    page=writer.add_blank_page(width=600,height=800)
    fields={
        'Visiting_Country':'Japan','Departure_Date_From_India':'04.01.2027',
        'Arrival_Date_In_India':'19-01-2027','Nationality':'Indian',
        'Passport_Number':passport,'Name_As_Per_Passport':'SYNTHETIC PERSON',
        'Gender':'Female','Date_of_Birth':'18.06.1994',
        'Nominee_Name_Relationship':nominee,'Address_With_Pin_Code':'Synthetic Address, Bengaluru 560102',
        'Mobile_Number':'9876543210','Email_Address':'synthetic@example.com',
    }
    refs=ArrayObject()
    for index,(name,value) in enumerate(fields.items()):
        annotation=DictionaryObject({
            NameObject('/Type'):NameObject('/Annot'),NameObject('/Subtype'):NameObject('/Widget'),
            NameObject('/FT'):NameObject('/Tx'),NameObject('/T'):TextStringObject(name),
            NameObject('/V'):TextStringObject(value),
            NameObject('/Rect'):ArrayObject([NumberObject(10),NumberObject(700-index*30), NumberObject(200),NumberObject(720-index*30)]),
        })
        refs.append(writer._add_object(annotation))
    page[NameObject('/Annots')]=refs
    writer._root_object[NameObject('/AcroForm')]=DictionaryObject({NameObject('/Fields'):refs})
    out=io.BytesIO();writer.write(out);return out.getvalue()


def table(name,passport):
    pairs=[
        ('Name as per the Passport',name),('Passport No',passport),('Employee ID','FAKE001'),
        ('Date of Birth','18 Jun 1994'),('Emergency Contact Info','9876543211'),
        ('Present Address','Synthetic Road, Bengaluru 560102'),
        ('Name of Nominee','SYNTHETIC NOMINEE'),('Relationship with the Subscriber / Nominee','Spouse'),
        ('Countries to be Visited','Japan'),('Insurance starting from (travel start date)','04 Jan 2027'),
        ('Insurance last date (travel end date)','19 Jan 2027'),('Mobile No & Res No','9876543210'),
        ('Email Id','[Test@Example.com](mailto:Test@Example.com "mailto:Test@Example.com")'),
    ]
    return '| **Sl no.** | **Information required** | **Comments** |\n| :--- | :--- | :--- |\n'+'\n'.join(f'| **{i}** | {k} | {v} |' for i,(k,v) in enumerate(pairs,1))


class FillableIntakeTests(unittest.TestCase):
    def test_form_fields_and_nominee_separators(self):
        pdfs=[('first.pdf',make_fillable()),('second.pdf',make_fillable('ZZ123457','SYNTHETIC NOMINEE (Spouse)'))]
        df,issues=collect_intake(pdfs,pin_master_path=Path('pin_master.xlsx'))
        self.assertEqual(len(df),2,issues.to_dict('records'))
        self.assertEqual(df.start_date.tolist(),['04/01/2027']*2)
        self.assertEqual(df.end_date.tolist(),['19/01/2027']*2)
        self.assertEqual(df.nominee_relation.tolist(),['FATHER','SPOUSE'])
        self.assertEqual(df.nominee.tolist(),['SYNTHETIC NOMINEE']*2)
        self.assertEqual(df.country.tolist(),['INDIA']*2)
        self.assertEqual(df.remarks.tolist(),['Destination: Japan']*2)
        self.assertEqual(len(issues[issues.severity=='error']),0)
    def test_numbered_markdown_duplicate_sections_and_email(self):
        text=table('MR SYNTHETIC ALPHA','A1234567')+'\n\n'+table('MS SYNTHETIC BETA','B1234567')
        df,issues=collect_intake(pasted_text=text,pin_master_path=Path('pin_master.xlsx'))
        self.assertEqual(len(df),2,issues.to_dict('records'))
        self.assertEqual(df.start_date.tolist(),['04/01/2027']*2)
        self.assertEqual(df.end_date.tolist(),['19/01/2027']*2)
        self.assertEqual(df.nominee_relation.tolist(),['SPOUSE']*2)
        self.assertEqual(df.email.tolist(),['test@example.com']*2)
        self.assertEqual(df.mobile_number.tolist(),['9876543210']*2)
        self.assertEqual(df.emergency_contact_number.tolist(),['9876543211']*2)
        self.assertEqual(len(issues[issues.severity=='error']),0)
        result=export_dolphin_template(df,'assets/dolphin-template.xlsx')
        sheet=load_workbook(io.BytesIO(result)).active
        self.assertEqual([cell.value for cell in sheet[1]],DOLPHIN_HEADERS)
        self.assertEqual((sheet.max_row,sheet.max_column),(3,37))
        uploaded,_=collect_intake([('table.md',text.encode())])
        self.assertEqual(len(uploaded),2)
    def test_past_illness_defaults_only_when_missing(self):
        text='Name: MR SYNTHETIC ONE\nPassport No: A1234567\nPax 2\nName: MS SYNTHETIC TWO\nPassport No: B1234567\nPast Illness: YES'
        df,issues=collect_intake(pasted_text=text)
        self.assertEqual(df.past_illness.tolist(),['NO','YES'])
        self.assertTrue(any(issues.field.eq('past_illness')))
        sheet=load_workbook(io.BytesIO(export_dolphin_template(df,'assets/dolphin-template.xlsx'))).active
        self.assertEqual([sheet.cell(r,19).value for r in [2,3]],['NO','YES'])
        source=pd.DataFrame({'past_illness':['','Asthma',None]})
        self.assertEqual(normalize_dataframe(source).past_illness.tolist(),['NO','Asthma','NO'])
        for export in (export_old_portal, export_new_portal):
            self.assertEqual(export(source)['Past Illness'].tolist(),['NO','Asthma','NO'])

    def test_supplemental_pin_master_respects_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'master.xlsx';w=Workbook()
            w.active.append(['pincode','statename','DistrictsName','City','Country'])
            w.active.append(['560102','KARNATAKA','BENGALURU URBAN','CUSTOM CITY','INDIA']);w.save(path)
            lookup=PinLookup(path)
            self.assertEqual(lookup.get_location('560102')['city'],'CUSTOM CITY')
            self.assertEqual(lookup.get_location('134116')['state'],'HARYANA')


if __name__=='__main__':unittest.main()
