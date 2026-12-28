"""Additional independent TD3/MRZ, printed-label and standalone-ID cases.

All document identifiers, names and addresses are fictional. Only two cases
invoke real local OCR; all other cases are deterministic parser/unit tests.
"""
import io
import shutil
import unittest
from datetime import date
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook

from modules.passport_intake import (
    mrz_checksum, normalized_number, parse_passport_text, merge_passport_rows,
)
from modules.universal_intake import collect_intake
from modules.assistant_dialog import advance,new_task
from test_pdf_intake import pdf_bytes,text_at


def td3(number="A1234567", dob="900101", sex="M", nationality="IND", surname="SYNTHETIC", given="ALPHA", expiry="310101"):
    """Build a syntactically valid fictional TD3 pair with independent checks."""
    number=number.ljust(9,"<")
    tail="<"*14
    line1=("P<IND"+surname+"<<"+given).ljust(44,"<")
    line2=number+mrz_checksum(number)+nationality+dob+mrz_checksum(dob)+sex+expiry+mrz_checksum(expiry)+tail+mrz_checksum(tail)
    line2+=mrz_checksum(line2[:10]+line2[13:20]+line2[21:43])
    assert len(line1)==len(line2)==44
    return line1,line2


def textpair(a,b):
    return a+"\n"+b


def pdf(lines):
    return pdf_bytes([[text_at(25,800-i*30,line,10 if len(line)>40 else 12) for i,line in enumerate(lines)]])


def parse(text, image_hint=False):
    recognized, records, notices=parse_passport_text(text,image_hint=image_hint)
    return recognized,records,notices


class MRZMatrix(unittest.TestCase):
    pass


def add_case(name, fn):
    setattr(MRZMatrix,"test_"+name,fn)


# Distinct document formats and countries; preserve leading zeros and avoid
# copying issuing country/nationality into residential country.
for idx,(number,nationality,sex) in enumerate([
    ("A1234567","IND","M"),("B0000123","IND","F"),
    ("AB1234567","GBR","M"),("123456789","USA","F"),
    ("Z0123456","AUS","M"),("C9876543","CAN","X"),
    ("000001234","FRA","F"),("XY9876543","DEU","M"),
]):
    def test(self,number=number,nationality=nationality,sex=sex):
        a,b=td3(number=number,nationality=nationality,sex=sex)
        r,rows,notices=parse(textpair(a,b))
        self.assertTrue(r)
        self.assertEqual(rows[0]["passport_number"],number)
        self.assertEqual(rows[0]["gender"],{"M":"MALE","F":"FEMALE","X":"X"}[sex])
        self.assertNotIn("country",rows[0])
        self.assertNotIn("start_date",rows[0])
        self.assertNotIn("end_date",rows[0])
    add_case(f"valid_document_{idx}",test)


# Alter each check digit independently on two distinct documents, not the
# payload field; the affected field is withheld when uncorroborated.
for number in ("D4567890","EF0123456"):
    for pos,field in [(9,"passport_number"),(19,"dob"),(27,"expiry"),(42,"personal"),(43,"composite")]:
        def test(self,number=number,pos=pos,field=field):
            a,b=td3(number=number)
            b=b[:pos]+str((int(b[pos])+1)%10)+b[pos+1:]
            r,rows,notices=parse(textpair(a,b))
            self.assertTrue(r)
            self.assertTrue(rows)
            self.assertTrue(any("checksum validation was incomplete" in reason for _,_,reason in notices))
            if field=="passport_number":self.assertNotIn("passport_number",rows[0])
            else:self.assertEqual(rows[0]["passport_number"],number)
            if field=="dob":self.assertNotIn("dob",rows[0])
            else:self.assertEqual(rows[0]["dob"],"01/01/1990")
            self.assertNotIn("start_date",rows[0])
            self.assertNotIn("end_date",rows[0])
        add_case(f"invalid_check_{number}_{field}",test)


# Century/date interpretation. Printed full-year DOB may corroborate a valid
# MRZ YYMMDD; a conflict is never silently overwritten.
for i,(mrz_dob,printed,expected) in enumerate([
    ("900101",None,"01/01/1990"),
    ("850630",None,"30/06/1985"),
    ("990228",None,"28/02/1999"),
    ("000101",None,None), # 1900 and 2000 can both be ambiguous depending year
    ("040229","29/02/2004","29/02/2004"),
    ("100101","01/01/2010","01/01/2010"),
    ("900101","01/01/1991",None),
    ("910231",None,None), # invalid actual calendar date, checksum still valid
]):
    def test(self,dob=mrz_dob,printed=printed,expected=expected):
        a,b=td3(dob=dob)
        if printed:a="Date of Birth: "+printed+"\n"+a
        _,rows,notices=parse(textpair(a,b))
        self.assertTrue(rows)
        if dob=="000101" and printed is None:
            # 1900 is outside the conservative 120-year plausibility bound now;
            # still require a warning if selecting the unique plausible century.
            self.assertTrue(any(field=="dob" for _,field,_ in notices))
        else:self.assertEqual(rows[0].get("dob"),expected)
    add_case(f"birthdate_{i}",test)


# Actual label variants including whitespace and separators; values are source
# evidence, not fuzzy guesses. All name and address fields remain as printed.
for i,(label,value,expected) in enumerate([
    ("Passport Number","A1234567","A1234567"),
    ("Passport No.","B1234567","B1234567"),
    ("Current Passport No","c 1234567","C1234567"),
    ("Document Number","XY9876543","XY9876543"),
    ("Document No","123456789","123456789"),
    ("Passport No","A 0 0 0 0 0 0 1","A0000001"),
]):
    def test(self,label=label,value=value,expected=expected):
        text=f"REPUBLIC OF INDIA\n{label}: {value}\nSurname: SYNTHETIC\nGiven Names: BETA\nDate of Birth: 03/04/1988\nSex: F"
        known,rows,_=parse(text,image_hint=True)
        self.assertTrue(known)
        self.assertEqual(rows[0]["passport_number"],expected)
        self.assertEqual(rows[0]["full_name"],"BETA SYNTHETIC")
    add_case(f"printed_number_label_{i}",test)


for i,(printed,expected) in enumerate([
    ("31/02/1990",None),("31/12/2099",None),("17/04",None),
    ("29/02/2000","29/02/2000"),("29-02-2000","29/02/2000"),
    ("29.02.2000","29/02/2000"),("29 FEB 2000","29/02/2000"),
]):
    def test(self,printed=printed,expected=expected):
        _,rows,notices=parse(f"PASSPORT\nPassport No: K1234567\nSurname: SYNTHETIC\nGiven Name: GAMMA\nDate of Birth: {printed}\nDate of Issue: 01/01/2020",True)
        self.assertTrue(rows)
        self.assertEqual(rows[0].get("dob"),expected)
        if expected is None:
            self.assertTrue(any(f=="dob" for _,f,_ in notices))
    add_case(f"printed_birthdate_format_{i}",test)


# Partial MRZ reading: only independently validated 28-character core;
# malformed OCR filler or missing unverified names cannot fabricate fields.
for i,(first_cut,second_cut,mutate) in enumerate([
    (39,43,False),(35,28,False),(42,39,False),
    (35,40,True),(40,25,False),
]):
    def test(self,first_cut=first_cut,second_cut=second_cut,mutate=mutate):
        a,b=td3()
        if mutate:b=b[:9]+str((int(b[9])+1)%10)+b[10:]
        _,rows,notices=parse(textpair(a[:first_cut],b[:second_cut]))
        if mutate or second_cut<28:
            self.assertFalse(rows)
        else:
            self.assertEqual(rows[0]["passport_number"],"A1234567")
            self.assertEqual(rows[0]["dob"],"01/01/1990")
            self.assertNotIn("full_name",rows[0])
    add_case(f"incomplete_mrz_{i}",test)


for i,(text,expected) in enumerate([
    ("PASSPORT ADDRESS PAGE\nA1234567\nAddress: 5 SYNTHETIC ROAD","A1234567"),
    ("PASSPORT BACK PAGE\nA1234567\nAddress: 5 SYNTHETIC ROAD\nOld Passport No: B1234567","A1234567"),
    ("Name of Father\nSYNTHETIC PARENT\nA1234567\nAddress: 5 SYNTHETIC ROAD\nOld Passport No\nB1234567","A1234567"),
    ("Name of Mother\nSYNTHETIC PARENT\nAddress: 5 SYNTHETIC ROAD\nOld Passport No\nB1234567\nFile No\nF1234567",None),
    ("PASSPORT ADDRESS PAGE\nA1234567\nB1234567\nAddress: 5 SYNTHETIC ROAD",None),
    ("Address: 5 SYNTHETIC ROAD\nA1234567",None),
    ("PASSPORT ADDRESS PAGE\nA1234567\nAddress: 5 SYNTHETIC ROAD\nOld Passport No: A1234567",None),
    ("PASSPORT ADDRESS PAGE\nPassport No: D1234567\nA1234567\nAddress: 5 SYNTHETIC ROAD","D1234567"),
    ("PASSPORT ADDRESS PAGE\nE1234567\nAddress: 5 SYNTHETIC ROAD\nFile No: E1234567",None),
    ("PASSPORT ADDRESS PAGE\nA1234567\nAddress: 5 SYNTHETIC ROAD\nTravel Start Date: 10/01/2027",None),
]):
    def test(self,text=text,expected=expected):
        known,rows,notices=parse(text,True)
        actual=next((r.get("passport_number") for r in rows if r.get("passport_number")),None)
        self.assertEqual(actual,expected)
        if expected and "Passport No:" not in text:
            self.assertTrue(any("Standalone number" in reason for _,_,reason in notices))
    add_case(f"standalone_number_{i}",test)


class PassportIntegration(unittest.TestCase):
    def test_real_mrz_text_pdf_and_standalone_back_pdf(self):
        a,b=td3(number="A1234567")
        front=pdf(["REPUBLIC OF INDIA",a,b])
        back=pdf(["PASSPORT ADDRESS PAGE","A1234567","Address: 7 SYNTHETIC ROAD","Old Passport No: Z7654321"])
        rows,issues=collect_intake([("Back.pdf",back),("Front.pdf",front)])
        self.assertEqual(len(rows),1)
        self.assertEqual(rows.iloc[0].passport_number,"A1234567")
        self.assertIn("7 SYNTHETIC ROAD",rows.iloc[0].address_line_1)
        self.assertEqual(rows.iloc[0].start_date,"")

    def test_back_then_front_across_ag_and_common_travel(self):
        a,b=td3(number="A1234567")
        front=pdf(["REPUBLIC OF INDIA",a,b])
        back=pdf(["PASSPORT ADDRESS PAGE","A1234567","Address: 7 SYNTHETIC ROAD"])
        state=new_task()
        first=advance(state,"extract passport copies to Dolphin portal format",[("Back.pdf",back)])
        self.assertEqual(len(state["records"]),1)
        second=advance(state,"add more passport copies",[("Front.pdf",front)])
        self.assertEqual(len(state["records"]),1)
        third=advance(state,"Common start date: 10/01/2027\nCommon end date: 24/01/2027")
        self.assertIn("Common details applied",third["message"])
        row=state["records"].iloc[0];self.assertEqual(row["start_date"],"10/01/2027")
        self.assertEqual(row["end_date"],"24/01/2027")
        self.assertEqual(row["full_name"],"ALPHA SYNTHETIC")
        workbook=load_workbook(io.BytesIO(third["outputs"][0]["data"]))
        self.assertEqual(workbook["Sheet1"].max_column,37)

    @unittest.skipUnless(shutil.which("tesseract"), "Local Tesseract OCR unavailable")
    def test_actual_mrz_only_image_checksum_fields(self):
        a,b=td3(number="A1234567",given="TEST")
        image=Image.new("RGB",(1900,1200),"white")
        draw=ImageDraw.Draw(image)
        font=ImageFont.truetype("DejaVuSansMono.ttf",60)
        draw.text((70,880),a,font=font,fill="black")
        draw.text((70,980),b,font=font,fill="black")
        raw=io.BytesIO();image.save(raw,format="PNG")
        rows,issues=collect_intake([("MRZ synthetic.png",raw.getvalue())])
        self.assertEqual(len(rows),1,issues.to_dict("records"))
        self.assertEqual(rows.iloc[0].passport_number,"A1234567")
        self.assertEqual(rows.iloc[0].dob,"01/01/1990")
        self.assertEqual(rows.iloc[0].start_date,"")
        self.assertTrue(issues.issue.str.contains("verify|confirm",case=False).any())

    @unittest.skipUnless(shutil.which("tesseract"), "Local Tesseract OCR unavailable")
    def test_actual_mrz_only_scanned_pdf_checksum_fields(self):
        a,b=td3(number="A1234567",given="TEST")
        image=Image.new("RGB",(1900,1200),"white")
        draw=ImageDraw.Draw(image)
        font=ImageFont.truetype("DejaVuSansMono.ttf",60)
        draw.text((70,880),a,font=font,fill="black")
        draw.text((70,980),b,font=font,fill="black")
        raw=io.BytesIO();image.save(raw,format="PDF",resolution=200)
        rows,issues=collect_intake([("MRZ synthetic.pdf",raw.getvalue())])
        self.assertEqual(len(rows),1,issues.to_dict("records"))
        self.assertEqual(rows.iloc[0].passport_number,"A1234567")
        self.assertEqual(rows.iloc[0].dob,"01/01/1990")


if __name__=="__main__":unittest.main()
