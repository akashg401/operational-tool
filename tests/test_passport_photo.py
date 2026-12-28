"""Synthetic regressions for full-open, tall passport photos."""
import io
import shutil
import time
import unittest
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from modules.assistant_dialog import advance,new_task
from modules.passport_photo import _core,_name_candidates,recover_open_photo
from modules.passport_intake import parse_passport_text
from test_passport_mrz import td3


class PhotoRecognitionTests(unittest.TestCase):
    def test_mrz_core_ignores_only_stray_edge_symbols(self):
        _,b=td3(number="AB012345",dob="120203")
        self.assertEqual(_core("Z"+b)[:3],("AB012345","120203","M"))
        bad=b[:9]+str((int(b[9])+1)%10)+b[10:]
        self.assertIsNone(_core(bad))

    def test_noisy_nationality_does_not_change_verified_identity(self):
        _,b=td3()
        self.assertEqual(_core(b[:10]+"1ND"+b[13:])[:3],("A1234567","900101","M"))

    def test_partial_name_requires_printed_corroboration(self):
        self.assertEqual(_name_candidates(["PCINDTESTER<<ALPHA<AAAAAA"],""),"")
        self.assertEqual(_name_candidates(["PCINDTESTER<<ALPHA<AAAAAA"],"ALPHA TESTER"),"ALPHA TESTER")

    def test_unreadable_name_does_not_guess(self):
        self.assertEqual(_name_candidates(["P<INDTESTER<<ALPHXAAAA"],"ALPHA TESTER"),"")

    @unittest.skipUnless(shutil.which("tesseract"),"Local Tesseract unavailable")
    def test_tall_open_book_photo_and_ag_export(self):
        mono="/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"
        if not Path(mono).exists():self.skipTest("Synthetic test font unavailable")
        img=Image.new("RGB",(900,1600),"#eee9da");draw=ImageDraw.Draw(img)
        large=ImageFont.truetype(mono,26)
        small=ImageFont.truetype(mono,20)
        draw.rectangle((55,90,850,760),fill="#ddd5cc",outline="#888888")
        draw.text((90,160),"VISA / STAMP",font=large,fill="black")
        draw.text((110,270),"VISA DATE 20/07/2026",font=small,fill="black")
        draw.rectangle((55,760,850,1350),fill="#e8eddf",outline="#888888")
        draw.text((260,795),"REPUBLIC OF INDIA",font=small,fill="black")
        draw.text((430,825),"Passport No: AB012345",font=small,fill="black")
        draw.text((300,875),"Surname: TESTER",font=small,fill="black")
        draw.text((300,935),"Given Names: ALPHA",font=small,fill="black")
        draw.text((300,995),"Date of Birth: 03/02/2012",font=small,fill="black")
        draw.text((300,1050),"Sex: M",font=small,fill="black")
        a,b=td3(number="AB012345",dob="120203",surname="TESTER",given="ALPHA")
        draw.text((100,1190),a,font=large,fill="black")
        draw.text((100,1230),b,font=large,fill="black")
        buf=io.BytesIO();img.save(buf,format="JPEG",quality=72)
        recovered=recover_open_photo(img,time.monotonic()+24)
        known,rows,_=parse_passport_text(recovered,image_hint=True)
        self.assertTrue(known)
        self.assertEqual(rows[0]["passport_number"],"AB012345")
        self.assertEqual(rows[0]["dob"],"03/02/2012")
        self.assertEqual(rows[0]["full_name"],"ALPHA TESTER")
        result=advance(new_task(),"Extract passport copies to Dolphin portal Excel",[("synthetic-open-book.jpg",buf.getvalue())])
        self.assertEqual(len(result["records"]),1)
        self.assertEqual(result["records"].iloc[0]["passport_number"],"AB012345")
        self.assertEqual(result["records"].iloc[0]["full_name"],"ALPHA TESTER")
        self.assertEqual(result["records"].iloc[0]["dob"],"03/02/2012")


if __name__=="__main__":unittest.main()
