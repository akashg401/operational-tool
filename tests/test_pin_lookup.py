import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook,load_workbook
from modules.pax.lookup import PinLookup,compile_master
class TestPinLookup(unittest.TestCase):
    def test_compiled_and_updated_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            file=Path(tmp)/'pin.xlsx'; w=Workbook();s=w.active
            s.append(['pincode','statename','districtsname','city','country']);s.append([123456,'State','District','City','India']);w.save(file)
            self.assertEqual(compile_master(file,file.with_suffix('.json.gz')),1)
            self.assertEqual(PinLookup(file).get_location('123456')['city'],'CITY')
            w=load_workbook(file);w.active['D2']='New City';w.save(file)
            self.assertEqual(PinLookup(file).get_location('123456')['city'],'NEW CITY')
if __name__=='__main__':unittest.main()
