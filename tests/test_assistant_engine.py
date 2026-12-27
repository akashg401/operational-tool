import unittest
from modules.assistant_engine import classify,suggested_portal
class TestAssistant(unittest.TestCase):
    def test_routes(self):
        for text,expected in [('format passengers for dolphin','intake'),('convert different PDFs to upload ready Excel','intake'),('convert PDF to Excel','intake'),('merge policy reports','report_merger'),('download policy pdfs','policy'),('split invoices','split'),('merge pdf files','merge')]:
            with self.subTest(text=text): self.assertEqual(classify(text)[0].key,expected)
    def test_abstains(self):
        for text in ['', 'hello', 'issue policy for customer', 'send policy']:
            self.assertIsNone(classify(text)[0])
    def test_portal(self):
        self.assertEqual(suggested_portal('global portal'), 'Global portal')
        self.assertEqual(suggested_portal('dolphin portal'), 'Dolphin portal')
if __name__=='__main__':unittest.main()
