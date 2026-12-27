import unittest
from unittest.mock import patch
from modules.assistant_dialog import new_task,advance


def mock_executor(route,files,pasted,options):
    return {'message':'completed','outputs':[{'name':'result.zip','data':b'x','mime':'application/zip'}],'preview':None,'route':route,'options':dict(options),'filenames':[f[0] for f in files],'pasted':pasted}


class DialogTests(unittest.TestCase):
    def setUp(self):
        self.state=new_task();self.patcher=patch('modules.assistant_dialog._model_route',side_effect=lambda command,deterministic:deterministic);self.patcher.start()
    def tearDown(self):self.patcher.stop()
    def say(self,text='',files=()):return advance(self.state,text,files,executor=mock_executor)
    def test_files_only_then_command(self):
        a=self.say('',[('one.pdf',b'1'),('two.pdf',b'2')]);self.assertIn('What should',a['message'])
        b=self.say('merge pdf files');self.assertEqual(b['route'],'merge');self.assertEqual(b['filenames'],['one.pdf','two.pdf']);self.assertTrue(self.state['completed'])
    def test_intake_asks_portal_and_files(self):
        a=self.say('prepare portal format');self.assertIn('Which output format',a['message'])
        b=self.say('Dolphin');self.assertIn('Attach the files',b['message'])
        c=self.say('',[('one.pdf',b'1')]);self.assertEqual(c['route'],'intake') if 'route' in c else self.assertIn('clearer source',c['message'])
    def test_pasted_data(self):
        a=self.say('Dolphin portal format\nName: MR TEST PERSON\nPassport Number: A1234567\nDOB: 01/02/1990');self.assertIn('Name: MR TEST PERSON',a['pasted']);self.assertEqual(a['options']['portal'],'Dolphin portal')
    def test_pdf_split_question(self):
        a=self.say('split PDF',[('many.pdf',b'x')]);self.assertIn('How should',a['message']);b=self.say('4 pages');self.assertEqual(b['route'],'split');self.assertEqual(b['options']['pages_per_document'],4)
    def test_invoice_question(self):
        a=self.say('split invoices',[('many.pdf',b'x')]);self.assertIn('first page',a['message']);b=self.say('Tax Invoice');self.assertEqual(b['options']['trigger'],'Tax Invoice');self.assertEqual(b['options']['split_mode'],'invoice')
    def test_downloader_question(self):
        a=self.say('download policy PDFs',[('report.xlsx',b'x')]);self.assertIn('hub-wise',a['message']);b=self.say('hub-wise');self.assertEqual(b['route'],'policy');self.assertTrue(b['options']['hub_wise'])
    def test_merge_report_waits_for_second(self):
        a=self.say('merge policy reports',[('one.xlsx',b'1')]);self.assertIn('at least two',a['message']);b=self.say('',[('two.xlsx',b'2')]);self.assertEqual(b['filenames'],['one.xlsx','two.xlsx'])
    def test_global_and_dolphin_raw_data(self):
        a=self.say('format passenger data\nName: GLOBAL COMPANY TEST\nPassport Number: A1234567');self.assertIn('Which output format',a['message'])
    def test_model_suggestion_requires_confirmation(self):
        with patch('modules.assistant_dialog._model_route',return_value='merge'):
            a=self.say('stack these together',[('one.pdf',b'1'),('two.pdf',b'2')])
            self.assertIn('Did you mean',a['message']);self.assertNotIn('route',a)
            b=self.say('yes');self.assertEqual(b['route'],'merge');self.assertEqual(b['filenames'],['one.pdf','two.pdf'])
    def test_unsupported_issuance(self):
        a=self.say('issue policy for customer');self.assertIn('do not issue',a['message'])

if __name__=='__main__':unittest.main()
