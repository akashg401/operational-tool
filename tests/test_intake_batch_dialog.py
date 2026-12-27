"""Synthetic end-to-end regression for accumulating passenger batches in AG chat."""
import io
import unittest
from unittest.mock import patch
from openpyxl import load_workbook, Workbook
from docx import Document
from modules.assistant_dialog import new_task, advance
from test_fillable_and_vertical_intake import make_fillable, table


class IntakeBatchDialogTests(unittest.TestCase):
    def setUp(self):
        self.state=new_task()
        self.mock=patch('modules.assistant_dialog._model_route',side_effect=lambda command,deterministic:deterministic)
        self.mock.start()
    def tearDown(self):
        self.mock.stop()
    def say(self,text='',files=()):
        return advance(self.state,text,files)
    def row_count(self,result):
        workbook=next(x for x in result['outputs'] if x['name'].endswith('.xlsx'))
        return load_workbook(io.BytesIO(workbook['data'])).active.max_row-1
    def pdfs(self,first,last):
        return [(f'form_{i}.pdf',make_fillable(f'ZZ1234{i:02}')) for i in range(first,last+1)]

    def test_five_plus_two_and_correction_preserved(self):
        first=self.say('Convert these PDFs to Dolphin portal Excel',self.pdfs(1,5))
        self.assertEqual(self.row_count(first),5)
        self.assertTrue(self.state['completed'])
        edited=self.say('Row 1 Date of Birth: 19/06/1994')
        self.assertEqual(self.row_count(edited),5)
        ask=self.say('add two more in same before downloading')
        self.assertIn('5 passenger record',ask['message'])
        self.assertEqual(self.state['awaiting'],'append_files')
        second=self.say('',self.pdfs(6,7))
        self.assertEqual(self.row_count(second),7)
        self.assertEqual(len(self.state['records']),7)
        self.assertEqual(self.state['records'].iloc[0].dob,'19/06/1994')
        self.assertIn('5 existing + 2 net new',second['message'])
        latest=self.say('download current batch')
        self.assertEqual(self.row_count(latest),7)

    def test_two_separate_pasted_tables(self):
        one=self.say('Convert to Dolphin portal Excel\n'+table('MR SYNTHETIC ONE','A1234567'))
        self.assertEqual(self.row_count(one),1)
        two=self.say(table('MS SYNTHETIC TWO','B1234567'))
        self.assertEqual(self.row_count(two),2)
        self.assertEqual(self.state['records'].passport_number.tolist(),['A1234567','B1234567'])
        self.assertEqual(self.state['options']['portal'],'Dolphin portal')

    @staticmethod
    def source(kind, passport):
        label=f'MR SYNTHETIC {passport}'
        headers=['Name','Passport No','DOB','Start Date','End Date','Present Address']
        row=[label,passport,'18/06/1994','04/01/2027','19/01/2027','Synthetic Road, Bengaluru 560102']
        if kind=='chat':
            return table(label,passport),[]
        if kind=='pdf':
            return '',[(f'{passport}.pdf',make_fillable(passport))]
        if kind=='xlsx':
            book=Workbook();book.active.append(headers);book.active.append(row)
            output=io.BytesIO();book.save(output);return '',[(f'{passport}.xlsx',output.getvalue())]
        if kind=='docx':
            doc=Document();t=doc.add_table(rows=2,cols=len(headers))
            for cells,values in ((t.rows[0].cells,headers),(t.rows[1].cells,row)):
                for cell,value in zip(cells,values):cell.text=value
            out=io.BytesIO();doc.save(out);return '',[(f'{passport}.docx',out.getvalue())]
        if kind=='csv':
            import csv
            out=io.StringIO();writer=csv.writer(out);writer.writerows([headers,row])
            return '',[(f'{passport}.csv',out.getvalue().encode())]
        if kind=='md':
            return '',[(f'{passport}.md',table(label,passport).encode())]
        raise ValueError(kind)

    def test_every_ordered_pair_of_supported_intake_sources(self):
        types=('pdf','chat','xlsx','docx','csv','md')
        for a in types:
            for b in types:
                with self.subTest(first=a,second=b):
                    self.state=new_task()
                    text,files=self.source(a,'A1234567')
                    first=self.say('Convert into Dolphin portal Excel'+('\n'+text if text else ''),files)
                    self.assertEqual(self.row_count(first),1)
                    text,files=self.source(b,'B1234567')
                    # A raw next turn appends without repeating instructions/portal.
                    second=self.say(text,files)
                    self.assertEqual(self.row_count(second),2,second.get('message'))
                    self.assertEqual(self.state['records'].passport_number.tolist(),['A1234567','B1234567'])

    def test_multifile_and_pasted_text_in_same_turn_then_append(self):
        text,_=self.source('chat','A1234567'); files=[]
        for kind,passport in [('pdf','B1234567'),('xlsx','C1234567'),('docx','D1234567'),('csv','E1234567'),('md','F1234567')]:
            _,attached=self.source(kind,passport);files.extend(attached)
        initial=self.say('Convert to Dolphin portal Excel\n'+text,files)
        self.assertEqual(self.row_count(initial),6)
        text,attached=self.source('chat','G1234567')
        later=self.say('Add this passenger to same batch\n'+text,attached)
        self.assertEqual(self.row_count(later),7)
        self.assertEqual(self.state['records'].passport_number.nunique(),7)

    def test_duplicate_and_failed_append_do_not_erase_batch(self):
        self.say('Convert these PDFs to Dolphin portal Excel',self.pdfs(1,2))
        dup=self.say('add this PDF to same batch',self.pdfs(2,2))
        self.assertEqual(self.row_count(dup),2)
        self.assertIn('Exact duplicate',dup['message'])
        bad=self.say('add more',[('bad.pdf',b'invalid')])
        self.assertEqual(len(self.state['records']),2)
        self.assertIn('still available',bad['message'])

    def test_explicit_new_batch_is_separate(self):
        self.say('Convert these PDFs to Dolphin portal Excel',self.pdfs(1,2))
        self.say('new batch')
        self.assertIsNone(self.state['records'])
        new=self.say('Convert these PDFs to Dolphin portal Excel',self.pdfs(3,3))
        self.assertEqual(self.row_count(new),1)


if __name__=='__main__':unittest.main()
