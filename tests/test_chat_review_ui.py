"""Smoke tests for visible AG notices and the chained-download choice."""
import unittest
from pathlib import Path
from unittest.mock import patch
import pandas as pd
from streamlit.testing.v1 import AppTest
from modules.assistant_dialog import new_task, advance
from test_assistant_actions import policy_report

APP=str(Path(__file__).resolve().parents[1]/'app.py')


class ChatReviewUITests(unittest.TestCase):
    def test_validation_warnings_are_visible_without_export(self):
        at=AppTest.from_file(APP,default_timeout=90).run()
        self.assertFalse(at.exception)
        sample=pd.DataFrame([
            {'severity':'warning','field':'email','row_index':1,'source_file':'synthetic.txt','source_sheet_name':'Text','source_row':'1','issue':'Synthetic warning one'},
            {'severity':'warning','field':'mobile_number','row_index':2,'source_file':'synthetic.txt','source_sheet_name':'Text','source_row':'2','issue':'Synthetic warning two'},
        ])
        at.session_state['operations_chat_history']=[{'role':'assistant','message':'There are 0 error(s) and 2 warning(s); review them before upload.','issues':sample,'outputs':[],'preview':None}]
        at.run()
        self.assertFalse(at.exception)
        visible=' '.join(str(x.value) for x in [*at.markdown,*at.warning,*at.dataframe,*at.caption,*at.info])
        self.assertIn('Synthetic warning one',visible)
        self.assertIn('Synthetic warning two',visible)

    def test_ambiguous_chain_one_click_download_excel(self):
        state=new_task()
        with patch('modules.assistant_dialog._model_route',side_effect=lambda cmd,det:det):
            result=advance(state,'merge the excels and then download them',[('one.xlsx',policy_report('T12345')),('two.xlsx',policy_report('T67890'))])
        self.assertEqual(state['awaiting'],'chain_download')
        at=AppTest.from_file(APP,default_timeout=90).run()
        at.session_state['operations_chat_task']=state
        at.session_state['operations_chat_history']=[{'role':'user','text':'merge the excels and then download them','attachments':['one.xlsx','two.xlsx']},{'role':'assistant',**result}]
        at.run()
        self.assertFalse(at.exception)
        choice=next(b for b in at.button if b.label=='Download merged Excel')
        with patch('modules.assistant_dialog._model_route',side_effect=lambda cmd,det:det):
            choice.click().run()
        self.assertFalse(at.exception)
        last=at.session_state['operations_chat_history'][-1]
        self.assertTrue(any(out['name'].endswith('.xlsx') for out in last['outputs']))
        self.assertEqual(at.session_state['page'],'assistant')


if __name__=='__main__':unittest.main()
