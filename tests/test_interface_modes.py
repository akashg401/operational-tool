"""Smoke-test the per-session Classic/V2 switch and shared workflows."""
import unittest
from unittest.mock import patch
from pathlib import Path
APP = str(Path(__file__).resolve().parents[1] / 'app.py')
from streamlit.testing.v1 import AppTest


class InterfaceModesTests(unittest.TestCase):
    def setUp(self):
        self.at = AppTest.from_file(APP, default_timeout=60).run()
        self.assertFalse(self.at.exception)

    def check(self):
        self.assertFalse(self.at.exception, [e.message for e in self.at.exception])

    def test_default_ag_and_clickable_chat_choices(self):
        at=self.at
        self.assertEqual(at.session_state['page'],'assistant')
        self.assertIn('AG · AI Assistant',[h.value for h in at.header])
        with patch('modules.assistant_dialog._model_route',side_effect=lambda command,deterministic: deterministic):
            at.button(key='ag_choice_0_0').click().run();self.check()
            self.assertEqual(at.session_state['operations_chat_task']['awaiting'],'portal')
            at.button(key='ag_choice_2_0').click().run();self.check()
            self.assertEqual(at.session_state['operations_chat_task']['options']['portal'],'Dolphin portal')
            self.assertEqual(at.session_state['operations_chat_task']['awaiting'],'files')
            self.assertEqual(at.session_state['page'],'assistant')
        at.button(key='navigation_home').click().run();self.check()
        self.assertEqual(at.session_state['page'],'home')

    def test_toggle_classic_and_keep_shared_route(self):
        at = self.at
        self.assertEqual(at.session_state['interface_mode'], 'v2')
        at.button(key='switch_interface_mode').click().run()
        self.check()
        self.assertEqual(at.session_state['interface_mode'], 'classic')
        self.assertEqual(at.query_params['view'], 'classic')
        for route in ('csv', 'policy', 'report_merger', 'split', 'merge'):
            self.assertTrue(at.button(key=f'classic_home_{route}'))
        at.button(key='classic_home_csv').click().run(); self.check()
        self.assertEqual(at.session_state['page'], 'csv')
        at.button(key='switch_interface_mode').click().run(); self.check()
        self.assertEqual(at.session_state['interface_mode'], 'v2')
        self.assertEqual(at.session_state['page'], 'csv')

    def test_v2_only_route_and_separate_user_preference(self):
        at = self.at
        at.button(key='navigation_assistant').click().run(); self.check()
        self.assertEqual(at.session_state['page'], 'assistant')
        at.button(key='switch_interface_mode').click().run(); self.check()
        self.assertEqual(at.session_state['page'], 'home')
        self.assertEqual(at.session_state['interface_mode'], 'classic')
        other = AppTest.from_file(APP, default_timeout=60).run()
        self.assertFalse(other.exception)
        self.assertEqual(other.session_state['interface_mode'], 'v2')

    def test_classic_bookmark(self):
        classic = AppTest.from_file(APP, default_timeout=60)
        classic.query_params['view'] = 'classic'
        classic.run()
        self.assertFalse(classic.exception)
        self.assertEqual(classic.session_state['interface_mode'], 'classic')
        for key in ('policy', 'report_merger', 'split', 'merge'):
            classic.button(key=f'classic_home_{key}').click().run()
            self.assertFalse(classic.exception)
            self.assertEqual(classic.session_state['page'], key)
            assert classic.button(key='switch_interface_mode')
            back = next(x for x in classic.button if 'Back to Home' in x.label)
            back.click().run()
            self.assertFalse(classic.exception)
        classic.button(key='switch_interface_mode').click().run()
        self.assertFalse(classic.exception)
        self.assertEqual(classic.session_state['interface_mode'], 'v2')

if __name__ == '__main__': unittest.main()
