# -*- coding: utf-8 -*-
import unittest
from unittest import mock

import app
import field_eval


class SecurityHardeningTests(unittest.TestCase):
    def test_formula_rejects_power_operator(self):
        with self.assertRaises(field_eval.FormulaError):
            field_eval.safe_eval('9 ** 9')

    def test_formula_rejects_overlong_expression(self):
        with self.assertRaises(field_eval.FormulaError):
            field_eval.safe_eval('1+' * 300 + '1')

    def test_post_without_csrf_is_rejected(self):
        with app.app.test_client() as client:
            response = client.post('/template/manual-save', data={'template_name': 'x'})
            try:
                self.assertEqual(response.status_code, 400)
            finally:
                response.close()

    def test_manual_template_rejects_source_docx_path_traversal(self):
        form = {
            'csrf_token': 'token',
            'template_name': 'safe-template',
            'stored_name': '..\\secret.docx',
            'field_label_0': '甲方',
            'field_type_0': 'text',
        }
        with app.app.test_client() as client:
            with client.session_transaction() as sess:
                sess['_csrf_token'] = 'token'
            response = client.post('/template/manual-save', data=form)
            try:
                self.assertEqual(response.status_code, 400)
                self.assertIn('文件名无效', response.get_data(as_text=True))
            finally:
                response.close()

    def test_enable_autostart_registers_current_app_command(self):
        completed = mock.Mock(returncode=0, stdout='', stderr='')
        with mock.patch.object(app.os, 'name', 'nt'), mock.patch.object(app, '_run_powershell', return_value=completed) as run:
            app._enable_autostart()

        script = run.call_args.args[0]
        self.assertIn('New-ScheduledTaskAction', script)
        self.assertIn('Register-ScheduledTask', script)
        self.assertIn('--no-browser', script)


if __name__ == '__main__':
    unittest.main()
