# -*- coding: utf-8 -*-
"""Route-level regression tests for the Flask contract tool."""

import io
import json
import os
import tempfile
import unittest
import uuid
import zipfile

from docx import Document

import app
import template_def
from utils import helpers


def _docx_text(blob):
    doc = Document(io.BytesIO(blob))
    parts = []
    for paragraph in doc.paragraphs:
        parts.append(paragraph.text or '')
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(''.join(p.text or '' for p in cell.paragraphs))
    return '\n'.join(parts)


class AppFlowTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.old_output = helpers.OUTPUT_FOLDER
        self.old_session = helpers.SESSION_FOLDER
        self.old_create_ledger = helpers.create_ledger_record
        helpers.OUTPUT_FOLDER = os.path.join(self.tmp.name, 'output')
        helpers.SESSION_FOLDER = os.path.join(self.tmp.name, 'sessions')
        os.makedirs(helpers.OUTPUT_FOLDER, exist_ok=True)
        os.makedirs(helpers.SESSION_FOLDER, exist_ok=True)
        helpers.create_ledger_record = lambda *args, **kwargs: None

    def tearDown(self):
        helpers.create_ledger_record = self.old_create_ledger
        helpers.OUTPUT_FOLDER = self.old_output
        helpers.SESSION_FOLDER = self.old_session
        self.tmp.cleanup()

    def test_batch_generation_uses_template_path_session_fallback(self):
        template_files = [
            name for name in os.listdir(template_def.TEMPLATES_DIR)
            if name.endswith('.contract-template')
        ]
        if not template_files:
            self.skipTest('No contract templates available')
        template_filename = sorted(template_files)[0]
        template_path = os.path.join(template_def.TEMPLATES_DIR, template_filename)

        tpl = template_def.TemplateDef.load(template_path)
        form = {
            'batch_counterparties': '测试甲公司\n测试乙公司',
        }
        for index, field in enumerate(tpl.data.get('fields', [])):
            fid = field.get('id', index)
            if field.get('field_type') == 'table':
                form[f'field_{fid}'] = '[]'
                form[f'table_cols_{fid}'] = json.dumps(field.get('columns', []), ensure_ascii=False)
            else:
                form[f'field_{fid}'] = f'测试值{fid}'

        sid = uuid.uuid4().hex
        helpers.save_session_data(sid, {
            'template_name': tpl.name,
            'template_path': template_path,
            'stored_name': tpl.data.get('source_docx', ''),
            'step': 'editor',
        })

        with app.app.test_client() as client:
            with client.session_transaction() as sess:
                sess['sid'] = sid
                sess['_csrf_token'] = 'test-token'
            form['csrf_token'] = 'test-token'
            response = client.post('/generate-batch', data=form)
            status_code = response.status_code
            response_body = response.get_data()
            response.close()

        self.assertEqual(status_code, 200, response_body[:200])
        with zipfile.ZipFile(io.BytesIO(response_body)) as zf:
            names = zf.namelist()
            self.assertEqual(len(names), 2)
            first_text = _docx_text(zf.read(names[0]))

        self.assertIn('测试甲公司', first_text)


if __name__ == '__main__':
    unittest.main()
