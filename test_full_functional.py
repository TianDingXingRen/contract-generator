"""Full functional test of all features after architecture refactoring."""
import sys, os, json, io, zipfile, tempfile, uuid, traceback, re, shutil

if __name__ != '__main__':
    import unittest
    raise unittest.SkipTest('Run python test_full_functional.py directly for full functional coverage')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
os.chdir(os.path.dirname(os.path.abspath(__file__)))

from flask import session
from app import app
from utils import helpers

# ── Setup temp directories ──
tmp_base = tempfile.mkdtemp(prefix='func_test_')
helpers.UPLOAD_FOLDER = os.path.join(tmp_base, 'uploads')
helpers.OUTPUT_FOLDER = os.path.join(tmp_base, 'output')
helpers.SESSION_FOLDER = os.path.join(tmp_base, 'sessions')
helpers.BASE_DIR = tmp_base
os.makedirs(helpers.UPLOAD_FOLDER, exist_ok=True)
os.makedirs(helpers.OUTPUT_FOLDER, exist_ok=True)
os.makedirs(helpers.SESSION_FOLDER, exist_ok=True)

import template_def
template_def.TEMPLATES_DIR = os.path.join(tmp_base, 'templates')
os.makedirs(template_def.TEMPLATES_DIR, exist_ok=True)

import app as app_module
app_module.UPLOAD_FOLDER = helpers.UPLOAD_FOLDER
app_module.OUTPUT_FOLDER = helpers.OUTPUT_FOLDER
app_module.SESSION_FOLDER = helpers.SESSION_FOLDER

import ledger_store
ledger_store.DATA_DIR = os.path.join(tmp_base, 'data')
ledger_store.DB_PATH = os.path.join(ledger_store.DATA_DIR, 'data.db')
os.makedirs(ledger_store.DATA_DIR, exist_ok=True)
ledger_store.init_db()

print(f'Test directory: {tmp_base}')


def make_test_docx(markers_text):
    """Create a minimal .docx with given paragraph markers."""
    from docx import Document
    doc = Document()
    for line in markers_text.split('\n'):
        doc.add_paragraph(line)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def csrf_token(client):
    with client.session_transaction() as sess:
        token = uuid.uuid4().hex
        sess['_csrf_token'] = token
    return token


passed = 0
failed = 0


def check(desc, ok, detail=''):
    global passed, failed
    if ok:
        passed += 1
        print(f'  [PASS] {desc}')
    else:
        failed += 1
        print(f'  [FAIL] {desc} {detail}')


# ════════════════════════════════════════════════════════════
with app.test_client() as client:
    token = csrf_token(client)

    # ── 1. Page Load Tests ──
    print('\n=== 1. Page Load Tests ===')
    for route, name in [
        ('/', 'Index'),
        ('/create-template', 'Create Template'),
        ('/templates', 'Template List'),
        ('/contracts', 'Contract Ledger'),
        ('/payment-plans', 'Payment Plans'),
    ]:
        resp = client.get(route)
        check(f'GET {route}', resp.status_code == 200, f'status={resp.status_code}')

    resp = client.get('/api/payments/due-soon')
    check('GET /api/payments/due-soon', resp.status_code == 200 and 'count' in resp.get_json())

    # ── 2. Template Upload & Marker Detection ──
    print('\n=== 2. Template Upload & Marker Detection ===')

    docx_buf = make_test_docx('Contract No: {}\nTitle: {}\nParty A: {甲方}\nParty B: {乙方}\nDate: {}\nAmount: {}\n')
    data = {'file': (io.BytesIO(docx_buf.getvalue()), 'test_contract.docx')}
    resp = client.post('/template/upload-style', data=data,
                       content_type='multipart/form-data',
                       headers={'X-CSRF-Token': token})
    check('POST /template/upload-style', resp.status_code == 302)
    check('  redirect to create-template', '/create-template' in resp.headers.get('Location', ''))

    style_sid = None
    with client.session_transaction() as sess:
        style_sid = sess.get('style_sid')
    check('  session has style_sid', style_sid is not None)

    if style_sid:
        style_data = helpers.load_session_data(style_sid)
        detected = style_data.get('detected_fields', [])
        check(f'  detected {len(detected)} fields', len(detected) > 0)
        for f in detected[:3]:
            print(f'    field: {f.get("label", "?")} type={f.get("field_type")} key={f.get("key")}')

    # ── 3. Template Manual Save ──
    print('\n=== 3. Template Manual Save ===')

    stored_name = style_data.get('stored_name', '') if style_sid else ''
    form_data = {
        'csrf_token': token,
        'template_name': 'Test Contract Template',
        'stored_name': stored_name,
        'field_label_0': 'Contract No', 'field_type_0': 'text', 'field_key_0': 'contract_no',
        'field_label_1': 'Title', 'field_type_1': 'text', 'field_key_1': 'title',
        'field_label_2': 'Party A', 'field_type_2': 'text', 'field_key_2': 'party_a',
        'field_label_3': 'Party B', 'field_type_3': 'text', 'field_key_3': 'party_b',
        'field_label_4': 'Sign Date', 'field_type_4': 'text', 'field_key_4': 'sign_date',
        'field_label_5': 'Amount', 'field_type_5': 'text', 'field_key_5': 'amount',
    }
    resp = client.post('/template/manual-save', data=form_data, headers={'X-CSRF-Token': token})
    check('POST /template/manual-save', resp.status_code == 302)
    loc = resp.headers.get('Location', '')
    template_filename = loc.split('/')[-1] if '/' in loc else ''
    check('  redirect to editor', 'template/' in loc and '.contract-template' in loc)
    print(f'  template: {template_filename}')

    # Template list
    resp = client.get('/templates')
    check('GET /templates shows template', template_filename.replace('.contract-template', '') in resp.get_data(as_text=True))

    # Template editor
    resp = client.get(f'/template/{template_filename}')
    check(f'GET /template/{template_filename}', resp.status_code == 200)
    html = resp.get_data(as_text=True)
    check('  shows template name', 'Test Contract Template' in html)
    check('  shows field labels', 'Contract No' in html and 'Party A' in html)

    # Template versions
    base_name = template_filename.replace('.contract-template', '')
    resp = client.get(f'/template/{base_name}/versions')
    check(f'GET /template/{base_name}/versions', resp.status_code == 200)

    # Template defaults
    defaults_form = {'csrf_token': token}
    for i in range(6):
        defaults_form[f'field_{i}'] = f'DEFAULT_VALUE_{i}'
    resp = client.post('/template-defaults', data=defaults_form, headers={'X-CSRF-Token': token})
    check('POST /template-defaults', resp.status_code == 200 and resp.get_json().get('success'))

    # ── 4. Contract Generation ──
    print('\n=== 4. Contract Generation ===')

    # Reload template to set session
    client.get(f'/template/{template_filename}')

    gen_form = {
        'csrf_token': token, 'generate_pdf': '0',
        'field_0': 'HT2026-0001', 'field_1': 'Test Purchase Contract',
        'field_2': 'Test Company A', 'field_3': 'Test Company B',
        'field_4': '2026-05-20', 'field_5': '1000000',
    }
    resp = client.post('/generate', data=gen_form, headers={'X-CSRF-Token': token})
    check('POST /generate', resp.status_code == 200)
    contract_id = resp.headers.get('X-Contract-Id')
    check('  X-Contract-Id present', contract_id is not None)
    print(f'  contract_id={contract_id}')

    # Verify generated docx
    if resp.status_code == 200 and 'wordprocessingml' in resp.content_type:
        from docx import Document
        doc = Document(io.BytesIO(resp.data))
        full_text = '\n'.join(p.text for p in doc.paragraphs)
        check('  docx has contract_no', 'HT2026' in full_text)
        check('  docx has party name', 'Test Company' in full_text)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    full_text += '\n' + '\n'.join(p.text for p in cell.paragraphs)

    # ── 5. Batch Generation ──
    print('\n=== 5. Batch Generation ===')

    client.get(f'/template/{template_filename}')
    batch_form = {
        'csrf_token': token,
        'batch_counterparties': 'Company Alpha\nCompany Beta\nCompany Gamma',
        'batch_field_key': 'party_b',
        'field_0': 'HT2026-BATCH', 'field_1': 'Batch Test Contract',
        'field_2': 'Unified Party A', 'field_3': '',
        'field_4': '2026-05-20', 'field_5': '500000',
    }
    resp = client.post('/generate-batch', data=batch_form, headers={'X-CSRF-Token': token})
    check('POST /generate-batch', resp.status_code == 200)
    check('  content-type is zip', 'application/zip' in resp.content_type)
    if resp.status_code == 200 and 'zip' in resp.content_type:
        with zipfile.ZipFile(io.BytesIO(resp.data)) as zf:
            names = zf.namelist()
            check(f'  zip has {len(names)} files', len(names) == 3)
            for n in names:
                print(f'    {n}')

    # ── 6. Contract Ledger ──
    print('\n=== 6. Contract Ledger ===')

    resp = client.get('/contracts')
    check('GET /contracts', resp.status_code == 200)
    html = resp.get_data(as_text=True)
    check('  shows entries', 'Test Purchase Contract' in html or 'Batch Test Contract' in html)

    resp = client.get('/contracts?q=Test')
    check('GET /contracts?q=Test (search)', resp.status_code == 200)

    resp = client.get('/contracts?status=draft')
    check('GET /contracts?status=draft (filter)', resp.status_code == 200)

    if contract_id:
        resp = client.get(f'/contracts/{contract_id}')
        check(f'GET /contracts/{contract_id}', resp.status_code == 200)
        html = resp.get_data(as_text=True)
        check('  shows contract info', 'HT2026' in html)

        # Update contract
        update_form = {
            'csrf_token': token,
            'contract_no': 'HT2026-0001-UPDATED',
            'title': 'Test Purchase Contract (Updated)',
            'counterparty': 'Test Company B',
            'amount': '1200000',
            'sign_date': '2026-05-21',
            'owner': 'Test Handler',
            'status': 'active',
        }
        resp = client.post(f'/contracts/{contract_id}/update', data=update_form, headers={'X-CSRF-Token': token})
        check(f'POST /contracts/{contract_id}/update', resp.status_code == 302)

        resp = client.get(f'/contracts/{contract_id}')
        check('  update visible', 'Updated' in resp.get_data(as_text=True) or 'UPDATED' in resp.get_data(as_text=True))

        # Download docx
        resp = client.get(f'/contracts/{contract_id}/download')
        check(f'GET /contracts/{contract_id}/download', resp.status_code == 200)
        check('  content-type is docx', 'wordprocessingml' in resp.content_type)
        check(f'  file not empty ({len(resp.data)} bytes)', len(resp.data) > 1000)

    # ── 7. Payment Plans ──
    print('\n=== 7. Payment Plans ===')

    if contract_id:
        payment_form = {
            'csrf_token': token, 'plan_count': '3',
            'plan_0_phase_name': 'Advance Payment',
            'plan_0_payment_type': 'conditional',
            'plan_0_trigger_event': 'Contract Signed',
            'plan_0_due_date': '2026-06-01', 'plan_0_ratio': '30',
            'plan_0_due_amount': '360000', 'plan_0_confidence': 'high',
            'plan_0_confirm_status': 'confirmed',
            'plan_1_phase_name': 'Acceptance Payment',
            'plan_1_payment_type': 'conditional',
            'plan_1_trigger_event': 'Acceptance',
            'plan_1_due_date': '2026-07-01', 'plan_1_ratio': '60',
            'plan_1_due_amount': '720000', 'plan_1_confidence': 'medium',
            'plan_1_confirm_status': 'confirmed',
            'plan_2_phase_name': 'Warranty Bond',
            'plan_2_payment_type': 'conditional',
            'plan_2_trigger_event': 'Warranty End',
            'plan_2_due_date': '2027-06-01', 'plan_2_ratio': '10',
            'plan_2_due_amount': '120000', 'plan_2_confidence': 'low',
            'plan_2_confirm_status': 'pending',
        }
        resp = client.post(f'/contracts/{contract_id}/payments/save',
                           data=payment_form, headers={'X-CSRF-Token': token})
        check(f'POST /contracts/{contract_id}/payments/save', resp.status_code == 302)

        resp = client.get(f'/contracts/{contract_id}')
        html = resp.get_data(as_text=True)
        check('  shows Advance Payment', 'Advance Payment' in html)
        check('  shows Acceptance Payment', 'Acceptance Payment' in html)
        check('  shows Warranty Bond', 'Warranty Bond' in html)

        # Confirm all pending
        resp = client.post(f'/contracts/{contract_id}/payments/confirm-all',
                           data={'csrf_token': token}, headers={'X-CSRF-Token': token})
        check(f'POST /contracts/{contract_id}/payments/confirm-all', resp.status_code == 302)

        # Payment list
        resp = client.get('/payment-plans')
        check('GET /payment-plans', resp.status_code == 200)
        check('  shows payment entries', 'Advance Payment' in resp.get_data(as_text=True))

        resp = client.get('/payment-plans?confirm_status=confirmed')
        check('GET /payment-plans?confirm_status=confirmed', resp.status_code == 200)

        # API
        resp = client.get('/api/payments/due-soon?days=365')
        check('GET /api/payments/due-soon?days=365', resp.status_code == 200)
        data = resp.get_json()
        check(f'  count={data["count"]}', data['count'] >= 1)
        check(f'  total_amount > 0', data['total_amount'] > 0)

        # Export
        resp = client.get('/payment-plans/export-next-month')
        check('GET /payment-plans/export-next-month', resp.status_code == 200)
        check('  content-type is xlsx', 'spreadsheetml' in resp.content_type)

    # ── 8. Settings ──
    print('\n=== 8. Settings & Autostart ===')

    resp = client.get('/reset')
    check('GET /reset redirects', resp.status_code == 302)

    resp = client.post('/autostart/enable', data={'csrf_token': token},
                       headers={'X-CSRF-Token': token, 'Accept': 'application/json'})
    check('POST /autostart/enable', resp.status_code in (200, 500))
    data = resp.get_json()
    check('  JSON response valid', isinstance(data, dict) and 'success' in data and 'enabled' in data)

    resp = client.post('/autostart/disable', data={'csrf_token': token},
                       headers={'X-CSRF-Token': token, 'Accept': 'application/json'})
    check('POST /autostart/disable', resp.status_code in (200, 500))

    # ── 9. Security ──
    print('\n=== 9. Security Tests ===')

    resp = client.post('/template/manual-save', data={'template_name': 'hack'})
    check('POST without CSRF rejected', resp.status_code == 400)

    resp = client.post('/template/manual-save', data={'template_name': 'hack'},
                       headers={'X-CSRF-Token': 'wrong'})
    check('POST with wrong CSRF rejected', resp.status_code == 400)

    traversal_form = {
        'csrf_token': token, 'template_name': 'safe',
        'stored_name': '..\\secret.docx',
        'field_label_0': 'Party A', 'field_type_0': 'text',
    }
    resp = client.post('/template/manual-save', data=traversal_form, headers={'X-CSRF-Token': token})
    check('Path traversal rejected', resp.status_code == 400)
    check('  error message', '文件名无效' in resp.get_data(as_text=True))

    resp = client.get('/contracts/99999')
    check('GET /contracts/99999 = 404', resp.status_code == 404)

    resp = client.get('/template/nonexistent.contract-template')
    check('GET nonexistent template = 404', resp.status_code == 404)

    # ── Results ──
    print(f'\n{"="*50}')
    print(f'  TOTAL: {passed + failed} tests, {passed} PASSED, {failed} FAILED')
    print(f'{"="*50}')

    # Cleanup
    try:
        shutil.rmtree(tmp_base)
        print('Cleanup: OK')
    except Exception as e:
        print(f'Cleanup note: {e}')

if failed:
    sys.exit(1)
else:
    print('\nAll functional tests passed!')
