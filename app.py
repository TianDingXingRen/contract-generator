"""合同模板制作与生成工具 - Flask Web 应用"""

import os
import sys
import shutil
import uuid
import json
import re
import traceback
import argparse
import threading
import webbrowser
import subprocess
from datetime import date, datetime, timedelta
from flask import (
    Flask, render_template, request, redirect,
    url_for, send_file, session, jsonify, abort
)
import template_def
import docx_builder
import field_eval
import ledger_store
import payment_extractor
import xlsx_exporter
import pdf_exporter


def _runtime_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _resource_base_dir():
    return getattr(sys, '_MEIPASS', BASE_DIR)


BASE_DIR = _runtime_base_dir()
RESOURCE_DIR = _resource_base_dir()

app = Flask(
    __name__,
    template_folder=os.path.join(RESOURCE_DIR, 'templates'),
    static_folder=os.path.join(RESOURCE_DIR, 'static'),
)
app.secret_key = os.environ.get('CONTRACT_TOOL_SECRET_KEY') or os.urandom(24).hex()
app.config['SESSION_COOKIE_SAMESITE'] = 'Strict'

UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'output')
SESSION_FOLDER = os.path.join(BASE_DIR, 'sessions')
template_def.TEMPLATES_DIR = os.path.join(BASE_DIR, 'templates')
ledger_store.DATA_DIR = os.path.join(BASE_DIR, 'data')
ledger_store.DB_PATH = os.path.join(ledger_store.DATA_DIR, 'contracts.db')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)
os.makedirs(SESSION_FOLDER, exist_ok=True)
os.makedirs(template_def.TEMPLATES_DIR, exist_ok=True)
ledger_store.init_db()


def _seed_packaged_assets():
    if os.path.abspath(RESOURCE_DIR) == os.path.abspath(BASE_DIR):
        return
    resource_templates = os.path.join(RESOURCE_DIR, 'templates')
    if os.path.isdir(resource_templates):
        for fname in os.listdir(resource_templates):
            if not fname.endswith('.contract-template'):
                continue
            src = os.path.join(resource_templates, fname)
            dst = os.path.join(template_def.TEMPLATES_DIR, fname)
            if not os.path.exists(dst):
                shutil.copy2(src, dst)

    resource_uploads = os.path.join(RESOURCE_DIR, 'uploads')
    if os.path.isdir(resource_uploads):
        for fname in os.listdir(resource_uploads):
            src = os.path.join(resource_uploads, fname)
            dst = os.path.join(UPLOAD_FOLDER, fname)
            if os.path.isfile(src) and not os.path.exists(dst):
                shutil.copy2(src, dst)


_seed_packaged_assets()

app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB

CONTRACT_STATUS_LABELS = {
    'draft': '草稿',
    'signed': '已签订',
    'active': '履行中',
    'completed': '已完成',
    'void': '已作废',
}
CONFIRM_STATUS_LABELS = {
    'pending': '待确认',
    'confirmed': '已确认',
    'void': '已作废',
}
PAYMENT_STATUS_LABELS = {
    'unpaid': '未付款',
    'partial': '部分付款',
    'paid': '已付款',
}
CONFIDENCE_LABELS = {
    'high': '高',
    'medium': '中',
    'low': '低',
}

MAX_TEMPLATE_FIELDS = 200
MAX_TABLE_COLUMNS = 50
MAX_TABLE_ROWS = 500
MAX_BATCH_CONTRACTS = 100
MAX_PLAN_ROWS = 300
MAX_TEXT_VALUE_LENGTH = 10000
MAX_COUNTERPARTY_LENGTH = 120
AUTOSTART_TASK_NAME = 'ContractLedgerTool'
AUTOSTART_LAUNCHER_NAME = 'ContractLedgerTool_Autostart.vbs'


def save_session_data(sid, data):
    path = os.path.join(SESSION_FOLDER, f'{sid}.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_session_data(sid):
    path = os.path.join(SESSION_FOLDER, f'{sid}.json')
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


def _csrf_token():
    token = session.get('_csrf_token')
    if not token:
        token = uuid.uuid4().hex
        session['_csrf_token'] = token
    return token


@app.before_request
def _protect_post_requests():
    if request.method not in {'POST', 'PUT', 'PATCH', 'DELETE'}:
        return None
    expected = session.get('_csrf_token')
    provided = request.form.get('csrf_token') or request.headers.get('X-CSRF-Token')
    if not expected or not provided or not hmac_compare(expected, provided):
        abort(400, description='CSRF token missing or invalid')
    return None


def hmac_compare(left, right):
    try:
        import hmac
        return hmac.compare_digest(str(left), str(right))
    except Exception:
        return False


@app.context_processor
def inject_label_maps():
    return {
        'contract_status_labels': CONTRACT_STATUS_LABELS,
        'confirm_status_labels': CONFIRM_STATUS_LABELS,
        'payment_status_labels': PAYMENT_STATUS_LABELS,
        'confidence_labels': CONFIDENCE_LABELS,
        'csrf_token': _csrf_token,
    }


def _path_within(root, path):
    root_abs = os.path.abspath(root)
    path_abs = os.path.abspath(path)
    try:
        return os.path.commonpath([root_abs, path_abs]) == root_abs
    except ValueError:
        return False


def _safe_join_file(root, filename, allowed_ext=None):
    name = str(filename or '')
    basename = os.path.basename(name)
    if not basename or basename != name or os.path.isabs(name):
        raise ValueError('文件名无效')
    if allowed_ext and os.path.splitext(basename)[1].lower() not in allowed_ext:
        raise ValueError('文件类型无效')
    path = os.path.abspath(os.path.join(root, basename))
    if not _path_within(root, path):
        raise ValueError('文件路径无效')
    return path


def _safe_uploaded_docx_path(filename):
    return _safe_join_file(UPLOAD_FOLDER, filename, allowed_ext={'.docx'})


def _validate_stored_docx(filename):
    if not filename:
        return ''
    path = _safe_uploaded_docx_path(filename)
    if not os.path.isfile(path):
        raise ValueError('模板源文件不存在')
    return os.path.basename(filename)


def _safe_template_path(name):
    filename = os.path.basename(name or '')
    if not filename.endswith('.contract-template'):
        raise ValueError('模板文件名无效')
    return _safe_join_file(template_def.TEMPLATES_DIR, filename, allowed_ext={'.contract-template'})


def _template_path_from_session(data):
    template_path_data = data.get('template_path', '')
    if template_path_data:
        path = os.path.abspath(template_path_data)
        if _path_within(template_def.TEMPLATES_DIR, path) and os.path.exists(path):
            return path

    template_filename = data.get('template_filename', '')
    if template_filename:
        try:
            path = _safe_template_path(template_filename)
        except ValueError:
            return ''
        if os.path.exists(path):
            return path
    return ''


def _field_key_from_label(label, fallback):
    key = re.sub(r'[^\w一-鿿]', '_', label or '')
    key = re.sub(r'_+', '_', key).strip('_')
    return key or fallback


def _unique_key(base_key, fields):
    key = base_key
    counter = 1
    while any(f.get('key') == key for f in fields):
        key = f'{base_key}_{counter}'
        counter += 1
    return key


def _safe_filename_part(value, fallback='合同'):
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', str(value or '')).strip(' ._')
    return (text[:80] or fallback)


def _limit_text(value, max_len=MAX_TEXT_VALUE_LENGTH):
    text = str(value or '')
    return text[:max_len]


def _bounded_int(value, default=0, min_value=0, max_value=100000, label='数值'):
    text = str(value or '').strip()
    if text == '':
        return default
    try:
        parsed = int(text)
    except ValueError:
        raise ValueError(f'{label}必须是整数')
    if parsed < min_value or parsed > max_value:
        raise ValueError(f'{label}超出允许范围')
    return parsed


def _bounded_decimal_places(value):
    return _bounded_int(value, default=2, min_value=0, max_value=6, label='小数位')


def _safe_col_key(label, index, existing):
    base = field_eval.make_col_key(label, index)
    base = re.sub(r'[^\w一-鿿]', '_', base).strip('_')[:40] or f'col_{index}'
    key = base
    suffix = 1
    while key in existing:
        key = f'{base}_{suffix}'
        suffix += 1
    existing.add(key)
    return key


def _normalize_table_columns(field, submitted_cols):
    if not isinstance(submitted_cols, list):
        raise ValueError('列定义必须是数组')
    if len(submitted_cols) > MAX_TABLE_COLUMNS:
        raise ValueError(f'列数不能超过 {MAX_TABLE_COLUMNS}')

    normalized = []
    existing = set()
    for idx, col in enumerate(submitted_cols):
        if not isinstance(col, dict):
            raise ValueError('列定义格式错误')
        label = _limit_text(col.get('label') or f'列{idx + 1}', 80).strip() or f'列{idx + 1}'
        key = str(col.get('key') or '').strip()
        if not re.fullmatch(r'[\w一-鿿]{1,40}', key) or key in existing:
            key = _safe_col_key(label, idx, existing)
        else:
            existing.add(key)
        field_type = col.get('field_type') if col.get('field_type') in {'text', 'textarea', 'select', 'calculated'} else 'text'
        formula = ''
        decimal_places = 2
        if field_type == 'calculated':
            formula = str(col.get('formula') or '').strip()
            if formula:
                field_eval.validate_formula(formula)
            else:
                field_type = 'text'
            decimal_places = _bounded_decimal_places(col.get('decimal_places', 2))
        normalized_col = {
            'key': key,
            'label': label,
            'field_type': field_type,
            'formula': formula if field_type == 'calculated' else '',
            'default_value': '' if field_type == 'calculated' else _limit_text(col.get('default_value'), 2000),
        }
        if field_type == 'calculated':
            normalized_col['decimal_places'] = decimal_places
        normalized.append(normalized_col)

    if not normalized:
        raise ValueError('列定义不能为空')
    return normalized


def _counterparty_batch_keys(fields, submitted_key=''):
    keys = []
    if submitted_key:
        target = next((f for f in fields if f.get('key') == submitted_key), None)
        keys.append(submitted_key)
        if target:
            label = target.get('label')
            for field in fields:
                key = field.get('key')
                if key and key != submitted_key and field.get('label') == label:
                    keys.append(key)
        return list(dict.fromkeys(keys))

    keywords = [
        '对方单位', '对方名称', '供应商', '供方', '卖方',
        '乙方单位名称', '乙方名称', '客户名称', 'counterparty',
    ]
    for field in fields:
        if field.get('field_type') == 'table':
            continue
        haystack = f'{field.get("label", "")} {field.get("key", "")}'
        if any(keyword in haystack for keyword in keywords):
            key = field.get('key')
            if key:
                keys.append(key)
    return list(dict.fromkeys(keys))


def _looks_like_repeat_row(row_data, row_index):
    if row_index <= 0:
        return False
    marker_cells = sum(1 for cell in row_data if cell['markers'])
    marker_count = sum(len(cell['markers']) for cell in row_data)
    has_formula = any(
        marker.group(1).strip().startswith('=')
        for cell in row_data
        for marker in cell['markers']
    )
    return marker_cells >= 2 or (has_formula and marker_count > 0)


def _add_table_cell_field(fields, table_idx, row_idx, col_idx, marker):
    name = marker.group(1).strip()
    key = _unique_key(_field_key_from_label(name, f'table_{table_idx}_r{row_idx}_c{col_idx}'), fields)
    fields.append({
        'key': key,
        'label': name,
        'field_type': 'text',
        'required': False,
        'location': {
            'type': 'table_cell',
            'table_index': table_idx,
            'row_index': row_idx,
            'col_index': col_idx,
            'placeholder': marker.group(0),
        },
    })


# ── 辅助函数 ─────────────────────────────────────────


def _detect_markers(docx_path):
    """扫描 .docx 中的 {字段名} 标记并返回字段定义列表"""
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(docx_path)
    body = doc.element.body
    marker_re = re.compile(r'\{\{?(.+?)\}\}?')
    fields = []

    para_idx = 0
    table_idx = 0

    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p':
            text = ''.join(t.text or '' for t in child.iter(qn('w:t')))
            for m in marker_re.finditer(text):
                name = m.group(1).strip()
                key = re.sub(r'[^\w一-鿿]', '_', name)
                key = re.sub(r'_+', '_', key).strip('_') or f'field_{para_idx}'
                fields.append({
                    'key': key, 'label': name, 'field_type': 'text',
                    'required': False,
                    'location': {'type': 'paragraph', 'body_index': para_idx, 'placeholder': m.group(0)},
                })
            para_idx += 1

        elif tag == 'tbl':
            rows = child.findall(qn('w:tr'))

            # 收集整表数据
            table_rows_data = []
            has_markers = False
            for ri, row in enumerate(rows):
                cells = row.findall(qn('w:tc'))
                row_data = []
                for ci, cell in enumerate(cells):
                    ctext = ''.join(
                        t.text or ''
                        for p in cell.findall(qn('w:p'))
                        for t in p.iter(qn('w:t'))
                    )
                    markers = list(marker_re.finditer(ctext))
                    if markers:
                        has_markers = True
                    row_data.append({'text': ctext, 'markers': markers})
                table_rows_data.append(row_data)

            if has_markers:
                repeat_row_index = None
                first_marker_row = None
                for ri, row_data in enumerate(table_rows_data):
                    if any(cell['markers'] for cell in row_data):
                        first_marker_row = ri
                        break
                if first_marker_row is not None and _looks_like_repeat_row(table_rows_data[first_marker_row], first_marker_row):
                    repeat_row_index = first_marker_row

                if repeat_row_index is not None:
                    header_row = table_rows_data[0] if table_rows_data else []
                    repeat_row = table_rows_data[repeat_row_index]
                    columns = []

                    for ci, cell_data in enumerate(header_row):
                        col_label = cell_data['text'].strip() or f'列{ci+1}'
                        col_key = field_eval.make_col_key(col_label, ci)
                        col_type = 'text'
                        col_formula = ''

                        if ci < len(repeat_row):
                            for m in repeat_row[ci]['markers']:
                                mn = m.group(1).strip()
                                if mn.startswith('='):
                                    col_type = 'calculated'
                                    col_formula = mn[1:].strip()

                        columns.append({
                            'key': col_key,
                            'label': col_label,
                            'field_type': col_type,
                            'formula': col_formula,
                        })

                    if not columns:
                        columns = [{'key': 'col_0', 'label': '内容', 'field_type': 'text', 'formula': ''}]

                    fields.append({
                        'key': _unique_key(f'table_{table_idx}', fields),
                        'label': f'表格{table_idx + 1}',
                        'field_type': 'table',
                        'required': False,
                        'location': {
                            'type': 'table',
                            'table_index': table_idx,
                            'template_row_index': repeat_row_index,
                        },
                        'columns': columns,
                    })

                for ri, row_data in enumerate(table_rows_data):
                    if ri == repeat_row_index:
                        continue
                    for ci, cell_data in enumerate(row_data):
                        for marker in cell_data['markers']:
                            _add_table_cell_field(fields, table_idx, ri, ci, marker)

            table_idx += 1

    return fields


# ── Routes ──────────────────────────────────────────────

@app.route('/')
def index():
    from datetime import date
    today = date.today()
    contract_stats = ledger_store.get_contract_stats()
    payment_stats = ledger_store.get_payment_stats()
    this_month = ledger_store.get_monthly_payments(today.year, today.month)
    next_month_val = today.month + 1
    next_year = today.year if next_month_val <= 12 else today.year + 1
    next_month_val = next_month_val if next_month_val <= 12 else 1
    next_month = ledger_store.get_monthly_payments(next_year, next_month_val)
    due_soon = ledger_store.get_due_soon_payments(days=7)
    recent_contracts = ledger_store.get_recent_contracts(5)
    recent_templates = template_def.list_templates()[:5]
    autostart = _autostart_status()

    status_labels = {'draft': '草稿', 'signed': '已签订', 'active': '执行中',
                     'completed': '已完成', 'void': '已作废'}

    return render_template('index.html',
        contract_stats=contract_stats,
        payment_stats=payment_stats,
        this_month=this_month,
        next_month=next_month,
        due_soon=due_soon,
        recent_contracts=recent_contracts,
        recent_templates=recent_templates,
        status_labels=status_labels,
        today=today,
        autostart=autostart,
        autostart_error=request.args.get('autostart_error', ''),
    )


@app.route('/create-template')
def create_template():
    """编制模板页面（支持样式上传，支持纯手动）"""
    style_sid = request.args.get('style_sid') or session.pop('style_sid', None)
    stored_name = ''
    raw_name = ''
    detected_fields = []

    if style_sid:
        try:
            style_data = load_session_data(style_sid)
            stored_name = style_data.get('stored_name', '')
            raw_name = style_data.get('raw_name', '')
            detected_fields = style_data.get('detected_fields', [])
        except (FileNotFoundError, json.JSONDecodeError):
            pass

    return render_template('create_template.html',
        stored_name=stored_name,
        raw_name=raw_name,
        detected_fields=detected_fields,
    )


ALLOWED_EXTENSIONS = {'docx'}


@app.route('/template/upload-style', methods=['POST'])
def upload_style():
    """上传合同样式文档并检测 {...} 标记"""
    if 'file' not in request.files:
        return '未选择文件', 400
    file = request.files['file']
    if file.filename == '':
        return '未选择文件', 400

    raw_name = file.filename
    if '.' not in raw_name:
        return '请上传 .docx 格式的文档', 400
    ext = raw_name.rsplit('.', 1)[1].lower()
    if ext not in ALLOWED_EXTENSIONS:
        return '请上传 .docx 格式的文档', 400

    session_id = str(uuid.uuid4())
    stored_name = f'{session_id}.{ext}'
    filepath = os.path.join(UPLOAD_FOLDER, stored_name)
    file.save(filepath)

    try:
        detected_fields = _detect_markers(filepath)
    except Exception as e:
        return f'解析文档失败：{str(e)}', 500

    save_session_data(session_id, {
        'raw_name': raw_name,
        'stored_name': stored_name,
        'detected_fields': detected_fields,
    })
    session['style_sid'] = session_id

    return redirect(url_for('create_template'))


@app.route('/template/manual-save', methods=['POST'])
def template_manual_save():
    """保存手动编制的模板（支持样式上传和纯手动两种模式）"""
    template_name = request.form.get('template_name', '').strip()
    if not template_name:
        return '模板名称不能为空', 400

    try:
        stored_name = _validate_stored_docx(request.form.get('stored_name', '').strip())
    except ValueError as e:
        return str(e), 400

    fields = []
    idx = 0

    while True:
        if idx >= MAX_TEMPLATE_FIELDS:
            return f'字段数量不能超过 {MAX_TEMPLATE_FIELDS}', 400
        label_key = f'field_label_{idx}'
        if label_key not in request.form:
            break

        label = request.form.get(label_key, '').strip()
        if not label:
            idx += 1
            continue

        field_type = request.form.get(f'field_type_{idx}', 'text')
        field_formula = request.form.get(f'field_formula_{idx}', '').strip()
        if field_type == 'calculated' and not field_formula:
            field_type = 'text'
        if field_type == 'calculated':
            try:
                field_eval.validate_formula(field_formula)
            except field_eval.FormulaError as e:
                return f'{label} 公式无效：{e}', 400
        required = bool(request.form.get(f'field_required_{idx}'))

        submitted_key = request.form.get(f'field_key_{idx}', '').strip()
        key_source = submitted_key or label
        key = _unique_key(_field_key_from_label(key_source, f'field_{idx}'), fields)

        # 默认 location
        location = {'type': 'paragraph', 'body_index': 0, 'placeholder': ''}
        # 样式上传字段的 location 信息
        if field_type == 'table':
            table_idx = request.form.get(f'field_table_index_{idx}', '')
            try:
                location = {
                    'type': 'table',
                    'table_index': _bounded_int(table_idx, default=0, label='表格位置'),
                    'template_row_index': _bounded_int(
                        request.form.get(f'field_template_row_index_{idx}', 1),
                        default=1,
                        label='表格模板行',
                    ),
                }
            except ValueError as e:
                return str(e), 400
        else:
            table_cell_idx = request.form.get(f'field_table_index_{idx}', '')
            if table_cell_idx:
                try:
                    location = {
                        'type': 'table_cell',
                        'table_index': _bounded_int(table_cell_idx, label='表格位置'),
                        'row_index': _bounded_int(request.form.get(f'field_row_index_{idx}', 0), label='行位置'),
                        'col_index': _bounded_int(request.form.get(f'field_col_index_{idx}', 0), label='列位置'),
                        'placeholder': _limit_text(request.form.get(f'field_placeholder_{idx}', ''), 200),
                    }
                except ValueError as e:
                    return str(e), 400
            else:
                body_index = request.form.get(f'field_body_index_{idx}', '')
                if body_index:
                    try:
                        location = {
                            'type': 'paragraph',
                            'body_index': _bounded_int(body_index, label='段落位置'),
                            'placeholder': _limit_text(request.form.get(f'field_placeholder_{idx}', ''), 200),
                        }
                    except ValueError as e:
                        return str(e), 400

        field = {
            'id': idx,
            'key': key,
            'label': label,
            'field_type': field_type,
            'required': required,
            'location': location,
        }

        if field_type not in ('table', 'calculated'):
            field['default_value'] = _limit_text(request.form.get(f'field_default_{idx}', ''))

        if field_type == 'select':
            options_text = request.form.get(f'field_options_{idx}', '')
            field['options'] = [_limit_text(o.strip(), 200) for o in options_text.split('\n') if o.strip()][:100]

        elif field_type == 'calculated':
            field['formula'] = field_formula
            try:
                field['decimal_places'] = _bounded_decimal_places(request.form.get(f'field_decimal_{idx}', 2))
            except ValueError as e:
                return str(e), 400
            field['depends_on'] = list(field_eval.get_calc_deps(field))

        elif field_type == 'table':
            columns = []
            col_idx = 0
            while True:
                if col_idx >= MAX_TABLE_COLUMNS:
                    return f'{label} 的列数不能超过 {MAX_TABLE_COLUMNS}', 400
                col_label = request.form.get(f'col_label_{idx}_{col_idx}')
                if col_label is None:
                    break
                col_label = col_label.strip()
                if not col_label:
                    col_idx += 1
                    continue
                col_type = request.form.get(f'col_type_{idx}_{col_idx}', 'text')
                col_formula = request.form.get(f'col_formula_{idx}_{col_idx}', '').strip()
                if col_type == 'calculated' and not col_formula:
                    col_type = 'text'
                if col_type == 'calculated':
                    try:
                        field_eval.validate_formula(col_formula)
                    except field_eval.FormulaError as e:
                        return f'{col_label} 公式无效：{e}', 400
                col_default = _limit_text(request.form.get(f'col_default_{idx}_{col_idx}', ''), 2000)
                col_key = _safe_col_key(col_label, col_idx, {c['key'] for c in columns})
                columns.append({
                    'key': col_key,
                    'label': col_label,
                    'field_type': col_type,
                    'formula': col_formula if col_type == 'calculated' else '',
                    'default_value': col_default if col_type != 'calculated' else '',
                })
                col_idx += 1
            field['columns'] = columns or [{'key': 'col_0', 'label': '内容', 'field_type': 'text', 'formula': ''}]

        fields.append(field)
        idx += 1

    if not fields:
        return '请至少添加一个字段', 400

    for i, f in enumerate(fields):
        f['id'] = i

    tpl = template_def.TemplateDef.create(template_name, stored_name, fields)
    try:
        tpl.validate()
    except template_def.TemplateValidationError as e:
        return f'模板数据验证失败：{str(e)}', 400

    path = tpl.save()

    sid = str(uuid.uuid4())
    save_session_data(sid, {
        'template_name': template_name,
        'template_path': path,
        'template_filename': os.path.basename(path),
        'stored_name': stored_name,
        'step': 'editor',
    })
    session['sid'] = sid

    return redirect(url_for('template_editor', name=os.path.basename(path)))


@app.route('/templates')
def list_templates():
    """已保存模板列表"""
    templates = template_def.list_templates()
    return render_template('list.html', templates=templates)


@app.route('/template/<name>')
def template_editor(name):
    """加载模板到填写编辑器"""
    try:
        path = _safe_template_path(name)
    except ValueError as e:
        return str(e), 400
    if not os.path.exists(path):
        return f'模板文件不存在: {name}', 404

    try:
        tpl = template_def.TemplateDef.load(path)
    except Exception as e:
        return f'加载模板失败：{str(e)}', 500

    sid = str(uuid.uuid4())
    save_session_data(sid, {
        'template_name': tpl.name,
        'template_path': path,
        'template_filename': os.path.basename(path),
        'stored_name': tpl.data.get('source_docx', ''),
        'step': 'editor',
    })
    session['sid'] = sid

    return render_template(
        'editor.html',
        fields=tpl.data['fields'],
        field_count=tpl.field_count,
        template_name=tpl.name,
    )


@app.route('/template/<filename>/delete', methods=['POST'])
def template_delete(filename):
    """删除模板"""
    template_def.delete_template(os.path.basename(filename))
    return redirect(url_for('list_templates'))


@app.route('/template/<name>/versions')
def template_versions(name):
    """模板版本历史"""
    template_name = name.replace('.contract-template', '')
    versions = template_def.list_versions(template_name)
    return render_template('versions.html',
        template_name=template_name, versions=versions)


@app.route('/template/<name>/versions/<version_filename>/restore', methods=['POST'])
def template_version_restore(name, version_filename):
    """恢复模板历史版本"""
    template_name = name.replace('.contract-template', '')
    try:
        template_def.restore_version(template_name, version_filename)
    except FileNotFoundError as e:
        return str(e), 404
    return redirect(url_for('list_templates'))


@app.route('/editor')
def editor():
    """（兼容）旧的编辑器路由"""
    sid = session.get('sid')
    if not sid:
        return redirect(url_for('index'))

    try:
        data = load_session_data(sid)
    except (FileNotFoundError, json.JSONDecodeError):
        return redirect(url_for('index'))

    step = data.get('step', '')
    return render_template(
        'editor.html',
        fields=data.get('fields', []),
        field_count=len(data.get('fields', [])),
        template_name=data.get('template_name', '未命名'),
    )


def _to_calc_number(value):
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        cleaned = value.strip().replace(',', '')
        if cleaned.endswith('%'):
            cleaned = cleaned[:-1]
        try:
            return float(cleaned)
        except ValueError:
            return 0
    return 0


def _calc_context(fields, field_values):
    context = {}
    for field in fields:
        key = field.get('key')
        if not key or field.get('field_type') == 'table':
            continue
        context[key] = _to_calc_number(field_values.get(key, ''))
    return context


def _recalculate_scalar_fields(fields, field_values):
    errors = []
    for field in field_eval.sort_fields_by_dependency(fields):
        if field.get('field_type') != 'calculated':
            continue
        key = field.get('key')
        formula = field.get('formula', '')
        try:
            value = field_eval.safe_eval(formula, _calc_context(fields, field_values))
            decimals = int(field.get('decimal_places', 2))
            field_values[key] = str(field_eval.format_number(value, decimals))
        except (field_eval.FormulaError, ValueError, TypeError) as e:
            errors.append(f'{field.get("label", key)} 公式计算失败：{e}')
    return errors


def _filter_table_rows(field, rows_data):
    columns = field.get('columns', [])
    editable_keys = {
        col.get('key')
        for col in columns
        if col.get('field_type') != 'calculated' and col.get('key')
    }
    filtered = []
    for row in rows_data:
        if not isinstance(row, dict):
            raise ValueError(f'{field.get("label", field.get("key"))} 的表格行数据必须是对象')
        keys_to_check = editable_keys or set(row.keys())
        if any(str(row.get(key, '')).strip() for key in keys_to_check):
            filtered.append({
                str(key)[:80]: _limit_text(value)
                for key, value in row.items()
            })
    return filtered


def _parse_number(value):
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    text = text.replace(',', '').replace('，', '')
    multiplier = 1
    if '万' in text:
        multiplier = 10000
    match = re.search(r'-?\d+(?:\.\d+)?', text)
    if not match:
        return None
    try:
        return round(float(match.group(0)) * multiplier, 2)
    except ValueError:
        return None


def _normalize_date(value):
    text = str(value or '').strip()
    if not text:
        return ''
    patterns = [
        r'(20\d{2})[年/-](\d{1,2})[月/-](\d{1,2})日?',
        r'(20\d{2})(\d{2})(\d{2})',
    ]
    for pattern in patterns:
        m = re.search(pattern, text)
        if not m:
            continue
        y, mo, d = m.groups()
        try:
            return datetime(int(y), int(mo), int(d)).strftime('%Y-%m-%d')
        except ValueError:
            return ''
    return text[:10] if re.match(r'20\d{2}-\d{1,2}-\d{1,2}', text) else ''


def _value_by_keywords(fields, field_values, keywords, numeric=False, date_value=False):
    for field in fields:
        if field.get('field_type') == 'table':
            continue
        key = field.get('key', '')
        label = field.get('label', '')
        haystack = f'{key} {label}'.lower()
        if not any(kw.lower() in haystack for kw in keywords):
            continue
        raw = field_values.get(key, '')
        if numeric:
            parsed = _parse_number(raw)
            if parsed is not None:
                return parsed
        elif date_value:
            parsed = _normalize_date(raw)
            if parsed:
                return parsed
        elif str(raw).strip():
            return str(raw).strip()
    return None


def _infer_contract_summary(tpl, fields, field_values):
    amount = _value_by_keywords(fields, field_values, [
        '合同金额', '总金额', '合同总价', '总价', '价款', '金额', '合计',
        'amount', 'total'
    ], numeric=True)
    sign_date = _value_by_keywords(fields, field_values, [
        '签订日期', '签约日期', '签署日期', '日期', 'sign_date'
    ], date_value=True)
    contract_no = _value_by_keywords(fields, field_values, [
        '合同编号', '合同号', '编号', 'contract_no'
    ])
    title = _value_by_keywords(fields, field_values, [
        '合同名称', '项目名称', '标题', 'title'
    ])
    counterparty = _value_by_keywords(fields, field_values, [
        '对方', '供应商', '供方', '卖方', '乙方', '客户', 'counterparty'
    ])
    owner = _value_by_keywords(fields, field_values, [
        '负责人', '经办人', '业务员', 'owner'
    ])
    if not contract_no:
        contract_no = 'HT' + datetime.now().strftime('%Y%m%d%H%M%S')
    return {
        'contract_no': contract_no,
        'title': title or tpl.name or '未命名合同',
        'counterparty': counterparty or '',
        'amount': amount,
        'sign_date': sign_date or '',
        'owner': owner or '',
        'status': 'draft',
        'template_name': tpl.name,
    }


def _create_ledger_record(tpl, fields, field_values, output_path):
    summary = _infer_contract_summary(tpl, fields, field_values)
    contract_id = ledger_store.create_contract(summary, field_values, output_path)
    try:
        doc_text = payment_extractor.extract_docx_text(output_path)
        plans = payment_extractor.extract_payment_plans(
            doc_text,
            contract_amount=summary.get('amount'),
            sign_date=summary.get('sign_date') or '',
        )
        ledger_store.insert_payment_plans(contract_id, plans)
    except Exception:
        traceback.print_exc()
    return contract_id


def _float_or_none(value):
    parsed = _parse_number(value)
    return parsed if parsed is not None else None


def _int_or_none(value):
    try:
        text = str(value or '').strip()
        return int(text) if text else None
    except ValueError:
        return None


def _next_month_range(today=None):
    today = today or date.today()
    if today.month == 12:
        start = date(today.year + 1, 1, 1)
    else:
        start = date(today.year, today.month + 1, 1)
    if start.month == 12:
        following = date(start.year + 1, 1, 1)
    else:
        following = date(start.year, start.month + 1, 1)
    end = following - timedelta(days=1)
    return start.strftime('%Y-%m-%d'), end.strftime('%Y-%m-%d')


def _ps_quote(value):
    return "'" + str(value).replace("'", "''") + "'"


def _run_powershell(script):
    return subprocess.run(
        ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', script],
        cwd=BASE_DIR,
        capture_output=True,
        text=True,
        timeout=30,
    )


def _autostart_launch_parts():
    if getattr(sys, 'frozen', False):
        return sys.executable, '--no-browser'
    python_exe = sys.executable
    app_script = os.path.join(BASE_DIR, 'app.py')
    return python_exe, f'"{app_script}" --no-browser'


def _startup_folder():
    appdata = os.environ.get('APPDATA')
    if not appdata:
        raise RuntimeError('未找到当前用户的 APPDATA 目录')
    return os.path.join(appdata, 'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup')


def _startup_launcher_path():
    return os.path.join(_startup_folder(), AUTOSTART_LAUNCHER_NAME)


def _vbs_escape(value):
    return str(value).replace('"', '""')


def _autostart_command_line():
    exe, args = _autostart_launch_parts()
    return f'"{exe}" {args}'.strip()


def _write_startup_launcher():
    folder = _startup_folder()
    os.makedirs(folder, exist_ok=True)
    path = _startup_launcher_path()
    command = _autostart_command_line()
    content = (
        'Set shell = CreateObject("WScript.Shell")\n'
        f'shell.CurrentDirectory = "{_vbs_escape(BASE_DIR)}"\n'
        f'shell.Run "{_vbs_escape(command)}", 0, False\n'
    )
    with open(path, 'w', encoding='utf-16') as f:
        f.write(content)
    return path


def _remove_startup_launcher():
    path = _startup_launcher_path()
    if os.path.exists(path):
        os.remove(path)
        return True
    return False


def _autostart_status():
    if os.name != 'nt':
        return {'supported': False, 'enabled': False, 'message': '当前系统不支持此功能'}
    startup_enabled = False
    try:
        startup_enabled = os.path.isfile(_startup_launcher_path())
    except Exception:
        startup_enabled = False
    script = (
        f"$task = Get-ScheduledTask -TaskName {_ps_quote(AUTOSTART_TASK_NAME)} -ErrorAction SilentlyContinue; "
        "if ($task) { Write-Output $task.State }"
    )
    try:
        result = _run_powershell(script)
    except Exception as e:
        return {'supported': True, 'enabled': startup_enabled, 'message': f'无法读取计划任务状态：{e}'}
    task_enabled = result.returncode == 0 and bool(result.stdout.strip())
    message = result.stderr.strip() if result.returncode else ''
    return {'supported': True, 'enabled': startup_enabled or task_enabled, 'message': message}


def _enable_autostart():
    if os.name != 'nt':
        raise RuntimeError('当前系统不支持此功能')
    exe, args = _autostart_launch_parts()
    script = f"""
$Action = New-ScheduledTaskAction -Execute {_ps_quote(exe)} -Argument {_ps_quote(args)} -WorkingDirectory {_ps_quote(BASE_DIR)}
$Trigger = New-ScheduledTaskTrigger -AtLogOn
$Settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
$Principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive
Register-ScheduledTask -TaskName {_ps_quote(AUTOSTART_TASK_NAME)} -Action $Action -Trigger $Trigger -Settings $Settings -Principal $Principal -Description 'Contract Ledger Tool auto start' -Force | Out-Null
"""
    result = _run_powershell(script)
    if result.returncode == 0:
        return 'task'
    _write_startup_launcher()
    return 'startup'


def _disable_autostart():
    if os.name != 'nt':
        raise RuntimeError('当前系统不支持此功能')
    script = f"""
$task = Get-ScheduledTask -TaskName {_ps_quote(AUTOSTART_TASK_NAME)} -ErrorAction SilentlyContinue
if ($task) {{
    Unregister-ScheduledTask -TaskName {_ps_quote(AUTOSTART_TASK_NAME)} -Confirm:$false
}}
"""
    result = _run_powershell(script)
    removed_launcher = _remove_startup_launcher()
    if result.returncode != 0 and not removed_launcher:
        raise RuntimeError(result.stderr.strip() or result.stdout.strip() or '关闭自启动失败')


def _wants_json_response():
    return (
        request.headers.get('X-Requested-With') == 'XMLHttpRequest'
        or 'application/json' in request.headers.get('Accept', '')
    )


def _autostart_json(enabled=None, error=''):
    status = _autostart_status()
    if enabled is not None:
        status['enabled'] = enabled
    payload = {
        'success': not bool(error),
        'enabled': bool(status.get('enabled')),
        'supported': bool(status.get('supported')),
        'label': '开' if status.get('enabled') else '关',
        'message': error,
    }
    return jsonify(payload), (500 if error else 200)


def _form_value_for_field(field, fallback_index):
    fid = field.get('id', fallback_index)
    value = request.form.get(f'field_{fid}')
    if value is None and fid != fallback_index:
        value = request.form.get(f'field_{fallback_index}')
    return value if value is not None else ''


def _apply_submitted_table_columns(fields):
    errors = []
    for i, field in enumerate(fields):
        if field.get('field_type') != 'table':
            continue
        fid = field.get('id', i)
        cols_raw = request.form.get(f'table_cols_{fid}')
        if not cols_raw and fid != i:
            cols_raw = request.form.get(f'table_cols_{i}')
        if not cols_raw:
            continue
        try:
            submitted_cols = json.loads(cols_raw)
        except (json.JSONDecodeError, TypeError):
            errors.append(f'{field.get("label", field.get("key"))} 的列定义格式错误')
            continue
        try:
            field['columns'] = _normalize_table_columns(field, submitted_cols)
        except (ValueError, field_eval.FormulaError) as e:
            errors.append(f'{field.get("label", field.get("key"))} 的列定义无效：{e}')
    return errors


def _parse_submitted_field_values(fields):
    field_values = {}
    input_errors = []
    for i, field in enumerate(fields):
        key = field['key']
        raw_val = _form_value_for_field(field, i).strip()

        if field.get('field_type') == 'table':
            try:
                rows_data = json.loads(raw_val) if raw_val else []
            except (json.JSONDecodeError, TypeError):
                input_errors.append(f'{field.get("label", key)} 的表格数据格式错误')
                rows_data = []
            if not isinstance(rows_data, list):
                input_errors.append(f'{field.get("label", key)} 的表格数据必须是数组')
                rows_data = []
            if len(rows_data) > MAX_TABLE_ROWS:
                input_errors.append(f'{field.get("label", key)} 的表格行数不能超过 {MAX_TABLE_ROWS}')
                rows_data = []
            try:
                rows_data = _filter_table_rows(field, rows_data)
            except ValueError as e:
                input_errors.append(str(e))
                rows_data = []
            field_values[key] = rows_data
        else:
            field_values[key] = _limit_text(raw_val)
    return field_values, input_errors


def _recalculate_table_fields(fields, field_values):
    for field in fields:
        if field.get('field_type') != 'table':
            continue
        rows_data = field_values.get(field['key'], [])
        if not isinstance(rows_data, list):
            rows_data = []
        columns = field.get('columns', [])
        for row in rows_data:
            if not isinstance(row, dict):
                continue
            for col in columns:
                if col.get('field_type') != 'calculated' or not col.get('formula'):
                    continue
                col_key = col.get('key')
                if not col_key:
                    continue
                try:
                    ctx = {}
                    for c in columns:
                        ck = c.get('key')
                        if not ck:
                            continue
                        ctx[ck] = _to_calc_number(row.get(ck, '0'))
                    result = field_eval.safe_eval(col['formula'], ctx)
                    decimals = int(col.get('decimal_places', 2))
                    row[col_key] = field_eval.format_number(result, decimals)
                except (field_eval.FormulaError, ValueError, TypeError):
                    row[col_key] = '?'


def _docx_write_order(fields):
    ordered = field_eval.sort_fields_by_dependency(fields)
    fixed_fields = [field for field in ordered if field.get('field_type') != 'table']
    table_fields = [field for field in ordered if field.get('field_type') == 'table']
    return fixed_fields + table_fields


@app.route('/template-defaults', methods=['POST'])
def save_template_defaults():
    """把当前填写内容保存为模板预制内容，供下次填写时自动带出。"""
    sid = session.get('sid')
    if not sid:
        return jsonify({'success': False, 'message': '未选择模板'}), 400

    try:
        data = load_session_data(sid)
    except (FileNotFoundError, json.JSONDecodeError):
        return jsonify({'success': False, 'message': '会话已失效，请重新选择模板'}), 400

    template_path_data = _template_path_from_session(data)
    if not template_path_data or not os.path.exists(template_path_data):
        return jsonify({'success': False, 'message': '模板文件不存在'}), 404

    try:
        tpl = template_def.TemplateDef.load(template_path_data)
    except Exception as e:
        return jsonify({'success': False, 'message': f'加载模板失败：{e}'}), 500

    fields = tpl.data.get('fields', [])
    errors = []
    for i, field in enumerate(fields):
        field_type = field.get('field_type')
        if field_type == 'table':
            cols_raw = request.form.get(f'table_cols_{field.get("id")}')
            if cols_raw:
                try:
                    submitted_cols = json.loads(cols_raw)
                    field['columns'] = _normalize_table_columns(field, submitted_cols)
                except (json.JSONDecodeError, TypeError):
                    errors.append(f'{field.get("label", field.get("key"))} 的列定义格式错误')
                except (ValueError, field_eval.FormulaError) as e:
                    errors.append(f'{field.get("label", field.get("key"))} 的列定义无效：{e}')

            raw_val = request.form.get(f'field_{i}', '')
            try:
                rows_data = json.loads(raw_val) if raw_val else []
                if not isinstance(rows_data, list):
                    raise ValueError('表格数据必须是数组')
                if len(rows_data) > MAX_TABLE_ROWS:
                    raise ValueError(f'表格行数不能超过 {MAX_TABLE_ROWS}')
                field['default_rows'] = _filter_table_rows(field, rows_data)
            except (json.JSONDecodeError, TypeError, ValueError) as e:
                errors.append(f'{field.get("label", field.get("key"))} 的预制表格内容无效：{e}')
        elif field_type != 'calculated':
            field['default_value'] = _limit_text(request.form.get(f'field_{i}', ''))

    if errors:
        return jsonify({'success': False, 'message': '\n'.join(errors)}), 400

    try:
        tpl.save(template_path_data)
    except Exception as e:
        return jsonify({'success': False, 'message': f'保存模板失败：{e}'}), 500

    return jsonify({'success': True, 'message': '预制内容已保存到模板'})


@app.route('/generate', methods=['POST'])
def generate():
    """生成合同文档"""
    sid = session.get('sid')
    if not sid:
        return redirect(url_for('index'))

    try:
        data = load_session_data(sid)
    except (FileNotFoundError, json.JSONDecodeError):
        return redirect(url_for('index'))

    template_path_data = _template_path_from_session(data)
    if not template_path_data or not os.path.exists(template_path_data):
        print(f'[生成错误] 模板文件不存在: {template_path_data}')
        return '未找到模板数据，请返回重新选择模板', 400

    tpl = template_def.TemplateDef.load(template_path_data)
    fields = tpl.data['fields']
    source_docx = tpl.data.get('source_docx', '')

    print(f'[生成] 模板: {tpl.name}, 字段数: {len(fields)}, source_docx: {source_docx}')

    input_errors = _apply_submitted_table_columns(fields)
    field_values, parse_errors = _parse_submitted_field_values(fields)
    input_errors.extend(parse_errors)

    if input_errors:
        return '\n'.join(input_errors), 400

    # 重新计算表格中的计算列（服务端二次确认）
    _recalculate_table_fields(fields, field_values)

    calc_errors = _recalculate_scalar_fields(fields, field_values)
    if calc_errors:
        return '\n'.join(calc_errors), 400

    # 输出文件名
    raw_name = data.get('raw_name', data.get('template_name', '合同'))
    output_name = f'{os.path.splitext(raw_name)[0]}_已生成.docx'
    output_path = os.path.join(OUTPUT_FOLDER, f'{sid}_{uuid.uuid4().hex[:8]}_output.docx')

    if source_docx:
        # 基于源文档的生成（替换占位符）
        try:
            template_path = _safe_uploaded_docx_path(source_docx)
        except ValueError as e:
            return str(e), 400
        if not os.path.exists(template_path):
            return '找不到模板源文件，文件可能已被清理', 404

        from docx import Document
        doc = Document(template_path)

        ordered_fields = _docx_write_order(fields)

        generation_errors = []
        for field in ordered_fields:
            ftype = field['field_type']
            key = field['key']
            location = field.get('location', {})

            if ftype == 'table':
                try:
                    docx_builder.apply_table_field(doc, field, field_values.get(key, []))
                except Exception as e:
                    generation_errors.append(f'{field.get("label", key)} 写入失败：{e}')
                    traceback.print_exc()
            else:
                try:
                    docx_builder.apply_text_field(doc, location, field_values.get(key, ''), field.get('label', ''), key)
                except Exception as e:
                    generation_errors.append(f'{field.get("label", key)} 写入失败：{e}')
                    print(f'[生成错误] 字段 {field.get("id")} ({key}): {e}')
                    traceback.print_exc()

        if generation_errors:
            return '合同生成失败：\n' + '\n'.join(generation_errors), 500

        doc.save(output_path)
    else:
        # 从零生成（手动编制的模板）
        docx_builder.generate_from_scratch(tpl.data, field_values, output_path)

    contract_id = None
    try:
        contract_id = _create_ledger_record(tpl, fields, field_values, output_path)
    except Exception as e:
        print(f'[台账错误] 合同已生成，但保存台账失败: {e}')
        traceback.print_exc()

    # PDF export (if requested)
    pdf_url = ''
    if request.form.get('generate_pdf') == '1':
        try:
            pdf_path = os.path.splitext(output_path)[0] + '.pdf'
            pdf_exporter.convert_docx_to_pdf(output_path, pdf_path)
            if contract_id:
                pdf_url = url_for('contract_download_pdf', contract_id=contract_id)
        except Exception as e:
            print(f'[PDF 导出失败] {e}')

    response = send_file(
        output_path,
        as_attachment=True,
        download_name=output_name,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )
    if contract_id:
        response.headers['X-Contract-Id'] = str(contract_id)
        response.headers['X-Contract-Detail-Url'] = url_for('contract_detail', contract_id=contract_id)
    if pdf_url:
        response.headers['X-PDF-Url'] = pdf_url
    return response


@app.route('/generate-batch', methods=['POST'])
def generate_batch():
    """批量生成：同一模板 + 多个对方单位 → zip 下载"""
    import zipfile
    sid = session.get('sid')
    if not sid:
        return '会话已过期，请重新选择模板', 400

    try:
        data = load_session_data(sid)
    except (FileNotFoundError, json.JSONDecodeError):
        return '会话已过期，请重新选择模板', 400

    tpl_path = _template_path_from_session(data)
    if not tpl_path:
        return '找不到模板信息', 400

    try:
        tpl = template_def.TemplateDef.load(tpl_path)
    except Exception:
        return '加载模板失败', 500

    tpl_name = data.get('template_name', '') or tpl.name
    fields = tpl.data.get('fields', [])

    input_errors = _apply_submitted_table_columns(fields)
    field_values, parse_errors = _parse_submitted_field_values(fields)
    input_errors.extend(parse_errors)
    if input_errors:
        return '\n'.join(input_errors), 400

    _recalculate_table_fields(fields, field_values)
    calc_errors = _recalculate_scalar_fields(fields, field_values)
    if calc_errors:
        return '\n'.join(calc_errors), 400

    # Batch counterparties
    counterparties_text = request.form.get('batch_counterparties', '').strip()
    counterparties = [c.strip() for c in counterparties_text.split('\n') if c.strip()]
    if not counterparties:
        return '请至少输入一个对方单位', 400
    if len(counterparties) > MAX_BATCH_CONTRACTS:
        return f'批量生成每次不能超过 {MAX_BATCH_CONTRACTS} 份合同', 400
    if any(len(c) > MAX_COUNTERPARTY_LENGTH for c in counterparties):
        return f'对方单位名称不能超过 {MAX_COUNTERPARTY_LENGTH} 个字符', 400

    batch_field_keys = _counterparty_batch_keys(fields, request.form.get('batch_field_key', '').strip())
    if not batch_field_keys:
        return '未能识别对方单位字段，请在"字段变量名"中手动指定', 400

    source_docx = tpl.data.get('source_docx', '')
    try:
        template_path = _safe_uploaded_docx_path(source_docx) if source_docx else ''
    except ValueError as e:
        return str(e), 400
    if source_docx and not os.path.exists(template_path):
        return '找不到模板源文件，文件可能已被清理', 404

    ordered_fields = _docx_write_order(fields)

    zip_path = os.path.join(OUTPUT_FOLDER, f'{sid}_batch.zip')
    gen_errors = []
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for idx, counterparty in enumerate(counterparties):
            batch_values = dict(field_values)
            for batch_field_key in batch_field_keys:
                batch_values[batch_field_key] = counterparty

            suffix = _safe_filename_part(counterparty, f'contract_{idx + 1}')[:30]
            out_path = os.path.join(OUTPUT_FOLDER, f'{sid}_batch_{idx}_{suffix}.docx')

            if source_docx:
                from docx import Document
                doc = Document(template_path)
                for field in ordered_fields:
                    ftype = field['field_type']
                    key = field['key']
                    location = field.get('location', {})
                    if ftype == 'table':
                        try:
                            docx_builder.apply_table_field(doc, field, batch_values.get(key, []))
                        except Exception as e:
                            gen_errors.append(f'{counterparty}: {field.get("label", key)} 写入失败: {e}')
                    else:
                        try:
                            docx_builder.apply_text_field(doc, location, batch_values.get(key, ''), field.get('label', ''), key)
                        except Exception as e:
                            gen_errors.append(f'{counterparty}: {field.get("label", key)} 写入失败: {e}')
                doc.save(out_path)
            else:
                docx_builder.generate_from_scratch(tpl.data, batch_values, out_path)

            # Ledger record
            try:
                _create_ledger_record(tpl, fields, batch_values, out_path)
            except Exception as e:
                gen_errors.append(f'{counterparty}: 台账入账失败 - {e}')

            zf.write(out_path, f'{_safe_filename_part(counterparty, f"contract_{idx + 1}")}_合同.docx')

    download_name = f'{tpl_name}_批量合同_{len(counterparties)}份.zip' if tpl_name else f'批量合同_{len(counterparties)}份.zip'
    response = send_file(
        zip_path,
        as_attachment=True,
        download_name=download_name,
        mimetype='application/zip',
    )
    if gen_errors:
        response.headers['X-Generation-Errors'] = '; '.join(gen_errors[:5])
    return response


@app.route('/contracts')
def contract_ledger():
    q = request.args.get('q', '').strip()
    status = request.args.get('status', '').strip()
    contracts = ledger_store.list_contracts(q=q, status=status)
    return render_template(
        'contracts.html',
        contracts=contracts,
        q=q,
        status=status,
    )


@app.route('/contracts/<int:contract_id>')
def contract_detail(contract_id):
    contract = ledger_store.get_contract(contract_id)
    if not contract:
        return '合同记录不存在', 404
    plans = ledger_store.list_payment_plans(contract_id=contract_id)
    return render_template(
        'contract_detail.html',
        contract=contract,
        plans=plans,
    )


@app.route('/contracts/<int:contract_id>/download')
def contract_download(contract_id):
    contract = ledger_store.get_contract(contract_id)
    if not contract:
        return '合同记录不存在', 404
    docx_path = contract.get('docx_path') or ''
    if not docx_path or not _path_within(OUTPUT_FOLDER, docx_path) or not os.path.exists(docx_path):
        return '合同文件不存在，可能已被移动或删除', 404
    base = contract.get('contract_no') or f'contract_{contract_id}'
    return send_file(
        docx_path,
        as_attachment=True,
        download_name=f'{base}.docx',
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    )


@app.route('/contracts/<int:contract_id>/download-pdf')
def contract_download_pdf(contract_id):
    contract = ledger_store.get_contract(contract_id)
    if not contract:
        return '合同记录不存在', 404
    docx_path = contract.get('docx_path') or ''
    if not docx_path or not _path_within(OUTPUT_FOLDER, docx_path) or not os.path.exists(docx_path):
        return '合同文件不存在，可能已被移动或删除', 404
    base = contract.get('contract_no') or f'contract_{contract_id}'
    pdf_path = os.path.join(OUTPUT_FOLDER, f'{base}.pdf')
    try:
        pdf_exporter.convert_docx_to_pdf(docx_path, pdf_path)
    except Exception as e:
        return f'PDF 导出失败：{e}', 500
    return send_file(
        pdf_path,
        as_attachment=True,
        download_name=f'{base}.pdf',
        mimetype='application/pdf',
    )


@app.route('/contracts/<int:contract_id>/update', methods=['POST'])
def contract_update(contract_id):
    if not ledger_store.get_contract(contract_id):
        return '合同记录不存在', 404
    ledger_store.update_contract(contract_id, {
        'contract_no': request.form.get('contract_no', '').strip(),
        'title': request.form.get('title', '').strip() or '未命名合同',
        'counterparty': request.form.get('counterparty', '').strip(),
        'amount': _float_or_none(request.form.get('amount')),
        'sign_date': _normalize_date(request.form.get('sign_date')) or request.form.get('sign_date', '').strip(),
        'owner': request.form.get('owner', '').strip(),
        'status': request.form.get('status', 'draft').strip() or 'draft',
    })
    return redirect(url_for('contract_detail', contract_id=contract_id))


def _payment_row_from_form(idx):
    prefix = f'plan_{idx}_'
    paid_amount = _float_or_none(request.form.get(prefix + 'paid_amount')) or 0
    return {
        'id': request.form.get(prefix + 'id', '').strip(),
        'phase_name': request.form.get(prefix + 'phase_name', '').strip(),
        'payment_type': request.form.get(prefix + 'payment_type', 'conditional').strip() or 'conditional',
        'trigger_event': request.form.get(prefix + 'trigger_event', '').strip(),
        'trigger_days': _int_or_none(request.form.get(prefix + 'trigger_days')),
        'expected_trigger_date': _normalize_date(request.form.get(prefix + 'expected_trigger_date')) or request.form.get(prefix + 'expected_trigger_date', '').strip(),
        'due_date': _normalize_date(request.form.get(prefix + 'due_date')) or request.form.get(prefix + 'due_date', '').strip(),
        'ratio': _float_or_none(request.form.get(prefix + 'ratio')),
        'due_amount': _float_or_none(request.form.get(prefix + 'due_amount')),
        'paid_amount': paid_amount,
        'paid_date': _normalize_date(request.form.get(prefix + 'paid_date')) or request.form.get(prefix + 'paid_date', '').strip(),
        'condition_text': request.form.get(prefix + 'condition_text', '').strip(),
        'source_text': request.form.get(prefix + 'source_text', '').strip(),
        'confidence': request.form.get(prefix + 'confidence', 'low').strip() or 'low',
        'confirm_status': request.form.get(prefix + 'confirm_status', 'pending').strip() or 'pending',
        'payment_status': request.form.get(prefix + 'payment_status', 'unpaid').strip() or 'unpaid',
        'remark': request.form.get(prefix + 'remark', '').strip(),
    }


def _has_payment_content(row):
    return any(str(row.get(key) or '').strip() for key in [
        'phase_name', 'trigger_event', 'due_date', 'ratio', 'due_amount',
        'condition_text', 'source_text', 'remark'
    ])


def _can_bulk_confirm_payment(plan):
    if (plan.get('confidence') or 'low') == 'low':
        return False
    if plan.get('due_amount') is None and plan.get('ratio') is None:
        return False
    trigger_event = str(plan.get('trigger_event') or '').strip()
    if not plan.get('due_date') and trigger_event in ('', '其他'):
        return False
    return True


@app.route('/contracts/<int:contract_id>/payments/save', methods=['POST'])
def payment_plans_save(contract_id):
    if not ledger_store.get_contract(contract_id):
        return '合同记录不存在', 404
    try:
        count = int(request.form.get('plan_count', 0))
    except ValueError:
        count = 0
    if count > MAX_PLAN_ROWS:
        return f'付款计划行数不能超过 {MAX_PLAN_ROWS}', 400
    for idx in range(count):
        delete_flag = request.form.get(f'plan_{idx}_delete') == '1'
        plan_id = request.form.get(f'plan_{idx}_id', '').strip()
        if delete_flag:
            if plan_id:
                try:
                    ledger_store.delete_payment_plan(int(plan_id), contract_id=contract_id)
                except ValueError:
                    return '付款计划 ID 无效', 400
            continue
        row = _payment_row_from_form(idx)
        plan_id = row.pop('id', '')
        if plan_id:
            try:
                ledger_store.update_payment_plan(int(plan_id), row)
            except ValueError:
                return '付款计划 ID 无效', 400
        elif _has_payment_content(row):
            row['confirm_status'] = row.get('confirm_status') or 'confirmed'
            ledger_store.insert_payment_plan(contract_id, row)
    return redirect(url_for('contract_detail', contract_id=contract_id))


@app.route('/contracts/<int:contract_id>/payments/confirm-all', methods=['POST'])
def payment_plans_confirm_all(contract_id):
    plans = ledger_store.list_payment_plans(contract_id=contract_id, confirm_status='pending')
    for plan in plans:
        if _can_bulk_confirm_payment(plan):
            ledger_store.update_payment_plan(plan['id'], {'confirm_status': 'confirmed'})
    return redirect(url_for('contract_detail', contract_id=contract_id))


@app.route('/api/payments/due-soon')
def api_payments_due_soon():
    """返回 N 天内到期的付款计划"""
    days = request.args.get('days', 7, type=int)
    days = max(0, min(days or 7, 365))
    payments = ledger_store.get_due_soon_payments(days=days)
    count = len(payments)
    total = sum(
        (p.get('due_amount') or 0) - (p.get('paid_amount') or 0)
        for p in payments
    )
    return jsonify({
        'count': count,
        'total_amount': round(total, 2),
        'payments': [{
            'id': p['id'],
            'contract_id': p['contract_id'],
            'contract_no': p.get('contract_no', ''),
            'contract_title': p.get('contract_title', ''),
            'phase_name': p.get('phase_name', ''),
            'due_date': p.get('due_date', ''),
            'due_amount': p.get('due_amount', 0),
            'paid_amount': p.get('paid_amount', 0),
            'counterparty': p.get('counterparty', ''),
            'owner': p.get('owner', ''),
        } for p in payments],
    })


@app.route('/payment-plans')
def payment_plan_list():
    confirm_status = request.args.get('confirm_status', '').strip()
    payment_status = request.args.get('payment_status', '').strip()
    start_date = request.args.get('start_date', '').strip()
    end_date = request.args.get('end_date', '').strip()
    plans = ledger_store.list_payment_plans(
        confirm_status=confirm_status,
        payment_status=payment_status,
        start_date=start_date,
        end_date=end_date,
    )
    next_start, next_end = _next_month_range()
    return render_template(
        'payment_plans.html',
        plans=plans,
        confirm_status=confirm_status,
        payment_status=payment_status,
        start_date=start_date,
        end_date=end_date,
        next_start=next_start,
        next_end=next_end,
    )


@app.route('/payment-plans/export-next-month')
def export_next_month_payments():
    start, end = _next_month_range()
    plans = ledger_store.next_month_payment_plans(start, end)
    filename = f'next_month_payments_{start}_{end}.xlsx'
    output_path = os.path.join(OUTPUT_FOLDER, filename)
    xlsx_exporter.export_payment_plans(output_path, plans, title=f'{start} 至 {end} 付款计划')
    return send_file(
        output_path,
        as_attachment=True,
        download_name=f'下月付款计划_{start}_{end}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/autostart/enable', methods=['POST'])
def autostart_enable():
    try:
        _enable_autostart()
        if _wants_json_response():
            return _autostart_json(enabled=True)
        return redirect(url_for('index'))
    except Exception as e:
        if _wants_json_response():
            return _autostart_json(error=f'开启自启动失败：{e}')
        return redirect(url_for('index', autostart_error=f'开启自启动失败：{e}'))


@app.route('/autostart/disable', methods=['POST'])
def autostart_disable():
    try:
        _disable_autostart()
        if _wants_json_response():
            return _autostart_json(enabled=False)
        return redirect(url_for('index'))
    except Exception as e:
        if _wants_json_response():
            return _autostart_json(error=f'关闭自启动失败：{e}')
        return redirect(url_for('index', autostart_error=f'关闭自启动失败：{e}'))


@app.route('/reset')
def reset():
    session.pop('sid', None)
    return redirect(url_for('index'))


def _open_browser_later(url):
    def opener():
        try:
            webbrowser.open(url)
        except Exception:
            pass

    threading.Timer(1.0, opener).start()


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--host', default='127.0.0.1')
    parser.add_argument('--port', default=5000, type=int)
    parser.add_argument('--no-browser', action='store_true')
    args = parser.parse_args()
    if not args.no_browser:
        _open_browser_later(f'http://{args.host}:{args.port}/')
    app.run(debug=False, host=args.host, port=args.port)
