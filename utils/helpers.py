"""Shared helpers: session, field keys, date/number parsing, marker detection,
document generation, payment management, autostart, and label maps.

Path variables (UPLOAD_FOLDER, BASE_DIR, etc.) are set by app.py at startup.
"""

from __future__ import annotations

import json
import os
import re
import sys
import subprocess
import time as _time
from datetime import date, datetime, timedelta
from typing import Any, Optional

from docx import Document
from docx.oxml.ns import qn

import field_eval
import template_def
import ledger_store
import payment_extractor
import docx_builder
import pdf_exporter
from utils.security import (
    path_within, safe_join_file, limit_text,
    bounded_int, bounded_decimal_places,
    MAX_TABLE_COLUMNS, MAX_TABLE_ROWS, MAX_BATCH_CONTRACTS,
    MAX_PLAN_ROWS, MAX_TEXT_VALUE_LENGTH, MAX_COUNTERPARTY_LENGTH,
    MAX_TEMPLATE_FIELDS,
)
from utils.logger import get_logger

# ── Paths set by app.py at startup ──
UPLOAD_FOLDER = None
OUTPUT_FOLDER = None
SESSION_FOLDER = None
BASE_DIR = None

# ── Autostart constants ──
AUTOSTART_TASK_NAME = 'ContractLedgerTool'
AUTOSTART_LAUNCHER_NAME = 'ContractLedgerTool_Autostart.vbs'
AUTOSTART_LEGACY_LAUNCHER_NAMES = ('ContractLedgerTool.vbs',)

# ── Label maps ──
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


# ═══════════════════════════════════════════════════════
#  Session helpers
# ═══════════════════════════════════════════════════════

def save_session_data(sid: str, data: dict[str, Any]) -> None:
    path = os.path.join(SESSION_FOLDER, f'{sid}.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_session_data(sid: str) -> dict[str, Any]:
    path = os.path.join(SESSION_FOLDER, f'{sid}.json')
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


# ═══════════════════════════════════════════════════════
#  Path helpers
# ═══════════════════════════════════════════════════════

def safe_uploaded_docx_path(filename: str) -> str:
    return safe_join_file(UPLOAD_FOLDER, filename, allowed_ext={'.docx'})


def safe_template_path(name: str) -> str:
    filename = os.path.basename(name or '')
    if not filename.endswith('.contract-template'):
        raise ValueError('模板文件名无效')
    return safe_join_file(template_def.TEMPLATES_DIR, filename, allowed_ext={'.contract-template'})


def validate_stored_docx(filename: str) -> str:
    if not filename:
        return ''
    path = safe_uploaded_docx_path(filename)
    if not os.path.isfile(path):
        raise ValueError('模板源文件不存在')
    return os.path.basename(filename)


def template_path_from_session(data: dict[str, Any]) -> str:
    template_path_data = data.get('template_path', '')
    if template_path_data:
        path = os.path.abspath(template_path_data)
        if path_within(template_def.TEMPLATES_DIR, path) and os.path.exists(path):
            return path

    template_filename = data.get('template_filename', '')
    if template_filename:
        try:
            path = safe_template_path(template_filename)
        except ValueError:
            return ''
        if os.path.exists(path):
            return path
    return ''


def validate_template_source_bindings(fields, source_docx_path: str) -> list[str]:
    """Check that stored field locations still point to the source document."""
    if not source_docx_path:
        return []
    errors = []
    try:
        doc = Document(source_docx_path)
    except Exception as e:
        return [f'无法读取模板源文件：{e}']

    paragraphs = list(doc.paragraphs)
    body_text = '\n'.join(p.text or '' for p in paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                body_text += '\n' + '\n'.join(p.text or '' for p in cell.paragraphs)

    for field in fields or []:
        label = field.get('label') or field.get('key') or '未命名字段'
        location = field.get('location') or {}
        loc_type = location.get('type')
        placeholder = location.get('placeholder') or ''
        if placeholder and placeholder not in body_text:
            errors.append(f'{label} 的占位符 {placeholder} 在源文档中不存在')
        if loc_type == 'paragraph':
            body_index = location.get('body_index', -1)
            if not isinstance(body_index, int) or body_index < 0 or body_index >= len(paragraphs):
                errors.append(f'{label} 的段落位置无效')
        elif loc_type == 'table':
            table_index = location.get('table_index', -1)
            row_index = location.get('template_row_index', -1)
            if not isinstance(table_index, int) or table_index < 0 or table_index >= len(doc.tables):
                errors.append(f'{label} 的表格位置无效')
            elif not isinstance(row_index, int) or row_index < 0 or row_index >= len(doc.tables[table_index].rows):
                errors.append(f'{label} 的表格模板行无效')
        elif loc_type == 'table_cell':
            table_index = location.get('table_index', -1)
            row_index = location.get('row_index', -1)
            col_index = location.get('col_index', -1)
            if not isinstance(table_index, int) or table_index < 0 or table_index >= len(doc.tables):
                errors.append(f'{label} 的表格位置无效')
                continue
            table = doc.tables[table_index]
            if not isinstance(row_index, int) or row_index < 0 or row_index >= len(table.rows):
                errors.append(f'{label} 的表格行位置无效')
                continue
            if not isinstance(col_index, int) or col_index < 0 or col_index >= len(table.rows[row_index].cells):
                errors.append(f'{label} 的表格列位置无效')
    return errors


# ═══════════════════════════════════════════════════════
#  Field key helpers
# ═══════════════════════════════════════════════════════

def field_key_from_label(label: str, fallback: str) -> str:
    key = re.sub(r'[^\w一-鿿]', '_', label or '')
    key = re.sub(r'_+', '_', key).strip('_')
    return key or fallback


def unique_key(base_key, fields):
    key = base_key
    counter = 1
    while any(f.get('key') == key for f in fields):
        key = f'{base_key}_{counter}'
        counter += 1
    return key


def safe_col_key(label: str, index: int, existing: set[str]) -> str:
    base = field_eval.make_col_key(label, index)
    base = re.sub(r'[^\w一-鿿]', '_', base).strip('_')[:40] or f'col_{index}'
    key = base
    suffix = 1
    while key in existing:
        key = f'{base}_{suffix}'
        suffix += 1
    existing.add(key)
    return key


# ═══════════════════════════════════════════════════════
#  String / number / date helpers
# ═══════════════════════════════════════════════════════

def safe_filename_part(value, fallback: str = '合同') -> str:
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', str(value or '')).strip(' ._')
    return (text[:80] or fallback)


def parse_number(value) -> Optional[float]:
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


def normalize_date(value) -> str:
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


def to_calc_number(value):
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


def float_or_none(value) -> Optional[float]:
    parsed = parse_number(value)
    return parsed if parsed is not None else None


def int_or_none(value) -> Optional[int]:
    try:
        text = str(value or '').strip()
        return int(text) if text else None
    except ValueError:
        return None


# ═══════════════════════════════════════════════════════
#  Marker detection
# ═══════════════════════════════════════════════════════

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
    key = unique_key(field_key_from_label(name, f'table_{table_idx}_r{row_idx}_c{col_idx}'), fields)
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


def detect_markers(docx_path: str) -> list[dict[str, Any]]:
    """Scan .docx for {field_name} markers and return field definitions."""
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
                        'key': unique_key(f'table_{table_idx}', fields),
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


# ═══════════════════════════════════════════════════════
#  Calculation helpers
# ═══════════════════════════════════════════════════════

def calc_context(fields, field_values):
    context = {}
    for field in fields:
        key = field.get('key')
        if not key or field.get('field_type') == 'table':
            continue
        context[key] = to_calc_number(field_values.get(key, ''))
    return context


def recalculate_scalar_fields(fields, field_values):
    errors = []
    try:
        ordered_fields = field_eval.sort_fields_by_dependency(fields)
    except field_eval.FormulaError as e:
        return [str(e)]
    for field in ordered_fields:
        if field.get('field_type') != 'calculated':
            continue
        key = field.get('key')
        formula = field.get('formula', '')
        try:
            value = field_eval.safe_eval(formula, calc_context(fields, field_values))
            decimals = int(field.get('decimal_places', 2))
            field_values[key] = str(field_eval.format_number(value, decimals))
        except (field_eval.FormulaError, ValueError, TypeError) as e:
            errors.append(f'{field.get("label", key)} 公式计算失败：{e}')
    return errors


def recalculate_table_fields(fields, field_values):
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
                        ctx[ck] = to_calc_number(row.get(ck, '0'))
                    result = field_eval.safe_eval(col['formula'], ctx)
                    decimals = int(col.get('decimal_places', 2))
                    row[col_key] = field_eval.format_number(result, decimals)
                except (field_eval.FormulaError, ValueError, TypeError):
                    row[col_key] = '?'


def filter_table_rows(field, rows_data):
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
                str(key)[:80]: limit_text(value)
                for key, value in row.items()
            })
    return filtered


# ═══════════════════════════════════════════════════════
#  Table normalization
# ═══════════════════════════════════════════════════════

def normalize_table_columns(field, submitted_cols):
    if not isinstance(submitted_cols, list):
        raise ValueError('列定义必须是数组')
    if len(submitted_cols) > MAX_TABLE_COLUMNS:
        raise ValueError(f'列数不能超过 {MAX_TABLE_COLUMNS}')

    normalized = []
    existing = set()
    for idx, col in enumerate(submitted_cols):
        if not isinstance(col, dict):
            raise ValueError('列定义格式错误')
        label = limit_text(col.get('label') or f'列{idx + 1}', 80).strip() or f'列{idx + 1}'
        key = str(col.get('key') or '').strip()
        if not re.fullmatch(r'[\w一-鿿]{1,40}', key) or key in existing:
            key = safe_col_key(label, idx, existing)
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
            decimal_places = bounded_decimal_places(col.get('decimal_places', 2))
        normalized_col = {
            'key': key,
            'label': label,
            'field_type': field_type,
            'formula': formula if field_type == 'calculated' else '',
            'default_value': '' if field_type == 'calculated' else limit_text(col.get('default_value'), 2000),
        }
        if field_type == 'calculated':
            normalized_col['decimal_places'] = decimal_places
        normalized.append(normalized_col)

    if not normalized:
        raise ValueError('列定义不能为空')
    return normalized


def apply_submitted_table_columns(fields, form):
    errors = []
    for i, field in enumerate(fields):
        if field.get('field_type') != 'table':
            continue
        fid = field.get('id', i)
        cols_raw = form.get(f'table_cols_{fid}')
        if not cols_raw and fid != i:
            cols_raw = form.get(f'table_cols_{i}')
        if not cols_raw:
            continue
        try:
            submitted_cols = json.loads(cols_raw)
        except (json.JSONDecodeError, TypeError):
            errors.append(f'{field.get("label", field.get("key"))} 的列定义格式错误')
            continue
        try:
            field['columns'] = normalize_table_columns(field, submitted_cols)
        except (ValueError, field_eval.FormulaError) as e:
            errors.append(f'{field.get("label", field.get("key"))} 的列定义无效：{e}')
    return errors


def parse_submitted_field_values(fields, form):
    field_values = {}
    input_errors = []
    for i, field in enumerate(fields):
        key = field['key']
        fid = field.get('id', i)
        raw_val = form.get(f'field_{fid}')
        if raw_val is None and fid != i:
            raw_val = form.get(f'field_{i}')
        raw_val = (raw_val or '').strip()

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
                rows_data = filter_table_rows(field, rows_data)
            except ValueError as e:
                input_errors.append(str(e))
                rows_data = []
            field_values[key] = rows_data
        else:
            field_values[key] = limit_text(raw_val)
    return field_values, input_errors


# ═══════════════════════════════════════════════════════
#  Contract generation helpers
# ═══════════════════════════════════════════════════════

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
            parsed = parse_number(raw)
            if parsed is not None:
                return parsed
        elif date_value:
            parsed = normalize_date(raw)
            if parsed:
                return parsed
        elif str(raw).strip():
            return str(raw).strip()
    return None


def infer_contract_summary(tpl, fields, field_values):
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


def create_ledger_record(tpl, fields, field_values, output_path):
    summary = infer_contract_summary(tpl, fields, field_values)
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
        get_logger().error('Payment extraction failed for %s', output_path, exc_info=True)
    return contract_id


def docx_write_order(fields):
    ordered = field_eval.sort_fields_by_dependency(fields)
    fixed_fields = [field for field in ordered if field.get('field_type') != 'table']
    table_fields = [field for field in ordered if field.get('field_type') == 'table']
    return fixed_fields + table_fields


# ═══════════════════════════════════════════════════════
#  Batch helpers
# ═══════════════════════════════════════════════════════

def counterparty_batch_keys(fields, submitted_key=''):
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


# ═══════════════════════════════════════════════════════
#  Date helpers
# ═══════════════════════════════════════════════════════

def next_month_range(today=None):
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


# ═══════════════════════════════════════════════════════
#  Payment plan helpers
# ═══════════════════════════════════════════════════════

def has_payment_content(row):
    return any(str(row.get(key) or '').strip() for key in [
        'phase_name', 'trigger_event', 'due_date', 'ratio', 'due_amount',
        'condition_text', 'source_text', 'remark'
    ])


def can_bulk_confirm_payment(plan):
    if (plan.get('confidence') or 'low') == 'low':
        return False
    if plan.get('due_amount') is None and plan.get('ratio') is None:
        return False
    trigger_event = str(plan.get('trigger_event') or '').strip()
    if not plan.get('due_date') and trigger_event in ('', '其他'):
        return False
    return True


# ═══════════════════════════════════════════════════════
#  Autostart helpers (Windows only)
# ═══════════════════════════════════════════════════════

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


def _legacy_startup_launcher_paths():
    folder = _startup_folder()
    return [os.path.join(folder, name) for name in AUTOSTART_LEGACY_LAUNCHER_NAMES]


def _vbs_escape(value):
    return str(value).replace('"', '""')


def _autostart_command_line():
    exe, args = _autostart_launch_parts()
    return f'"{exe}" {args}'.strip()


def _startup_launcher_matches(path):
    try:
        with open(path, 'r', encoding='utf-16') as f:
            content = f.read()
    except Exception:
        return False
    command = _autostart_command_line()
    return command in content or _vbs_escape(command) in content


def _write_startup_launcher():
    folder = _startup_folder()
    os.makedirs(folder, exist_ok=True)
    _remove_legacy_startup_launchers()
    path = _startup_launcher_path()
    command = _autostart_command_line()
    content = (
        f"' Command: {command}\n"
        'Set shell = CreateObject("WScript.Shell")\n'
        f'shell.CurrentDirectory = "{_vbs_escape(BASE_DIR)}"\n'
        f'shell.Run "{_vbs_escape(command)}", 0, False\n'
    )
    with open(path, 'w', encoding='utf-16') as f:
        f.write(content)
    return path


def _remove_legacy_startup_launchers():
    removed = False
    for path in _legacy_startup_launcher_paths():
        if os.path.exists(path):
            os.remove(path)
            removed = True
    return removed


def _remove_startup_launcher():
    removed = False
    for path in [_startup_launcher_path(), *_legacy_startup_launcher_paths()]:
        if os.path.exists(path):
            os.remove(path)
            removed = True
    return removed


_autostart_cache = None
_autostart_cache_time = 0


def autostart_status():
    global _autostart_cache, _autostart_cache_time
    now = _time.time()
    if _autostart_cache is not None and (now - _autostart_cache_time) < 300:
        return _autostart_cache

    if os.name != 'nt':
        _autostart_cache = {
            'supported': False,
            'enabled': False,
            'source': 'none',
            'description': '当前系统不支持此功能',
            'message': '当前系统不支持此功能',
        }
        _autostart_cache_time = now
        return _autostart_cache

    startup_path = ''
    startup_enabled = False
    startup_valid = False
    startup_error = ''
    try:
        startup_path = _startup_launcher_path()
        for candidate in [startup_path, *_legacy_startup_launcher_paths()]:
            if os.path.isfile(candidate):
                startup_path = candidate
                startup_enabled = True
                startup_valid = _startup_launcher_matches(candidate)
                break
    except Exception as e:
        startup_error = str(e)
    script = (
        f"$task = Get-ScheduledTask -TaskName {_ps_quote(AUTOSTART_TASK_NAME)} -ErrorAction SilentlyContinue; "
        "if ($task) { Write-Output $task.State }"
    )
    task_state = ''
    task_enabled = False
    task_error = ''
    try:
        result = _run_powershell(script)
    except Exception as e:
        task_error = f'无法读取计划任务状态：{e}'
        result = None
    if result is not None:
        if result.returncode == 0:
            task_state = result.stdout.strip().splitlines()[0] if result.stdout.strip() else ''
            task_enabled = task_state.lower() in {'ready', 'running'}
        else:
            task_error = result.stderr.strip() or result.stdout.strip()

    enabled_sources = []
    if task_enabled:
        enabled_sources.append('计划任务')
    if startup_enabled and startup_valid:
        enabled_sources.append('启动文件夹')
    if enabled_sources:
        description = '、'.join(enabled_sources) + '已启用'
    elif task_state:
        description = f'计划任务状态为 {task_state}'
    elif startup_enabled:
        description = '启动文件夹脚本存在但路径已失效'
    else:
        description = '未开启'
    _autostart_cache = {
        'supported': True,
        'enabled': bool(enabled_sources),
        'source': '+'.join(enabled_sources) or 'none',
        'description': description,
        'startup_enabled': startup_enabled,
        'startup_valid': startup_valid,
        'startup_path': startup_path,
        'task_enabled': task_enabled,
        'task_state': task_state,
        'message': task_error or startup_error,
    }
    _autostart_cache_time = now
    return _autostart_cache


def enable_autostart():
    global _autostart_cache, _autostart_cache_time
    _autostart_cache = None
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
        _remove_legacy_startup_launchers()
        return 'task'
    _write_startup_launcher()
    return 'startup'


def disable_autostart():
    global _autostart_cache, _autostart_cache_time
    _autostart_cache = None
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
