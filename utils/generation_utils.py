"""合同生成工具：计算、台账入账、批量、付款辅助 —— 从 helpers.py 拆分"""

import os
from datetime import date, datetime, timedelta

from docx import Document

import docx_builder
import field_eval
import ledger_store
import payment_extractor
from utils.field_utils import to_calc_number, parse_number, normalize_date
from utils.logger import get_logger
from utils.security import (
    MAX_TABLE_COLUMNS, MAX_TABLE_ROWS, MAX_BATCH_CONTRACTS,
    MAX_PLAN_ROWS, MAX_COUNTERPARTY_LENGTH, limit_text,
)
from utils.constants import FieldType


# ═══════════════════════════════════════════════════════
#  Template source binding validation
# ═══════════════════════════════════════════════════════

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
#  Calculation helpers
# ═══════════════════════════════════════════════════════

def calc_context(fields, field_values):
    context = {}
    for field in fields:
        key = field.get('key')
        if not key or field.get('field_type') == FieldType.TABLE:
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
        if field.get('field_type') != FieldType.CALCULATED:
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
        if field.get('field_type') != FieldType.TABLE:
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
        contract_no = 'HT' + datetime.now().strftime('%Y%m%d%H%M%S%f')  # 含微秒防碰撞
    return {
        'contract_no': contract_no,
        'title': title or tpl.name or '未命名合同',
        'counterparty': limit_text(counterparty or '', MAX_COUNTERPARTY_LENGTH),
        'amount': amount,
        'sign_date': sign_date or '',
        'owner': owner or '',
        'status': 'draft',
        'template_name': tpl.name,
    }


def create_ledger_record(tpl, fields, field_values, output_path):
    """创建合同台账记录（合同 + 付款计划在同一事务中完成）。

    先提取付款计划文本（DOCX 读取在事务外完成），
    然后在单个数据库事务中创建合同记录和付款计划。
    """
    summary = infer_contract_summary(tpl, fields, field_values)
    # 付款计划提取在事务外完成（需要读取 DOCX 文件）
    try:
        doc_text = payment_extractor.extract_docx_text(output_path)
        plans = payment_extractor.extract_payment_plans(
            doc_text,
            contract_amount=summary.get('amount'),
            sign_date=summary.get('sign_date') or '',
        )
    except Exception:
        get_logger().error('Payment text extraction failed for %s', output_path, exc_info=True)
        plans = []
    # 合同创建与付款计划插入在同一事务中完成
    contract_id, plan_count = ledger_store.create_contract_with_plans(
        summary, field_values, output_path, plans,
    )
    if plan_count:
        get_logger().info('Created contract %d with %d payment plans', contract_id, plan_count)
    return contract_id


def docx_write_order(fields):
    ordered = field_eval.sort_fields_by_dependency(fields)
    fixed_fields = [field for field in ordered if field.get('field_type') != FieldType.TABLE]
    table_fields = [field for field in ordered if field.get('field_type') == FieldType.TABLE]
    return fixed_fields + table_fields


def generate_docx_document(tpl_data, fields, field_values, source_docx, output_path):
    """统一的合同文档生成逻辑 —— generate() 与 generate_batch() 共用。

    返回 (errors, output_path)，errors 为空列表表示成功。
    """
    errors = []
    if source_docx:
        if not os.path.exists(source_docx):
            errors.append('找不到模板源文件，文件可能已被清理')
            return errors, output_path
        doc = Document(source_docx)
        ordered_fields = docx_write_order(fields)
        for field in ordered_fields:
            ftype = field['field_type']
            key = field['key']
            location = field.get('location', {})
            if ftype == 'table':
                try:
                    docx_builder.apply_table_field(doc, field, field_values.get(key, []))
                except Exception as e:
                    errors.append(f'{field.get("label", key)} 写入失败：{e}')
                    get_logger().error('Table field write failed: %s', e, exc_info=True)
            else:
                try:
                    docx_builder.apply_text_field(doc, location, field_values.get(key, ''), field.get('label', ''), key)
                except Exception as e:
                    errors.append(f'{field.get("label", key)} 写入失败：{e}')
                    get_logger().error('Text field write failed: %s', e, exc_info=True)
        if not errors:
            try:
                doc.save(output_path)
            except Exception as e:
                errors.append(f'文档保存失败：{e}')
                get_logger().error('doc.save failed: %s', e, exc_info=True)
    else:
        docx_builder.generate_from_scratch(tpl_data, field_values, output_path)
    return errors, output_path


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
            if label is not None:
                for field in fields:
                    key = field.get('key')
                    if key and key != submitted_key and field.get('label') is not None and field.get('label') == label:
                        keys.append(key)
        return list(dict.fromkeys(keys))

    keywords = [
        '对方单位', '对方名称', '供应商', '供方', '卖方',
        '乙方单位名称', '乙方名称', '乙方', '对方', '客户名称', 'counterparty',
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
