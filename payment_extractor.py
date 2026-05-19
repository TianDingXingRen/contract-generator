"""Rule based payment clause extraction.

The extractor intentionally produces editable draft rows. It is conservative:
clear dates and percentages are used when present, fuzzy clauses stay pending
with their original text preserved for manual review.
"""

import re
from datetime import datetime, timedelta

from docx import Document


PAYMENT_KEYWORDS = (
    '付款', '支付', '付清', '结算', '预付款', '定金', '尾款', '余款',
    '质保金', '保证金', '货款', '价款', '款项', '验收', '发票',
    '开票', '货到', '到货',
)
STRONG_PAYMENT_KEYWORDS = (
    '付款', '支付', '付清', '结算', '预付款', '定金', '尾款', '余款',
    '质保金', '保证金', '货款', '价款', '款项',
)
PAYMENT_ACTION_KEYWORDS = (
    '付款', '支付', '付清', '结算', '预付款', '预付', '定金', '尾款',
    '余款', '质保金', '保证金', '一次总付', '分期支付',
)
TRIGGER_ONLY_KEYWORDS = ('验收', '发票', '开票', '货到', '到货')
PLANISH_NO_MONEY_KEYWORDS = (
    '一次总付', '分期支付', '预付款', '尾款', '余款', '质保金',
    '付款期限', '结算方式',
)
EXCLUDE_PAYMENT_KEYWORDS = (
    '不得', '报销', '赔偿', '违约金', '罚金', '滞纳金', '责任方',
)
PRICE_SUMMARY_KEYWORDS = (
    '合同总价款', '合同款项', '订购', '不含税金额', '税额',
    '增值税', '税率', '含税', '大写', '小写',
)

EVENT_LABELS = {
    'contract_signed': '合同签订',
    'effective': '合同生效',
    'invoice_received': '收到发票',
    'arrival': '到货',
    'shipment': '发货',
    'delivery': '交付',
    'acceptance': '验收合格',
    'warranty_end': '质保期满',
    'fixed_date': '固定日期',
    'other': '其他',
}


def extract_docx_text(path):
    doc = Document(path)
    parts = []
    for para in doc.paragraphs:
        text = (para.text or '').strip()
        if text:
            parts.append(text)
    for table in doc.tables:
        for row in table.rows:
            cells = []
            for cell in row.cells:
                value = ''.join(p.text or '' for p in cell.paragraphs).strip()
                if value:
                    cells.append(value)
            if cells:
                parts.append(' | '.join(cells))
    return '\n'.join(parts)


def extract_payment_plans(text, contract_amount=None, sign_date=''):
    snippets = _payment_snippets(text or '')
    plans = []
    for snippet in snippets:
        for segment in _split_segments(snippet):
            plans.extend(_parse_segment(segment, contract_amount, sign_date))

    deduped = []
    seen = set()
    for plan in plans:
        key = (
            plan.get('phase_name'),
            plan.get('ratio'),
            plan.get('due_amount'),
            plan.get('due_date'),
            plan.get('source_text'),
        )
        if key in seen:
            continue
        seen.add(key)
        deduped.append(plan)
    return _trim_plans(deduped, contract_amount)[:30]


def _payment_snippets(text):
    normalized = re.sub(r'\s+', ' ', text)
    rough = re.split(r'[。；;\n\r]+', normalized)
    snippets = []
    for chunk in rough:
        chunk = chunk.strip()
        if len(chunk) < 4:
            continue
        if _is_candidate_clause(chunk):
            snippets.append(chunk)
    return snippets


def _split_segments(snippet):
    parts = [p.strip() for p in re.split(r'[；;。]+', snippet) if p.strip()]
    useful = []
    for part in parts:
        if _is_candidate_clause(part):
            useful.append(part)
    return useful or [snippet]


def _is_candidate_clause(text):
    if any(k in text for k in EXCLUDE_PAYMENT_KEYWORDS):
        return False
    if _looks_like_price_summary(text):
        return False
    has_money = bool(_extract_ratios(text) or _extract_amounts(text))
    has_action = any(k in text for k in PAYMENT_ACTION_KEYWORDS)
    has_strong = any(k in text for k in STRONG_PAYMENT_KEYWORDS)
    has_trigger = any(k in text for k in TRIGGER_ONLY_KEYWORDS)
    has_planish = any(k in text for k in PLANISH_NO_MONEY_KEYWORDS)
    if has_money and (has_action or (has_strong and has_trigger)):
        return True
    if has_planish:
        return True
    if has_action and has_trigger:
        return True
    return False


def _looks_like_price_summary(text):
    has_price_summary = any(k in text for k in PRICE_SUMMARY_KEYWORDS)
    if not has_price_summary:
        return False
    has_action = any(k in text for k in PAYMENT_ACTION_KEYWORDS)
    if has_action:
        return False
    return bool(_extract_amounts(text) or _extract_ratios(text))


def _parse_segment(segment, contract_amount, sign_date):
    ratios = _extract_ratios(segment)
    amounts = _extract_amounts(segment)
    explicit_date = _extract_date(segment, sign_date)
    trigger_event = _detect_event(segment, explicit_date)
    trigger_days = _extract_days(segment)
    due_date = explicit_date
    if not due_date and sign_date and trigger_event in ('contract_signed', 'effective'):
        due_date = _add_days(sign_date, trigger_days or 0)

    plans = []
    if ratios:
        for idx, ratio in enumerate(ratios):
            amount = None
            if contract_amount is not None:
                amount = round(float(contract_amount) * ratio / 100, 2)
            plans.append(
                _make_plan(
                    segment=segment,
                    phase_name=_phase_name(segment, idx),
                    trigger_event=trigger_event,
                    trigger_days=trigger_days,
                    due_date=due_date,
                    ratio=ratio,
                    due_amount=amount,
                    confidence=_confidence(segment, ratio, amount, due_date, trigger_event),
                )
            )
    elif amounts:
        for idx, amount in enumerate(amounts):
            plans.append(
                _make_plan(
                    segment=segment,
                    phase_name=_phase_name(segment, idx),
                    trigger_event=trigger_event,
                    trigger_days=trigger_days,
                    due_date=due_date,
                    ratio=None,
                    due_amount=amount,
                    confidence=_confidence(segment, None, amount, due_date, trigger_event),
                )
            )
    else:
        plans.append(
            _make_plan(
                segment=segment,
                phase_name=_phase_name(segment, 0),
                trigger_event=trigger_event,
                trigger_days=trigger_days,
                due_date=due_date,
                ratio=None,
                due_amount=None,
                confidence='low',
            )
        )
    return plans


def _make_plan(segment, phase_name, trigger_event, trigger_days, due_date, ratio, due_amount, confidence):
    payment_type = 'fixed_date' if due_date and trigger_event == 'fixed_date' else 'conditional'
    return {
        'phase_name': phase_name,
        'payment_type': payment_type,
        'trigger_event': EVENT_LABELS.get(trigger_event, '其他'),
        'trigger_days': trigger_days,
        'due_date': due_date,
        'ratio': ratio,
        'due_amount': due_amount,
        'paid_amount': 0,
        'condition_text': segment,
        'source_text': segment,
        'confidence': confidence,
        'confirm_status': 'pending',
        'payment_status': 'unpaid',
    }


def _extract_ratios(text):
    ratios = []
    for m in re.finditer(r'(\d+(?:\.\d+)?)\s*%', text):
        context = text[max(0, m.start() - 8):min(len(text), m.end() + 8)]
        if any(k in context for k in ('增值税', '税率', '税额')):
            continue
        ratios.append(float(m.group(1)))
    for m in re.finditer(r'百分之([零一二三四五六七八九十百两\d.]+)', text):
        parsed = _parse_cn_number(m.group(1))
        if parsed is not None:
            ratios.append(float(parsed))
    return ratios


def _extract_amounts(text):
    amounts = []
    pattern = r'(?:人民币|RMB|￥)?\s*([0-9][0-9,]*(?:\.\d+)?)\s*(万元|元)'
    for m in re.finditer(pattern, text, re.I):
        value = float(m.group(1).replace(',', ''))
        if m.group(2) == '万元':
            value *= 10000
        amounts.append(round(value, 2))
    return amounts


def _extract_days(text):
    m = re.search(r'(\d+)\s*(?:个)?(?:工作日|日|天)\s*内?', text)
    if m:
        return int(m.group(1))
    return None


def _extract_date(text, sign_date=''):
    patterns = [
        r'(20\d{2})[年/-](\d{1,2})[月/-](\d{1,2})日?',
        r'(\d{1,2})月(\d{1,2})日',
    ]
    for pattern in patterns:
        m = re.search(pattern, text)
        if not m:
            continue
        if len(m.groups()) == 3:
            year, month, day = m.groups()
        else:
            year = (sign_date or '')[:4] or str(datetime.now().year)
            month, day = m.groups()
        try:
            return datetime(int(year), int(month), int(day)).strftime('%Y-%m-%d')
        except ValueError:
            return ''
    return ''


def _trim_plans(plans, contract_amount):
    cleaned = []
    for plan in plans:
        amount = plan.get('due_amount')
        ratio = plan.get('ratio')
        source = plan.get('source_text') or ''
        if amount is None and ratio is None and not any(k in source for k in PAYMENT_ACTION_KEYWORDS):
            continue
        if _looks_like_price_summary(source):
            continue
        cleaned.append(plan)

    try:
        contract_total = float(contract_amount) if contract_amount is not None else None
    except (TypeError, ValueError):
        contract_total = None
    if not contract_total:
        return cleaned

    def score(plan):
        source = plan.get('source_text') or ''
        value = 0
        if plan.get('due_date'):
            value += 4
        if plan.get('trigger_event') not in ('其他', '', None):
            value += 2
        if plan.get('ratio') is not None:
            value += 2
        if any(k in source for k in ('第', '笔', '期', '分期', '尾款', '预付款', '质保金')):
            value += 2
        if plan.get('confidence') == 'high':
            value += 2
        elif plan.get('confidence') == 'medium':
            value += 1
        return value

    amount_plans = [p for p in cleaned if p.get('due_amount') is not None]
    total_due = sum(float(p.get('due_amount') or 0) for p in amount_plans)
    if total_due <= contract_total * 1.05:
        return cleaned

    selected = []
    running = 0
    for plan in sorted(cleaned, key=score, reverse=True):
        amount = float(plan.get('due_amount') or 0)
        if amount and running + amount > contract_total * 1.05:
            continue
        selected.append(plan)
        running += amount
    selected.sort(key=lambda p: (p.get('due_date') or '9999-12-31', p.get('id') or 0))
    return selected


def _detect_event(text, explicit_date=''):
    if explicit_date:
        return 'fixed_date'
    if '签订' in text:
        return 'contract_signed'
    if '生效' in text:
        return 'effective'
    if '发票' in text or '开票' in text:
        return 'invoice_received'
    if '验收' in text:
        return 'acceptance'
    if '货到' in text or '到货' in text:
        return 'arrival'
    if '发货' in text:
        return 'shipment'
    if '交付' in text:
        return 'delivery'
    if '质保' in text:
        return 'warranty_end'
    return 'other'


def _phase_name(text, index):
    if '预付款' in text or '预付' in text or '定金' in text:
        return '预付款'
    if '到货' in text or '货到' in text:
        return '到货款'
    if '验收' in text:
        return '验收款'
    if '质保' in text:
        return '质保金'
    if '尾款' in text or '余款' in text:
        return '尾款'
    if '进度' in text:
        return '进度款'
    if index:
        return f'第{index + 1}期款'
    return '付款'


def _confidence(text, ratio, amount, due_date, trigger_event):
    has_money = ratio is not None or amount is not None
    has_condition = trigger_event not in ('other', '') or bool(due_date)
    if has_money and has_condition:
        return 'high'
    if has_money:
        return 'medium'
    if any(k in text for k in ('付款', '支付', '结算')):
        return 'low'
    return 'low'


def _add_days(date_text, days):
    try:
        base = datetime.strptime(date_text[:10], '%Y-%m-%d')
        return (base + timedelta(days=int(days or 0))).strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        return ''


def _parse_cn_number(text):
    if re.fullmatch(r'\d+(?:\.\d+)?', text):
        return float(text)
    digit_map = {
        '零': 0, '一': 1, '二': 2, '两': 2, '三': 3, '四': 4,
        '五': 5, '六': 6, '七': 7, '八': 8, '九': 9,
    }
    if text == '十':
        return 10
    if '十' in text:
        left, _, right = text.partition('十')
        tens = digit_map.get(left, 1) if left else 1
        ones = digit_map.get(right, 0) if right else 0
        return tens * 10 + ones
    total = 0
    for ch in text:
        if ch not in digit_map:
            return None
        total = total * 10 + digit_map[ch]
    return total
