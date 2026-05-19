"""Local storage for contract ledger and payment plans."""

import json
import os
import sqlite3
from datetime import datetime


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
DB_PATH = os.path.join(DATA_DIR, 'contracts.db')


def _now():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def get_conn():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS contracts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                contract_no TEXT,
                title TEXT NOT NULL,
                counterparty TEXT,
                amount REAL,
                sign_date TEXT,
                owner TEXT,
                status TEXT NOT NULL DEFAULT 'draft',
                template_name TEXT,
                docx_path TEXT,
                values_json TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS payment_plans (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                contract_id INTEGER NOT NULL,
                phase_name TEXT,
                payment_type TEXT NOT NULL DEFAULT 'conditional',
                trigger_event TEXT,
                trigger_days INTEGER,
                expected_trigger_date TEXT,
                due_date TEXT,
                ratio REAL,
                due_amount REAL,
                paid_amount REAL NOT NULL DEFAULT 0,
                paid_date TEXT,
                condition_text TEXT,
                source_text TEXT,
                confidence TEXT NOT NULL DEFAULT 'low',
                confirm_status TEXT NOT NULL DEFAULT 'pending',
                payment_status TEXT NOT NULL DEFAULT 'unpaid',
                remark TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(contract_id) REFERENCES contracts(id)
            );

            CREATE INDEX IF NOT EXISTS idx_contracts_created
                ON contracts(created_at DESC);
            CREATE INDEX IF NOT EXISTS idx_payment_contract
                ON payment_plans(contract_id);
            CREATE INDEX IF NOT EXISTS idx_payment_due
                ON payment_plans(confirm_status, payment_status, due_date);
            """
        )


def row_to_dict(row):
    return dict(row) if row is not None else None


def create_contract(summary, field_values, docx_path):
    now = _now()
    values_json = json.dumps(field_values or {}, ensure_ascii=False, default=str)
    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO contracts (
                contract_no, title, counterparty, amount, sign_date, owner,
                status, template_name, docx_path, values_json, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                summary.get('contract_no'),
                summary.get('title') or '未命名合同',
                summary.get('counterparty'),
                summary.get('amount'),
                summary.get('sign_date'),
                summary.get('owner'),
                summary.get('status') or 'draft',
                summary.get('template_name'),
                docx_path,
                values_json,
                now,
                now,
            ),
        )
        return cur.lastrowid


def update_contract(contract_id, data):
    allowed = ['contract_no', 'title', 'counterparty', 'amount', 'sign_date', 'owner', 'status']
    assignments = []
    values = []
    for key in allowed:
        if key in data:
            assignments.append(f'{key} = ?')
            values.append(data[key])
    if not assignments:
        return
    assignments.append('updated_at = ?')
    values.append(_now())
    values.append(contract_id)
    with get_conn() as conn:
        conn.execute(
            f"UPDATE contracts SET {', '.join(assignments)} WHERE id = ?",
            values,
        )


def get_contract(contract_id):
    with get_conn() as conn:
        row = conn.execute('SELECT * FROM contracts WHERE id = ?', (contract_id,)).fetchone()
    return row_to_dict(row)


def list_contracts(q='', status=''):
    sql = """
        SELECT c.*,
               COUNT(p.id) AS plan_count,
               SUM(CASE WHEN p.confirm_status = 'pending' THEN 1 ELSE 0 END) AS pending_count,
               SUM(CASE WHEN p.confirm_status = 'confirmed'
                         AND p.payment_status != 'paid' THEN 1 ELSE 0 END) AS payable_count
        FROM contracts c
        LEFT JOIN payment_plans p ON p.contract_id = c.id
    """
    clauses = []
    params = []
    if q:
        like = f'%{q}%'
        clauses.append(
            '(c.contract_no LIKE ? OR c.title LIKE ? OR c.counterparty LIKE ? OR c.owner LIKE ?)'
        )
        params.extend([like, like, like, like])
    if status:
        clauses.append('c.status = ?')
        params.append(status)
    if clauses:
        sql += ' WHERE ' + ' AND '.join(clauses)
    sql += ' GROUP BY c.id ORDER BY c.created_at DESC'
    with get_conn() as conn:
        rows = conn.execute(sql, params).fetchall()
    return [row_to_dict(r) for r in rows]


def insert_payment_plan(contract_id, plan):
    now = _now()
    with get_conn() as conn:
        cur = conn.execute(
            """
            INSERT INTO payment_plans (
                contract_id, phase_name, payment_type, trigger_event, trigger_days,
                expected_trigger_date, due_date, ratio, due_amount, paid_amount,
                paid_date, condition_text, source_text, confidence, confirm_status,
                payment_status, remark, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                contract_id,
                plan.get('phase_name'),
                plan.get('payment_type') or 'conditional',
                plan.get('trigger_event'),
                plan.get('trigger_days'),
                plan.get('expected_trigger_date'),
                plan.get('due_date'),
                plan.get('ratio'),
                plan.get('due_amount'),
                plan.get('paid_amount') or 0,
                plan.get('paid_date'),
                plan.get('condition_text'),
                plan.get('source_text'),
                plan.get('confidence') or 'low',
                plan.get('confirm_status') or 'pending',
                plan.get('payment_status') or 'unpaid',
                plan.get('remark'),
                now,
                now,
            ),
        )
        return cur.lastrowid


def insert_payment_plans(contract_id, plans):
    ids = []
    for plan in plans or []:
        ids.append(insert_payment_plan(contract_id, plan))
    return ids


def list_payment_plans(contract_id=None, confirm_status='', payment_status='', start_date='', end_date=''):
    sql = """
        SELECT p.*, c.contract_no, c.title AS contract_title, c.counterparty, c.owner,
               c.amount AS contract_amount
        FROM payment_plans p
        JOIN contracts c ON c.id = p.contract_id
    """
    clauses = []
    params = []
    if contract_id:
        clauses.append('p.contract_id = ?')
        params.append(contract_id)
    if confirm_status:
        clauses.append('p.confirm_status = ?')
        params.append(confirm_status)
    if payment_status:
        clauses.append('p.payment_status = ?')
        params.append(payment_status)
    if start_date:
        clauses.append('p.due_date >= ?')
        params.append(start_date)
    if end_date:
        clauses.append('p.due_date <= ?')
        params.append(end_date)
    if clauses:
        sql += ' WHERE ' + ' AND '.join(clauses)
    sql += ' ORDER BY COALESCE(p.due_date, "9999-12-31"), p.id'
    with get_conn() as conn:
        rows = conn.execute(sql, params).fetchall()
    return [row_to_dict(r) for r in rows]


def update_payment_plan(plan_id, data):
    allowed = [
        'phase_name', 'payment_type', 'trigger_event', 'trigger_days',
        'expected_trigger_date', 'due_date', 'ratio', 'due_amount',
        'paid_amount', 'paid_date', 'condition_text', 'source_text',
        'confidence', 'confirm_status', 'payment_status', 'remark',
    ]
    assignments = []
    values = []
    for key in allowed:
        if key in data:
            assignments.append(f'{key} = ?')
            values.append(data[key])
    if not assignments:
        return
    assignments.append('updated_at = ?')
    values.append(_now())
    values.append(plan_id)
    with get_conn() as conn:
        conn.execute(
            f"UPDATE payment_plans SET {', '.join(assignments)} WHERE id = ?",
            values,
        )


def delete_payment_plan(plan_id, contract_id=None):
    sql = 'DELETE FROM payment_plans WHERE id = ?'
    params = [plan_id]
    if contract_id is not None:
        sql += ' AND contract_id = ?'
        params.append(contract_id)
    with get_conn() as conn:
        conn.execute(sql, params)


def next_month_payment_plans(start_date, end_date):
    sql = """
        SELECT p.*, c.contract_no, c.title AS contract_title, c.counterparty, c.owner,
               c.amount AS contract_amount
        FROM payment_plans p
        JOIN contracts c ON c.id = p.contract_id
        WHERE p.confirm_status = 'confirmed'
          AND p.payment_status != 'paid'
          AND p.due_date >= ?
          AND p.due_date <= ?
        ORDER BY p.due_date, c.counterparty, c.contract_no, p.id
    """
    with get_conn() as conn:
        rows = conn.execute(sql, (start_date, end_date)).fetchall()
    return [row_to_dict(r) for r in rows]
