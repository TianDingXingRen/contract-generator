"""合同模板制作与生成工具 - Flask Web 应用"""

import os
import sys
import shutil
import uuid
import time
import signal
import argparse
import threading
import webbrowser

from collections import defaultdict

from flask import Flask, render_template, request, session, abort, jsonify

import template_def
import ledger_store
from utils import helpers
from utils.security import hmac_compare
from utils.logger import setup_logging, get_logger
from utils.errors import wants_json, api_error
from config import config as app_config

# ── Path resolution ──


def _runtime_base_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _resource_base_dir():
    return getattr(sys, '_MEIPASS', BASE_DIR)


BASE_DIR = _runtime_base_dir()
RESOURCE_DIR = _resource_base_dir()

# ── Directory setup ──

UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'output')
SESSION_FOLDER = os.path.join(BASE_DIR, 'sessions')
template_def.TEMPLATES_DIR = os.path.join(BASE_DIR, 'templates')
ledger_store.DATA_DIR = os.path.join(BASE_DIR, 'data')
ledger_store.DB_PATH = os.path.join(ledger_store.DATA_DIR, 'contracts.db')
ledger_store.BACKUP_DIR = os.path.join(ledger_store.DATA_DIR, 'backups')

_runtime_initialized = False

# ── Secret key persistence ──


def _load_or_create_secret_key():
    env_key = os.environ.get('CONTRACT_TOOL_SECRET_KEY')
    if env_key:
        return env_key
    key_file = os.path.join(BASE_DIR, '.secret_key')
    if os.path.exists(key_file):
        with open(key_file, 'r', encoding='utf-8') as f:
            return f.read().strip()
    key = os.urandom(32).hex()
    with open(key_file, 'w', encoding='utf-8') as f:
        f.write(key)
    return key


# ── File cleanup ──

def _cleanup_old_files(max_age_days=7):
    """Remove files older than max_age_days from uploads/, output/, sessions/.
    Preserves output files that are referenced by ledger records."""
    now = time.time()
    cutoff = now - max_age_days * 86400

    preserved = set()
    try:
        for contract in ledger_store.list_contracts():
            path = contract.get('docx_path')
            if path:
                preserved.add(os.path.normpath(os.path.abspath(path)))
    except Exception:
        pass

    for folder, label in [
        (UPLOAD_FOLDER, 'uploads'),
        (OUTPUT_FOLDER, 'output'),
        (SESSION_FOLDER, 'sessions'),
    ]:
        try:
            for fname in os.listdir(folder):
                fpath = os.path.join(folder, fname)
                if not os.path.isfile(fpath):
                    continue
                if os.path.normpath(os.path.abspath(fpath)) in preserved:
                    continue
                if os.path.getmtime(fpath) < cutoff:
                    os.remove(fpath)
                    get_logger().info('Cleaned old %s file: %s', label, fname)
        except Exception:
            pass

def init_runtime(run_maintenance=True):
    """Initialize writable paths, logging, database, and packaged assets once."""
    global _runtime_initialized
    if _runtime_initialized:
        return

    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    os.makedirs(SESSION_FOLDER, exist_ok=True)
    os.makedirs(template_def.TEMPLATES_DIR, exist_ok=True)

    helpers.UPLOAD_FOLDER = UPLOAD_FOLDER
    helpers.OUTPUT_FOLDER = OUTPUT_FOLDER
    helpers.SESSION_FOLDER = SESSION_FOLDER
    helpers.BASE_DIR = BASE_DIR

    level = getattr(__import__('logging'), app_config.LOG_LEVEL.upper(), 20)
    setup_logging(os.path.join(BASE_DIR, 'logs'), level=level)

    ledger_store.init_db()
    ledger_store.run_migrations()
    if run_maintenance:
        ledger_store.backup_database()
        _cleanup_old_files(max_age_days=app_config.CLEANUP_DAYS)
    _seed_packaged_assets()
    _runtime_initialized = True

# ── Rate limiting ──

_rate_limit_store = defaultdict(list)


def _check_rate_limit():
    """Simple in-memory rate limiter. Returns (allowed, retry_after_seconds)."""
    path = request.path
    max_req, window = app_config.RATE_LIMITS.get(path, app_config.RATE_LIMIT_DEFAULT)
    ip = request.remote_addr or '127.0.0.1'
    key = f'{ip}:{path}'
    now = time.time()
    timestamps = _rate_limit_store[key]
    timestamps[:] = [t for t in timestamps if t > now - window]
    if len(timestamps) >= max_req:
        retry = int(timestamps[0] + window - now) + 1
        return False, retry
    timestamps.append(now)
    return True, 0


# ── App factory ──


def create_app():
    init_runtime()
    app = Flask(
        __name__,
        template_folder=os.path.join(RESOURCE_DIR, 'templates'),
        static_folder=os.path.join(RESOURCE_DIR, 'static'),
    )
    app.secret_key = _load_or_create_secret_key()
    app.config['SESSION_COOKIE_SAMESITE'] = 'Strict'
    app.config['MAX_CONTENT_LENGTH'] = app_config.MAX_CONTENT_LENGTH_MB * 1024 * 1024

    # ── CSRF + rate limit ──
    @app.before_request
    def _protect_post_requests():
        if request.method in {'POST', 'PUT', 'PATCH', 'DELETE'}:
            expected = session.get('_csrf_token')
            provided = request.form.get('csrf_token') or request.headers.get('X-CSRF-Token')
            if not expected or not provided or not hmac_compare(expected, provided):
                abort(400, description='CSRF token missing or invalid')
            allowed, retry = _check_rate_limit()
            if not allowed:
                if wants_json():
                    return api_error('请求过于频繁，请稍后再试', 429)
                abort(429, description=f'请求过于频繁，请 {retry} 秒后再试')
        return None

    # ── Template globals ──
    @app.context_processor
    def inject_label_maps():
        return {
            'contract_status_labels': helpers.CONTRACT_STATUS_LABELS,
            'confirm_status_labels': helpers.CONFIRM_STATUS_LABELS,
            'payment_status_labels': helpers.PAYMENT_STATUS_LABELS,
            'confidence_labels': helpers.CONFIDENCE_LABELS,
            'csrf_token': _csrf_token,
        }

    # ── Register routes ──
    from routes import register_all
    register_all(app)

    # ── Global error handlers ──

    @app.errorhandler(400)
    def handle_400(e):
        msg = getattr(e, 'description', None) or '请求参数无效'
        if wants_json():
            return api_error(str(msg), 400)
        return render_template('error.html', code=400, message=str(msg)), 400

    @app.errorhandler(404)
    def handle_404(e):
        msg = getattr(e, 'description', None) or '页面未找到'
        if wants_json():
            return api_error(str(msg), 404)
        return render_template('error.html', code=404, message=str(msg)), 404

    @app.errorhandler(429)
    def handle_429(e):
        msg = getattr(e, 'description', None) or '请求过于频繁'
        if wants_json():
            return api_error(str(msg), 429)
        return render_template('error.html', code=429, message=str(msg)), 429

    @app.errorhandler(500)
    def handle_500(e):
        get_logger().error('Internal server error: %s', e, exc_info=True)
        if wants_json():
            return api_error('服务器内部错误', 500)
        return render_template('error.html', code=500, message='服务器内部错误，请稍后再试'), 500

    @app.errorhandler(Exception)
    def handle_unhandled(e):
        get_logger().error('Unhandled exception: %s', e, exc_info=True)
        if wants_json():
            return api_error('服务器内部错误', 500)
        return render_template('error.html', code=500, message='服务器内部错误，请稍后再试'), 500

    return app


def _csrf_token():
    token = session.get('_csrf_token')
    if not token:
        token = uuid.uuid4().hex
        session['_csrf_token'] = token
    return token


def _seed_packaged_assets():
    """Copy bundled templates and uploads from resource dir to writable dir."""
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

# ── Create app instance ──
app = create_app()


def _shutdown():
    get_logger().info('Shutting down...')
    try:
        ledger_store.close_connections()
    except Exception:
        pass


def _signal_handler(signum, frame):
    _shutdown()
    sys.exit(0)


signal.signal(signal.SIGINT, _signal_handler)
signal.signal(signal.SIGTERM, _signal_handler)


def _open_browser_later(url):
    def opener():
        try:
            webbrowser.open(url)
        except Exception:
            pass
    threading.Timer(1.0, opener).start()


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--host', default=app_config.HOST)
    parser.add_argument('--port', default=app_config.PORT, type=int)
    parser.add_argument('--no-browser', action='store_true')
    args = parser.parse_args()
    if not args.no_browser:
        _open_browser_later(f'http://{args.host}:{args.port}/')
    try:
        app.run(debug=app_config.DEBUG, host=args.host, port=args.port)
    finally:
        _shutdown()
