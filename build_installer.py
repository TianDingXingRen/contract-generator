# -*- coding: utf-8 -*-
"""Build the online installer zip for the contract management tool."""

import json
import shutil
import zipfile
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DIST = ROOT / 'dist'
ASSETS = ROOT / 'installer_assets'

APP_FILES = [
    'app.py',
    'docx_builder.py',
    'field_eval.py',
    'ledger_store.py',
    'payment_extractor.py',
    'pdf_exporter.py',
    'template_def.py',
    'xlsx_exporter.py',
    'requirements.txt',
    'setup_autostart.ps1',
    'setup_autostart_remove.ps1',
]

TEMPLATE_INCLUDE = set()  # include all templates


def copy_file(src, dst):
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def copy_tree(src, dst):
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)


def valid_templates():
    result = []
    for path in sorted((ROOT / 'templates').glob('*.contract-template')):
        if TEMPLATE_INCLUDE and path.name not in TEMPLATE_INCLUDE:
            continue
        try:
            with path.open('r', encoding='utf-8') as f:
                data = json.load(f)
            result.append((path, data))
        except Exception:
            print(f'SKIP invalid template: {path.name}')
    return result


def zip_dir(src_dir, zip_path):
    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        for path in src_dir.rglob('*'):
            if path.is_file():
                zf.write(path, path.relative_to(src_dir))


def main():
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    stage = DIST / f'ContractLedgerTool_OnlineInstaller_{stamp}'
    app_dir = stage / 'app'
    zip_path = stage.with_suffix('.zip')

    stage.mkdir(parents=True, exist_ok=True)
    app_dir.mkdir(parents=True, exist_ok=True)

    copy_tree(ASSETS, stage)

    for name in APP_FILES:
        copy_file(ROOT / name, app_dir / name)
    copy_tree(ROOT / 'static', app_dir / 'static')

    templates_dir = app_dir / 'templates'
    uploads_dir = app_dir / 'uploads'
    templates_dir.mkdir(parents=True, exist_ok=True)
    uploads_dir.mkdir(parents=True, exist_ok=True)

    for html_template in sorted((ROOT / 'templates').glob('*.html')):
        copy_file(html_template, templates_dir / html_template.name)

    copied_uploads = set()
    copied_templates = []
    for template_path, data in valid_templates():
        copy_file(template_path, templates_dir / template_path.name)
        copied_templates.append(template_path.name)
        src_docx = data.get('source_docx')
        if src_docx and src_docx not in copied_uploads:
            src = ROOT / 'uploads' / src_docx
            if src.exists():
                copy_file(src, uploads_dir / src_docx)
                copied_uploads.add(src_docx)

    zip_dir(stage, zip_path)

    manifest = {
        'zip': str(zip_path),
        'stage': str(stage),
        'size_mb': round(zip_path.stat().st_size / 1024 / 1024, 2),
        'templates': copied_templates,
        'uploads': sorted(copied_uploads),
    }
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
