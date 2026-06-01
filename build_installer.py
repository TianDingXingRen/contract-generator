# -*- coding: utf-8 -*-
"""Build the online installer zip and single-file EXE."""

import json
import shutil
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DIST = ROOT / 'dist'
ASSETS = ROOT / 'installer_assets'
INSTALLER_EXE_NAME = 'ContractLedgerTool_OnlineInstaller'

APP_FILES = [
    'app.py',
    'config.py',
    'docx_builder.py',
    'field_eval.py',
    'ledger_store.py',
    'payment_extractor.py',
    'pdf_exporter.py',
    'template_def.py',
    'xlsx_exporter.py',
    'requirements.txt',
    'README.md',
    'setup_autostart.ps1',
    'setup_autostart_remove.ps1',
]

# 自启动运行时需要的脚本（位于 installer_assets/，需复制到 app 目录）
LAUNCHER_SCRIPTS = ['start.ps1', 'stop.ps1']

APP_DIRS = [
    'routes',
    'utils',
]

TEMPLATE_INCLUDE = set()  # include all templates


def copy_file(src, dst):
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def copy_tree(src, dst):
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst, ignore=shutil.ignore_patterns('__pycache__', '*.pyc', '*.pyo'))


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


def write_bootstrap(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        r'''# -*- coding: utf-8 -*-
"""PyInstaller bootstrapper for the online installer payload."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def _payload_root() -> Path:
    base = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent))
    package = base / 'installer_package'
    candidates = [package]
    if package.exists():
        candidates.extend(p for p in package.iterdir() if p.is_dir())
    candidates.append(base)
    for candidate in candidates:
        if (candidate / 'install.ps1').is_file() and (candidate / 'app' / 'app.py').is_file():
            return candidate
    raise FileNotFoundError('安装包内容不完整：未找到 install.ps1 或 app\\app.py')


def main() -> int:
    try:
        payload = _payload_root()
        script = payload / 'install.ps1'
        cmd = [
            'powershell',
            '-NoProfile',
            '-ExecutionPolicy',
            'Bypass',
            '-File',
            str(script),
            *sys.argv[1:],
        ]
        return subprocess.run(cmd, cwd=str(payload)).returncode
    except Exception as exc:
        print(f'安装器启动失败：{exc}')
        try:
            input('按 Enter 退出...')
        except Exception:
            pass
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
''',
        encoding='utf-8',
    )


def build_installer_exe(stage):
    bootstrap = ROOT / 'build' / 'online_installer_bootstrap.py'
    write_bootstrap(bootstrap)

    dist_path = DIST / 'installer_exe'
    work_path = ROOT / 'build' / 'installer_pyinstaller'
    spec_path = ROOT / 'build' / 'installer_spec'
    dist_path.mkdir(parents=True, exist_ok=True)
    work_path.mkdir(parents=True, exist_ok=True)
    spec_path.mkdir(parents=True, exist_ok=True)

    cmd = [
        sys.executable, '-m', 'PyInstaller',
        '--noconfirm',
        '--clean',
        '--onefile',
        '--console',
        '--name', INSTALLER_EXE_NAME,
        '--distpath', str(dist_path),
        '--workpath', str(work_path),
        '--specpath', str(spec_path),
        '--add-data', f'{stage};installer_package',
        str(bootstrap),
    ]
    print(' '.join(cmd))
    subprocess.check_call(cmd, cwd=str(ROOT))
    return dist_path / f'{INSTALLER_EXE_NAME}.exe'


def main():
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    stage = DIST / f'ContractLedgerTool_OnlineInstaller_{stamp}'
    app_dir = stage / 'app'
    zip_path = stage.with_suffix('.zip')

    if stage.exists():
        shutil.rmtree(stage)
    stage.mkdir(parents=True, exist_ok=True)
    app_dir.mkdir(parents=True, exist_ok=True)

    copy_tree(ASSETS, stage)

    for name in APP_FILES:
        copy_file(ROOT / name, app_dir / name)
    for name in APP_DIRS:
        copy_tree(ROOT / name, app_dir / name)
    copy_tree(ROOT / 'static', app_dir / 'static')

    # 复制自启动脚本到 app 目录（从 installer_assets/ 源）
    for script in LAUNCHER_SCRIPTS:
        src = ASSETS / script
        if src.is_file():
            copy_file(src, app_dir / script)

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
    exe_path = build_installer_exe(stage)

    manifest = {
        'zip': str(zip_path),
        'exe': str(exe_path),
        'stage': str(stage),
        'size_mb': round(zip_path.stat().st_size / 1024 / 1024, 2),
        'exe_size_mb': round(exe_path.stat().st_size / 1024 / 1024, 2),
        'templates': copied_templates,
        'uploads': sorted(copied_uploads),
    }
    print(json.dumps(manifest, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
