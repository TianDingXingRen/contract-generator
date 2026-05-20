"""Convert .docx to .pdf using Word COM (Windows only).

Falls back gracefully if Word is not installed or COM is unavailable.
Follows the same COM pattern as doc_processor.py.
"""

import os
import subprocess
import sys
import time


_WINWORD_PATHS = [
    r'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE',
    r'C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE',
    r'C:\Program Files\Microsoft Office\root\Office15\WINWORD.EXE',
    r'C:\Program Files (x86)\Microsoft Office\root\Office15\WINWORD.EXE',
]


def _find_winword():
    for p in _WINWORD_PATHS:
        if os.path.isfile(p):
            return p
    return None


def _diagnose_com_error():
    """Provide specific diagnostics for COM failures."""
    messages = []
    winword = _find_winword()
    if not winword:
        messages.append('Microsoft Word 未安装或未在标准路径找到。')
    else:
        messages.append(f'Word 可执行文件: {winword}')
        # Try to detect Word bitness vs Python bitness
        python_bits = '64-bit' if sys.maxsize > 2**32 else '32-bit'
        messages.append(f'Python 架构: {python_bits}')

    messages.append('可能的原因：')
    messages.append('1. Office 即点即用(C2R)虚拟化环境阻止了 COM 启动。')
    messages.append('2. 尝试修复：打开 Word 一次以初始化 C2R 环境。')
    messages.append('3. 尝试以管理员身份运行本程序。')
    messages.append('4. 或安装 pywin32 (pip install pywin32)。')
    return '\n'.join(messages)


def convert_docx_to_pdf(docx_path, pdf_path=None):
    """Convert a .docx file to .pdf using Word COM.

    Returns the pdf_path on success, or raises RuntimeError with diagnostics.
    """
    if pdf_path is None:
        pdf_path = os.path.splitext(docx_path)[0] + '.pdf'

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)

    if not os.path.isfile(abs_docx):
        raise FileNotFoundError(f'源文件不存在: {abs_docx}')

    try:
        import pythoncom
        import win32com.client
    except ImportError:
        raise RuntimeError(
            'PDF 导出需要安装 pywin32 (pip install pywin32)\n' + _diagnose_com_error()
        )

    winword = _find_winword()
    if not winword:
        raise RuntimeError(
            '未检测到 Microsoft Word 安装。PDF 导出需要安装 Word 2013 或更高版本。'
        )

    pythoncom.CoInitialize()
    word = None
    last_error = None
    word_proc = None

    try:
        # Try multiple approaches to connect to Word COM
        for method_name, method in [
            ('Dispatch', lambda: win32com.client.Dispatch('Word.Application')),
            ('DispatchEx', lambda: win32com.client.DispatchEx('Word.Application')),
            ('GetActiveObject', lambda: win32com.client.GetActiveObject('Word.Application')),
        ]:
            try:
                word = method()
                break
            except Exception as e:
                last_error = e
                continue

        if word is None:
            try:
                word_proc = subprocess.Popen(
                    [winword, '/embedding', '/q'],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                time.sleep(5)
                for method_name, method in [
                    ('GetActiveObject after launch', lambda: win32com.client.GetActiveObject('Word.Application')),
                    ('Dispatch after launch', lambda: win32com.client.Dispatch('Word.Application')),
                    ('DispatchEx after launch', lambda: win32com.client.DispatchEx('Word.Application')),
                ]:
                    try:
                        word = method()
                        break
                    except Exception as e:
                        last_error = e
                        continue
            except Exception as e:
                last_error = e

        if word is None:
            raise RuntimeError(
                f'无法启动 Microsoft Word COM 服务。\n\n{_diagnose_com_error()}\n\n'
                f'最后错误: {last_error}'
            )

        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(abs_docx)
        try:
            doc.SaveAs2(abs_pdf, FileFormat=17)  # wdFormatPDF = 17
        finally:
            try:
                doc.Close()
            except Exception:
                pass
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        elif word_proc and word_proc.poll() is None:
            try:
                word_proc.terminate()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return pdf_path


def diagnose_environment() -> dict[str, str]:
    """Return diagnostic info about the PDF conversion environment."""
    info = {
        'platform': sys.platform,
        'python_bits': '64-bit' if sys.maxsize > 2**32 else '32-bit',
        'python_version': sys.version.split()[0],
    }
    winword = _find_winword()
    info['winword_found'] = str(winword) if winword else 'Not found'
    try:
        import pywin32
        info['pywin32'] = 'installed'
    except ImportError:
        info['pywin32'] = 'not installed'
    try:
        import pythoncom
        info['pythoncom'] = 'available'
    except ImportError:
        info['pythoncom'] = 'not available'
    info['winword_paths_checked'] = ', '.join(
        p for p in _WINWORD_PATHS if os.path.isfile(p)
    ) or '(none found)'
    return info
