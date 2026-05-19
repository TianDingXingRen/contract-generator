"""Convert .docx to .pdf using Word COM (Windows only).

Falls back gracefully if Word is not installed.
Follows the same COM pattern as doc_processor.py.
"""

import os
import subprocess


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


def convert_docx_to_pdf(docx_path, pdf_path=None):
    """Convert a .docx file to .pdf using Word COM.

    Returns the pdf_path on success, or raises RuntimeError.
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
            'PDF 导出需要安装 pywin32 (pip install pywin32)'
        )

    winword = _find_winword()
    if not winword:
        raise RuntimeError(
            '未检测到 Microsoft Word 安装。PDF 导出需要安装 Word 2013 或更高版本。'
        )

    # Use same single-use process pattern as doc_processor.py
    pythoncom.CoInitialize()
    try:
        # Launch Word in background
        subprocess.run(
            [winword, '/Embedding'],
            timeout=10,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        pass

    word = None
    try:
        try:
            word = win32com.client.GetActiveObject('Word.Application')
        except Exception:
            word = win32com.client.Dispatch('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(abs_docx)
        try:
            doc.SaveAs2(abs_pdf, FileFormat=17)  # wdFormatPDF = 17
        finally:
            doc.Close()
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return pdf_path
