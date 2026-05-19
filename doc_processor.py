"""合同模板解析与生成模块"""

import re
import os


# C2R Word 路径探测
_WINWORD_PATHS = [
    r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
    r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
]


def convert_doc_to_docx(doc_path):
    """将 .doc 转换为 .docx

    使用 HTML 中间格式绕过 C2R Office COM SaveAs 兼容性问题：
    1. 启动独立 Word 进程（避免复用导致的状态问题）
    2. 通过 COM 打开 .doc，另存为 Filtered HTML
    3. 将 GB2312 编码的 HTML 转为 UTF-8
    4. 使用 pandoc 将 HTML 转换为 .docx
    5. 返回 .docx 路径
    """
    import pythoncom
    import win32com.client
    import subprocess
    import time
    import tempfile
    import re as _re

    pythoncom.CoInitialize()
    word_proc = None
    word = None
    html_path = None
    corrected_html_path = None

    try:
        # 启动独立的 Word 进程（避免 C2R COM 复用导致的状态/编码问题）
        for wp in _WINWORD_PATHS:
            if os.path.exists(wp):
                word_proc = subprocess.Popen(
                    [wp, "/embedding", "/q"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                break
        if not word_proc:
            raise RuntimeError("未找到 Microsoft Word，请确认已安装。")
        time.sleep(8)

        word = win32com.client.GetActiveObject("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        abs_path = os.path.abspath(doc_path)
        docx_path = os.path.splitext(abs_path)[0] + '.docx'

        # 保存为 Filtered HTML（C2R 可正常写入此格式）
        html_fd, html_path = tempfile.mkstemp(suffix='.html')
        os.close(html_fd)

        doc = word.Documents.Open(abs_path)
        doc.SaveAs2(html_path, FileFormat=10)  # wdFormatFilteredHTML
        time.sleep(1)
        doc.Close(SaveChanges=False)
        time.sleep(1)

        # Word 输出的 HTML 使用 GB2312 编码，pandoc 无法正确识别
        with open(html_path, 'rb') as f:
            raw_html = f.read()

        text_html = raw_html.decode('gb2312')
        text_html = _re.sub(
            r'charset=[^">\s]+', 'charset=utf-8', text_html
        )
        corrected_fd, corrected_html_path = tempfile.mkstemp(suffix='.html')
        os.close(corrected_fd)
        with open(corrected_html_path, 'w', encoding='utf-8') as f:
            f.write(text_html)

        # 使用 pandoc 将 UTF-8 HTML 转换为 .docx
        import pypandoc
        pypandoc.convert_file(corrected_html_path, 'docx', outputfile=docx_path)

        return docx_path
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        if word_proc and word_proc.poll() is None:
            try:
                word_proc.terminate()
            except Exception:
                pass
        for p in [html_path, corrected_html_path]:
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass
        pythoncom.CoUninitialize()


def _get_para_text(para_elem, ns):
    """获取段落元素的所有文本"""
    texts = []
    for t in para_elem.iter(ns('w:t')):
        if t.text:
            texts.append(t.text)
    return ''.join(texts)


def _infer_label(before, after):
    """从上下文推断字段的中文标签名称"""
    combined = before + after
    kw_map = {
        '密级': '密级',
        '合同编号': '合同编号',
        '合同名称': '合同名称',
        '合同甲方': '甲方名称',
        '甲方': '甲方名称',
        '合同乙方': '乙方名称',
        '乙方': '乙方名称',
        '签订日期': '签订日期',
        '单位名称': '单位名称',
        '统一社会信用代码': '统一社会信用代码',
        '地址': '地址',
        '邮政编码': '邮政编码',
        '电话': '电话号码',
        '开户银行': '开户银行',
        '账户': '账户',
        '账号': '账号',
        '法定代表人': '法定代表人',
        '联系人': '联系人',
        '联系方式': '联系方式',
        '产品': '产品名称',
        '交付': '交付要求',
        '总价款': '合同总价款',
        '税率': '税率',
        '不含税金额': '不含税金额',
        '税额': '税额（元）',
        '质保': '质保期（年）',
        '保修': '保修年限',
        '运费': '运费承担方',
        '人民币': '人民币金额',
        '大写': '大写金额',
        '小写': '小写金额',
        '时间': '时间',
        '名称': '名称',
        '签署': '签署方',
        '盖章': '盖章方',
    }
    for kw, label in kw_map.items():
        if kw in combined:
            return label

    # 尝试取冒号前的文字作为标签
    if '：' in before:
        parts = before.split('：')
        candidate = parts[-1].strip()
        if candidate and len(candidate) < 25:
            return candidate

    return None


def parse_template(docx_path):
    """解析 .docx 模板，找出所有 {} 占位符

    返回字段列表，每个字段:
        id, label, field_type, options, context_before, context_after, value, table_info
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(docx_path)
    fields = []
    body = doc.element.body

    table_counter = 0

    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p':
            text = _get_para_text(child, qn)
            for m in re.finditer(r'\{\}', text):
                start_ctx = text[max(0, m.start() - 25):m.start()].strip()
                end_ctx = text[m.end():min(len(text), m.end() + 25)].strip()
                _add_field(fields, start_ctx, end_ctx)

        elif tag == 'tbl':
            table_counter += 1
            rows = child.findall(qn('w:tr'))
            for r_idx, row in enumerate(rows):
                cells = row.findall(qn('w:tc'))
                for c_idx, cell in enumerate(cells):
                    for para in cell.findall(qn('w:p')):
                        text = _get_para_text(para, qn)
                        for m in re.finditer(r'\{\}', text):
                            start_ctx = text[max(0, m.start() - 25):m.start()].strip()
                            end_ctx = text[m.end():min(len(text), m.end() + 25)].strip()
                            _add_field(fields, start_ctx, end_ctx, {
                                'table_info': (
                                    f'表格 {table_counter}，'
                                    f'第 {r_idx + 1} 行第 {c_idx + 1} 列'
                                )
                            })

    for i, f in enumerate(fields):
        f['id'] = i

    return fields


def _add_field(fields, before, after, extra=None):
    """根据上下文推断类型并添加字段"""
    combined = before + after
    field_type = 'text'
    options = None

    if '密级' in combined:
        field_type = 'select'
        options = ['公开', '内部', '秘密', '机密']
    elif '税率' in combined:
        field_type = 'text'

    label = _infer_label(before, after)

    field = {
        'label': label or '',
        'context_before': before,
        'context_after': after,
        'field_type': field_type,
        'options': options,
        'table_info': extra.get('table_info') if extra else None,
        'value': '',
    }
    if extra:
        for k, v in extra.items():
            if k != 'table_info':
                field[k] = v

    fields.append(field)


def generate_document(template_path, output_path, field_values):
    """用字段值替换模板中的 {}，生成合同 .docx

    参数:
        template_path: 模板文件路径
        output_path:   输出文件路径
        field_values:  字段值列表，顺序对应 {} 出现顺序
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(template_path)
    val_iter = iter(field_values)
    body = doc.element.body

    def replace_in_para(para_elem):
        t_elems = list(para_elem.iter(qn('w:t')))
        if not t_elems:
            return
        text = ''.join(t.text or '' for t in t_elems)
        if '{}' not in text:
            return
        new_text = text
        while '{}' in new_text:
            try:
                val = next(val_iter)
                new_text = new_text.replace('{}', str(val), 1)
            except StopIteration:
                break
        t_elems[0].text = new_text
        for t in t_elems[1:]:
            t.text = ''

    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p':
            replace_in_para(child)
        elif tag == 'tbl':
            for row in child.findall(qn('w:tr')):
                for cell in row.findall(qn('w:tc')):
                    for para in cell.findall(qn('w:p')):
                        replace_in_para(para)

    doc.save(output_path)
    return output_path
