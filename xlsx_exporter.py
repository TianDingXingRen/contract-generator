"""Tiny XLSX writer for payment plan exports."""

import os
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape


def export_payment_plans(path, rows, title='下月付款计划'):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    table = _build_table(rows)
    sheet_xml = _sheet_xml(title, table)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', _content_types())
        zf.writestr('_rels/.rels', _root_rels())
        zf.writestr('docProps/core.xml', _core_xml(title))
        zf.writestr('docProps/app.xml', _app_xml())
        zf.writestr('xl/workbook.xml', _workbook_xml())
        zf.writestr('xl/_rels/workbook.xml.rels', _workbook_rels())
        zf.writestr('xl/styles.xml', _styles_xml())
        zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return path


def _build_table(rows):
    headers = [
        '序号', '合同编号', '合同名称', '对方单位', '款项名称',
        '应付日期', '应付金额', '已付金额', '未付金额',
        '付款条件', '负责人', '备注',
    ]
    table = [headers]
    total_due = 0
    total_paid = 0
    for idx, row in enumerate(rows, 1):
        due = _num(row.get('due_amount'))
        paid = _num(row.get('paid_amount'))
        total_due += due
        total_paid += paid
        table.append([
            idx,
            row.get('contract_no') or '',
            row.get('contract_title') or '',
            row.get('counterparty') or '',
            row.get('phase_name') or '',
            row.get('due_date') or '',
            due,
            paid,
            round(due - paid, 2),
            row.get('condition_text') or '',
            row.get('owner') or '',
            row.get('remark') or '',
        ])
    table.append([])
    table.append(['合计', '', '', '', '', '', round(total_due, 2), round(total_paid, 2), round(total_due - total_paid, 2), '', '', ''])
    return table


def _num(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0


def _sheet_xml(title, table):
    rows_xml = []
    rows_xml.append(_row_xml(1, [title], style=1))
    for ridx, row in enumerate(table, 3):
        rows_xml.append(_row_xml(ridx, row, style=2 if ridx == 3 else 0))
    cols = ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate([8, 18, 26, 24, 16, 14, 14, 14, 14, 36, 14, 24], 1))
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <cols>{cols}</cols>
  <sheetData>
    {''.join(rows_xml)}
  </sheetData>
</worksheet>'''


def _row_xml(index, values, style=0):
    cells = []
    for col_idx, value in enumerate(values, 1):
        ref = f'{_col_name(col_idx)}{index}'
        cells.append(_cell_xml(ref, value, style))
    return f'<row r="{index}">{"".join(cells)}</row>'


def _cell_xml(ref, value, style=0):
    style_attr = f' s="{style}"' if style else ''
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style_attr}><v>{value}</v></c>'
    text = escape(str(value or ''))
    return f'<c r="{ref}" t="inlineStr"{style_attr}><is><t>{text}</t></is></c>'


def _col_name(index):
    name = ''
    while index:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def _content_types():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''


def _root_rels():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''


def _workbook_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="下月付款计划" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>'''


def _workbook_rels():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''


def _styles_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="16"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="11"/><name val="Microsoft YaHei"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
</styleSheet>'''


def _core_xml(title):
    created = datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%SZ')
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:dcterms="http://purl.org/dc/terms/"
                   xmlns:dcmitype="http://purl.org/dc/dcmitype/"
                   xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>{escape(title)}</dc:title>
  <dc:creator>合同生成工具</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{created}</dcterms:modified>
</cp:coreProperties>'''


def _app_xml():
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>合同生成工具</Application>
</Properties>'''


def export_contracts(path, contracts, title='合同台账'):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    table = _build_contract_table(contracts)
    sheet_xml = _sheet_xml(title, table)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('[Content_Types].xml', _content_types())
        zf.writestr('_rels/.rels', _root_rels())
        zf.writestr('docProps/core.xml', _core_xml(title))
        zf.writestr('docProps/app.xml', _app_xml())
        zf.writestr('xl/workbook.xml',
            _workbook_xml().replace('下月付款计划', title))
        zf.writestr('xl/_rels/workbook.xml.rels', _workbook_rels())
        zf.writestr('xl/styles.xml', _styles_xml())
        zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return path


def _build_contract_table(contracts):
    headers = [
        '序号', '合同编号', '合同名称', '对方单位', '金额',
        '签订日期', '负责人', '状态', '创建时间', '付款计划数',
    ]
    status_labels = {
        'draft': '草稿', 'signed': '已签订', 'active': '执行中',
        'completed': '已完成', 'void': '已作废',
    }
    table = [headers]
    total_amount = 0
    for idx, c in enumerate(contracts, 1):
        amount = _num(c.get('amount'))
        total_amount += amount
        table.append([
            idx,
            c.get('contract_no') or '',
            c.get('title') or '',
            c.get('counterparty') or '',
            amount,
            c.get('sign_date') or '',
            c.get('owner') or '',
            status_labels.get(c.get('status'), c.get('status', '')),
            (c.get('created_at') or '')[:10],
            c.get('plan_count', 0),
        ])
    table.append([])
    table.append(['合计', '', '', '', round(total_amount, 2), '', '', '', '', ''])
    return table
