"""Builder routes: integrated template builder with real-time preview via JSON APIs."""

import os
import uuid
import json

from flask import render_template, request, session, jsonify, url_for

import template_def
import field_eval
from utils import helpers
from utils.errors import api_error
from utils.security import MAX_TEMPLATE_FIELDS, bounded_int, bounded_decimal_places, limit_text


def register(app):
    @app.route('/builder')
    def builder_page():
        sid = request.args.get('sid') or session.pop('builder_sid', None)
        detected_fields = []
        raw_name = ''
        stored_name = ''

        if sid:
            try:
                data = helpers.load_session_data(sid)
                detected_fields = data.get('detected_fields', [])
                raw_name = data.get('raw_name', '')
                stored_name = data.get('stored_name', '')
            except (FileNotFoundError, json.JSONDecodeError):
                pass

        return render_template('builder.html',
            detected_fields=detected_fields,
            raw_name=raw_name,
            stored_name=stored_name,
        )

    @app.route('/api/builder/detect', methods=['POST'])
    def builder_detect():
        if 'file' not in request.files:
            return api_error('未选择文件', 400)
        file = request.files['file']
        if file.filename == '':
            return api_error('未选择文件', 400)

        raw_name = file.filename
        if '.' not in raw_name or raw_name.rsplit('.', 1)[1].lower() != 'docx':
            return api_error('请上传 .docx 格式的文档', 400)

        session_id = str(uuid.uuid4())
        stored_name = f'{session_id}.docx'
        filepath = os.path.join(helpers.UPLOAD_FOLDER, stored_name)
        file.save(filepath)

        try:
            detected_fields = helpers.detect_markers(filepath)
        except Exception as e:
            return api_error(f'解析文档失败：{str(e)}', 500)

        helpers.save_session_data(session_id, {
            'raw_name': raw_name,
            'stored_name': stored_name,
            'detected_fields': detected_fields,
        })
        session['builder_sid'] = session_id

        return jsonify({
            'success': True,
            'fields': detected_fields,
            'raw_name': raw_name,
            'stored_name': stored_name,
            'session_id': session_id,
        })

    @app.route('/api/builder/save', methods=['POST'])
    def builder_save():
        data = request.get_json(silent=True)
        if not data:
            return api_error('请求数据格式错误', 400)

        template_name = (data.get('template_name') or '').strip()
        if not template_name:
            return api_error('模板名称不能为空', 400)

        source_docx = (data.get('source_docx') or '').strip()
        try:
            if source_docx:
                helpers.validate_stored_docx(source_docx)
        except ValueError as e:
            return api_error(str(e), 400)

        fields = data.get('fields') or []
        if not isinstance(fields, list):
            return api_error('fields 必须是数组', 400)
        if not fields:
            return api_error('请至少添加一个字段', 400)
        if len(fields) > MAX_TEMPLATE_FIELDS:
            return api_error(f'字段数量不能超过 {MAX_TEMPLATE_FIELDS}', 400)

        normalized = []
        for i, f in enumerate(fields):
            field_type = f.get('field_type', 'text')
            if field_type not in template_def.TemplateDef.VALID_FIELD_TYPES:
                return api_error(f'字段 {f.get("label", i)} 的类型无效: {field_type}', 400)

            label = limit_text((f.get('label') or '').strip(), 200)
            if not label:
                return api_error(f'第 {i+1} 个字段缺少标签', 400)

            key = (f.get('key') or '').strip()
            if not key:
                key = helpers.field_key_from_label(label, f'field_{i}')
            key = helpers.unique_key(key, normalized)

            field = {
                'key': key,
                'label': label,
                'field_type': field_type,
                'required': bool(f.get('required')),
                'location': f.get('location') or {'type': 'paragraph', 'body_index': i, 'placeholder': ''},
            }

            if field_type == 'select':
                options = f.get('options') or []
                field['options'] = [limit_text(str(o).strip(), 200) for o in options if str(o).strip()][:100]
                field['default_value'] = limit_text(f.get('default_value', ''), 2000)

            elif field_type == 'calculated':
                formula = (f.get('formula') or '').strip()
                if not formula:
                    return api_error(f'{label} 缺少公式', 400)
                try:
                    field_eval.validate_formula(formula)
                except field_eval.FormulaError as e:
                    return api_error(f'{label} 公式无效：{e}', 400)
                field['formula'] = formula
                try:
                    field['decimal_places'] = bounded_decimal_places(f.get('decimal_places', 2))
                except ValueError as e:
                    return api_error(str(e), 400)
                field['depends_on'] = list(field_eval.get_calc_deps(field))

            elif field_type == 'table':
                columns = f.get('columns') or []
                if not columns:
                    return api_error(f'{label} 缺少列定义', 400)
                normalized_cols = []
                for ci, col in enumerate(columns[:helpers.MAX_TABLE_COLUMNS]):
                    col_label = limit_text((col.get('label') or '').strip(), 200)
                    if not col_label:
                        continue
                    col_type = col.get('field_type', 'text')
                    col_formula = ''
                    if col_type == 'calculated':
                        col_formula = (col.get('formula') or '').strip()
                        if col_formula:
                            try:
                                field_eval.validate_formula(col_formula)
                            except field_eval.FormulaError as e:
                                return api_error(f'{col_label} 公式无效：{e}', 400)
                    col_key = helpers.safe_col_key(col_label, ci, {c['key'] for c in normalized_cols})
                    normalized_cols.append({
                        'key': col_key,
                        'label': col_label,
                        'field_type': col_type if col_type in ('text', 'textarea', 'select', 'calculated') else 'text',
                        'formula': col_formula,
                        'default_value': limit_text(col.get('default_value', ''), 2000) if col_type != 'calculated' else '',
                    })
                if not normalized_cols:
                    normalized_cols = [{'key': 'col_0', 'label': '内容', 'field_type': 'text', 'formula': ''}]
                field['columns'] = normalized_cols

            else:
                field['default_value'] = limit_text(f.get('default_value', ''), 2000)

            normalized.append(field)

        for i, f in enumerate(normalized):
            f['id'] = i

        tpl = template_def.TemplateDef.create(template_name, source_docx, normalized)
        try:
            tpl.validate()
        except template_def.TemplateValidationError as e:
            return api_error(f'模板数据验证失败：{str(e)}', 400)

        if source_docx:
            try:
                src_path = helpers.safe_uploaded_docx_path(source_docx)
            except ValueError as e:
                return api_error(str(e), 400)
            if os.path.exists(src_path):
                binding_errors = helpers.validate_template_source_bindings(normalized, src_path)
                if binding_errors:
                    return api_error('模板预检失败：\n' + '\n'.join(binding_errors), 400)

        path = tpl.save()
        filename = os.path.basename(path)

        return jsonify({
            'success': True,
            'message': '模板已保存',
            'filename': filename,
            'redirect': url_for('template_editor', name=filename),
        })
