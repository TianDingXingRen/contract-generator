/**
 * Contract Template Builder — client-side logic.
 * Handles DOCX upload, field editing, real-time preview, and JSON save.
 */

// ═══════════════════════════════════════════
//  Constants & State
// ═══════════════════════════════════════════

const CSRF_TOKEN = document.querySelector('meta[name="csrf-token"]')?.content || '';

let fieldCounter = 0;
let previewDebounce = null;
const PREVIEW_DELAY = 150;

const state = {
    templateName: '',
    fields: [],
    storedName: '',
    rawName: '',
};

const TYPE_LABELS = {
    text: '文本', textarea: '段落', select: '下拉选择',
    table: '表格', calculated: '自动计算',
};

const TYPE_BADGES = { text: 'badge-primary', textarea: 'badge-info', select: 'badge-success', table: 'badge-warning', calculated: 'badge-accent' };

// ═══════════════════════════════════════════
//  Helpers
// ═══════════════════════════════════════════

function escapeHtml(s) {
    const d = document.createElement('div');
    d.textContent = s;
    return d.innerHTML;
}

function makeFieldKey(label, fallback) {
    let key = label.replace(/[^\w一-鿿㐀-䶿_-]/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, '');
    if (!key) key = fallback;
    // deduplicate against existing keys
    const existing = new Set(state.fields.map(f => f.key));
    if (existing.has(key)) {
        let n = 1;
        while (existing.has(key + '_' + n)) n++;
        key = key + '_' + n;
    }
    return key;
}

function showLoading(text) {
    document.getElementById('loadingOverlay').classList.add('active');
    document.getElementById('loadingText').textContent = text || '';
}

function hideLoading() {
    document.getElementById('loadingOverlay').classList.remove('active');
}

function showToast(msg, type) {
    window.showToast(msg, type);
}

function showUploadError(msg) {
    const el = document.getElementById('uploadError');
    el.textContent = msg;
    el.classList.remove('hidden');
}

function hideUploadError() {
    document.getElementById('uploadError').classList.add('hidden');
}

function showUploadSuccess(fileName, fieldCount) {
    document.getElementById('dropZone').classList.add('hidden');
    const status = document.getElementById('uploadStatus');
    status.classList.remove('hidden');
    document.getElementById('uploadStatusText').textContent =
        fileName + '  ·  检测到 ' + fieldCount + ' 个字段';
}

function resetUpload() {
    state.fields = [];
    state.storedName = '';
    state.rawName = '';
    document.getElementById('dropZone').classList.remove('hidden');
    document.getElementById('uploadStatus').classList.add('hidden');
    hideUploadError();
    document.getElementById('fileInput').value = '';
    renderAllFields();
    renderPreview();
}

// ═══════════════════════════════════════════
//  Upload
// ═══════════════════════════════════════════

function onFileSelected(input) {
    const file = input.files && input.files[0];
    if (!file) return;
    uploadDocx(file);
}

async function uploadDocx(file) {
    hideUploadError();
    showLoading('正在上传并解析文档…');

    const fd = new FormData();
    fd.append('file', file);
    fd.append('csrf_token', CSRF_TOKEN);

    try {
        const resp = await fetch('/api/builder/detect', { method: 'POST', body: fd });
        const data = await resp.json();
        if (!data.success) {
            hideLoading();
            showUploadError(data.error || '解析失败');
            return;
        }
        state.fields = data.fields.map((f, i) => {
            f.id = i;
            if (!f.key) f.key = makeFieldKey(f.label || '', 'field_' + i);
            return f;
        });
        state.storedName = data.stored_name || '';
        state.rawName = data.raw_name || '';
        fieldCounter = state.fields.length;
        if (state.rawName) {
            let tplName = state.rawName.replace(/\.docx$/i, '').replace(/[^\w一-鿿㐀-䶿_-]/g, '_');
            if (!state.templateName) {
                state.templateName = tplName;
                document.getElementById('templateName').value = state.templateName;
            }
        }
        showUploadSuccess(state.rawName || file.name, state.fields.length);
        renderAllFields();
        renderPreview();
    } catch (err) {
        showUploadError('网络错误：' + err.message);
    } finally {
        hideLoading();
    }
}

// ═══════════════════════════════════════════
//  Field Rendering
// ═══════════════════════════════════════════

function renderAllFields() {
    const container = document.getElementById('fieldsContainer');
    container.innerHTML = '';
    state.fields.forEach((f, i) => {
        f.id = i;
        const el = createFieldCard(f, i);
        container.appendChild(el);
    });
    if (state.fields.length === 0) {
        container.innerHTML = '<div class="text-center text-base-content/30 py-8 text-sm">暂无字段，上传 .docx 或点击下方按钮手动添加</div>';
    }
    lucide.createIcons();
}

function createFieldCard(f, idx) {
    const ft = f.field_type || 'text';

    const div = document.createElement('div');
    div.className = 'field-editor-card card bg-base-100 shadow-sm border border-base-200';
    div.dataset.fieldIndex = idx;
    div.style.borderLeft = '3px solid oklch(var(--p) / 0.4)';

    // ── Header ──
    const header = document.createElement('div');
    header.className = 'card-body p-3';
    header.innerHTML = `
        <div class="flex items-center gap-2">
            <span class="badge badge-sm">${idx + 1}</span>
            <input type="text" class="input input-bordered input-sm flex-1 field-label-input"
                   value="${escapeHtml(f.label || '')}" placeholder="字段标签"
                   oninput="onFieldLabelChange(this, ${idx})">
            <select class="select select-bordered select-sm w-28 field-type-select"
                    onchange="onFieldTypeChange(this, ${idx})">
                <option value="text" ${ft === 'text' ? 'selected' : ''}>文本</option>
                <option value="textarea" ${ft === 'textarea' ? 'selected' : ''}>段落</option>
                <option value="select" ${ft === 'select' ? 'selected' : ''}>下拉选择</option>
                <option value="table" ${ft === 'table' ? 'selected' : ''}>表格</option>
                <option value="calculated" ${ft === 'calculated' ? 'selected' : ''}>自动计算</option>
            </select>
            <label class="flex items-center gap-1 cursor-pointer shrink-0">
                <input type="checkbox" class="checkbox checkbox-xs field-required-check"
                       ${f.required ? 'checked' : ''} onchange="onFieldRequiredChange(this, ${idx})">
                <span class="text-xs text-base-content/50">必填</span>
            </label>
            <button type="button" class="btn btn-ghost btn-xs text-error btn-square"
                    onclick="removeField(${idx})" title="删除字段">
                <i data-lucide="x" class="w-3 h-3"></i>
            </button>
        </div>
    `;

    // ── Default value input (text / textarea) ──
    const cfgDefault = document.createElement('div');
    cfgDefault.className = 'field-config-default mt-2 pt-2 border-t border-base-200' + (ft === 'table' || ft === 'calculated' ? ' hidden' : '');
    const defVal = f.default_value || '';
    if (ft === 'textarea') {
        cfgDefault.innerHTML = `
            <label class="text-xs text-base-content/50">预制内容：</label>
            <textarea class="textarea textarea-bordered w-full text-xs mt-1 field-default-input"
                      rows="3" placeholder="打开填写页时自动带出的标准内容">${escapeHtml(defVal)}</textarea>
        `;
    } else if (ft === 'select') {
        const opts = (f.options || []).filter(Boolean);
        cfgDefault.innerHTML = `
            <label class="text-xs text-base-content/50">预制内容：</label>
            <select class="select select-bordered select-sm w-full mt-1 field-default-input">
                <option value="">不预设</option>
                ${opts.map(o => `<option value="${escapeHtml(o)}" ${defVal === o ? 'selected' : ''}>${escapeHtml(o)}</option>`).join('')}
            </select>
        `;
    } else {
        cfgDefault.innerHTML = `
            <label class="text-xs text-base-content/50">预制内容：</label>
            <input type="text" class="input input-bordered input-sm w-full mt-1 field-default-input"
                   value="${escapeHtml(defVal)}" placeholder="打开填写页时自动带出的标准内容">
        `;
    }

    // ── Select options config ──
    const cfgSelect = document.createElement('div');
    cfgSelect.className = 'field-config-select mt-2' + (ft !== 'select' ? ' hidden' : '');
    cfgSelect.innerHTML = `
        <label class="text-xs text-base-content/50">选项（每行一个）：</label>
        <textarea class="textarea textarea-bordered w-full text-xs mt-1 field-options-input"
                  rows="3" oninput="onFieldOptionsChange(this, ${idx})">${(f.options || []).join('\n')}</textarea>
    `;

    // ── Calculated config ──
    const cfgCalc = document.createElement('div');
    cfgCalc.className = 'field-config-calculated mt-2' + (ft !== 'calculated' ? ' hidden' : '');
    cfgCalc.innerHTML = `
        <div class="flex items-center gap-2">
            <label class="text-xs text-base-content/50 shrink-0">公式：</label>
            <input type="text" class="input input-bordered input-sm flex-1 field-formula-input"
                   value="${escapeHtml(f.formula || '')}" placeholder="例如: qty * unit_price"
                   oninput="onFieldFormulaChange(this, ${idx})">
            <label class="text-xs text-base-content/50 shrink-0">小数位：</label>
            <select class="select select-bordered select-xs w-16 field-decimal-select"
                    onchange="onFieldDecimalChange(this, ${idx})">
                ${[0,1,2,3,4].map(d => `<option value="${d}" ${(f.decimal_places || 2) === d ? 'selected' : ''}>${d}</option>`).join('')}
            </select>
        </div>
    `;

    // ── Table columns config ──
    const cfgTable = document.createElement('div');
    cfgTable.className = 'field-config-table mt-2' + (ft !== 'table' ? ' hidden' : '');
    cfgTable.dataset.fieldIndex = idx;

    const columns = f.columns || [];
    let colsHtml = '';
    if (columns.length === 0) {
        colsHtml = `
        <div class="table-columns-container space-y-1">
            <div class="flex items-center gap-1 column-row">
                <input type="text" class="input input-bordered input-sm flex-1 col-label-input" value="列1" placeholder="列名" oninput="onColLabelChange(this, ${idx}, 0)">
                <select class="select select-bordered select-xs w-20 col-type-select" onchange="onColTypeChange(this, ${idx}, 0)">
                    <option value="text" selected>文本</option>
                    <option value="textarea">段落</option>
                    <option value="select">选择</option>
                    <option value="calculated">计算</option>
                </select>
                <input type="text" class="input input-bordered input-xs w-24 col-formula-input hidden" placeholder="公式" oninput="onColFormulaChange(this, ${idx}, 0)">
                <button type="button" class="btn btn-ghost btn-xs text-error btn-square" onclick="removeColumn(this, ${idx})" style="visibility:hidden"><i data-lucide="x" class="w-3 h-3"></i></button>
            </div>
        </div>
        `;
    } else {
        colsHtml = '<div class="table-columns-container space-y-1">';
        columns.forEach((col, ci) => {
            const isCalc = col.field_type === 'calculated';
            colsHtml += `
            <div class="flex items-center gap-1 column-row">
                <input type="text" class="input input-bordered input-sm flex-1 col-label-input" value="${escapeHtml(col.label || '')}" placeholder="列名" oninput="onColLabelChange(this, ${idx}, ${ci})">
                <select class="select select-bordered select-xs w-20 col-type-select" onchange="onColTypeChange(this, ${idx}, ${ci})">
                    <option value="text" ${!isCalc ? 'selected' : ''}>文本</option>
                    <option value="textarea" ${col.field_type === 'textarea' ? 'selected' : ''}>段落</option>
                    <option value="select" ${col.field_type === 'select' ? 'selected' : ''}>选择</option>
                    <option value="calculated" ${isCalc ? 'selected' : ''}>计算</option>
                </select>
                <input type="text" class="input input-bordered input-xs w-24 col-formula-input ${isCalc ? '' : 'hidden'}" value="${escapeHtml(col.formula || '')}" placeholder="公式" oninput="onColFormulaChange(this, ${idx}, ${ci})">
                <button type="button" class="btn btn-ghost btn-xs text-error btn-square" onclick="removeColumn(this, ${idx})" style="${columns.length > 1 ? '' : 'visibility:hidden'}"><i data-lucide="x" class="w-3 h-3"></i></button>
            </div>
            `;
        });
        colsHtml += '</div>';
    }
    cfgTable.innerHTML = colsHtml;

    // Add column button
    const addColBtn = document.createElement('button');
    addColBtn.type = 'button';
    addColBtn.className = 'btn btn-outline btn-xs mt-2';
    addColBtn.textContent = '+ 添加列';
    addColBtn.onclick = function() { addColumn(idx); };
    cfgTable.appendChild(addColBtn);

    // ── Key hint ──
    const keyHint = document.createElement('div');
    keyHint.className = 'text-xs text-base-content/30 mt-2 field-key-hint';
    keyHint.textContent = '变量名: ' + (f.key || '');

    header.appendChild(cfgDefault);
    header.appendChild(cfgSelect);
    header.appendChild(cfgCalc);
    header.appendChild(cfgTable);
    header.appendChild(keyHint);
    div.appendChild(header);
    return div;
}

// ═══════════════════════════════════════════
//  Field Actions
// ═══════════════════════════════════════════

function getFieldCard(idx) {
    return document.querySelector(`.field-editor-card[data-field-index="${idx}"]`);
}

function getFieldCards() {
    return document.querySelectorAll('#fieldsContainer .field-editor-card');
}

function addField(fieldData) {
    const ft = fieldData?.field_type || 'text';
    const idx = fieldCounter++;
    const f = {
        key: fieldData?.key || makeFieldKey(fieldData?.label || '', 'field_' + idx),
        label: fieldData?.label || '',
        field_type: ft,
        required: fieldData?.required || false,
        location: fieldData?.location || { type: 'paragraph', body_index: idx, placeholder: '' },
        options: fieldData?.options || (ft === 'select' ? [] : undefined),
        formula: fieldData?.formula || (ft === 'calculated' ? '' : undefined),
        decimal_places: fieldData?.decimal_places || 2,
        columns: fieldData?.columns || (ft === 'table' ? [{ key: 'col_0', label: '列1', field_type: 'text', formula: '' }] : undefined),
        default_value: fieldData?.default_value || '',
    };
    state.fields.push(f);

    const container = document.getElementById('fieldsContainer');
    // remove empty state msg if present
    const emptyMsg = container.querySelector('.text-base-content\\/30');
    if (emptyMsg) container.innerHTML = '';

    const el = createFieldCard(f, idx);
    container.appendChild(el);
    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    lucide.createIcons();
    renderPreview();
}

function removeField(idx) {
    if (state.fields.length <= 1) {
        showToast('至少保留一个字段', 'error');
        return;
    }
    state.fields.splice(idx, 1);
    // reindex remaining fields
    state.fields.forEach((f, i) => f.id = i);
    renderAllFields();
    renderPreview();
}

function onFieldLabelChange(input, idx) {
    if (idx >= state.fields.length) return;
    const label = input.value.trim();
    state.fields[idx].label = label;
    // auto-update key if label changes
    if (label) {
        state.fields[idx].key = makeFieldKey(label, 'field_' + idx);
        const hint = getFieldCard(idx)?.querySelector('.field-key-hint');
        if (hint) hint.textContent = '变量名: ' + state.fields[idx].key;
    }
    schedulePreview();
}

function onFieldTypeChange(select, idx) {
    if (idx >= state.fields.length) return;
    const ft = select.value;
    state.fields[idx].field_type = ft;
    // ensure type-specific data
    if (ft === 'select' && !state.fields[idx].options) state.fields[idx].options = [];
    if (ft === 'calculated' && !state.fields[idx].formula) state.fields[idx].formula = '';
    if (ft === 'table' && !state.fields[idx].columns) {
        state.fields[idx].columns = [{ key: 'col_0', label: '列1', field_type: 'text', formula: '' }];
    }

    // toggle config panels
    const card = getFieldCard(idx);
    if (card) {
        card.querySelector('.field-config-default')?.classList.toggle('hidden', ft === 'table' || ft === 'calculated');
        card.querySelector('.field-config-select')?.classList.toggle('hidden', ft !== 'select');
        card.querySelector('.field-config-calculated')?.classList.toggle('hidden', ft !== 'calculated');
        card.querySelector('.field-config-table')?.classList.toggle('hidden', ft !== 'table');
        // Refresh select default dropdown if switching to select type
        if (ft === 'select') {
            rebuildSelectDefault(card, idx);
        } else if (ft === 'textarea') {
            const defInput = card.querySelector('.field-config-default');
            if (defInput) {
                const oldVal = state.fields[idx].default_value || '';
                defInput.innerHTML = `<label class="text-xs text-base-content/50">预制内容：</label>
                    <textarea class="textarea textarea-bordered w-full text-xs mt-1 field-default-input" rows="3"
                              placeholder="打开填写页时自动带出的标准内容">${escapeHtml(oldVal)}</textarea>`;
            }
        } else if (ft === 'text') {
            const defInput = card.querySelector('.field-config-default');
            if (defInput) {
                const oldVal = state.fields[idx].default_value || '';
                defInput.innerHTML = `<label class="text-xs text-base-content/50">预制内容：</label>
                    <input type="text" class="input input-bordered input-sm w-full mt-1 field-default-input"
                           value="${escapeHtml(oldVal)}" placeholder="打开填写页时自动带出的标准内容">`;
            }
        }
    }
    renderPreview();
}

function onFieldRequiredChange(cb, idx) {
    if (idx >= state.fields.length) return;
    state.fields[idx].required = cb.checked;
}

function onFieldOptionsChange(ta, idx) {
    if (idx >= state.fields.length) return;
    state.fields[idx].options = ta.value.split('\n').map(s => s.trim()).filter(Boolean);
    // Refresh the select default dropdown
    const card = getFieldCard(idx);
    if (card) rebuildSelectDefault(card, idx);
    schedulePreview();
}

function onFieldFormulaChange(input, idx) {
    if (idx >= state.fields.length) return;
    state.fields[idx].formula = input.value.trim();
    schedulePreview();
}

function onFieldDecimalChange(sel, idx) {
    if (idx >= state.fields.length) return;
    state.fields[idx].decimal_places = parseInt(sel.value) || 2;
}

function rebuildSelectDefault(card, idx) {
    const f = state.fields[idx];
    const defDiv = card.querySelector('.field-config-default');
    if (!defDiv) return;
    const opts = (f.options || []).filter(Boolean);
    const curVal = f.default_value || '';
    defDiv.innerHTML = `
        <label class="text-xs text-base-content/50">预制内容：</label>
        <select class="select select-bordered select-sm w-full mt-1 field-default-input">
            <option value="">不预设</option>
            ${opts.map(o => `<option value="${escapeHtml(o)}" ${curVal === o ? 'selected' : ''}>${escapeHtml(o)}</option>`).join('')}
        </select>
    `;
}

// ═══════════════════════════════════════════
//  Table Column Actions
// ═══════════════════════════════════════════

function addColumn(fieldIdx) {
    if (fieldIdx >= state.fields.length) return;
    const f = state.fields[fieldIdx];
    if (!f.columns) f.columns = [];
    const ci = f.columns.length;
    f.columns.push({ key: '', label: '列' + (ci + 1), field_type: 'text', formula: '' });

    const cfg = document.querySelector(`.field-config-table[data-field-index="${fieldIdx}"]`);
    const container = cfg?.querySelector('.table-columns-container');
    if (!container) return;

    // Make all existing remove buttons visible
    const rows = container.querySelectorAll('.column-row');
    rows.forEach(r => {
        const btn = r.querySelector('button');
        if (btn) btn.style.visibility = 'visible';
    });

    const row = document.createElement('div');
    row.className = 'flex items-center gap-1 column-row';
    row.innerHTML = `
        <input type="text" class="input input-bordered input-sm flex-1 col-label-input" value="列${ci+1}" placeholder="列名" oninput="onColLabelChange(this, ${fieldIdx}, ${ci})">
        <select class="select select-bordered select-xs w-20 col-type-select" onchange="onColTypeChange(this, ${fieldIdx}, ${ci})">
            <option value="text" selected>文本</option>
            <option value="textarea">段落</option>
            <option value="select">选择</option>
            <option value="calculated">计算</option>
        </select>
        <input type="text" class="input input-bordered input-xs w-24 col-formula-input hidden" placeholder="公式" oninput="onColFormulaChange(this, ${fieldIdx}, ${ci})">
        <button type="button" class="btn btn-ghost btn-xs text-error btn-square" onclick="removeColumn(this, ${fieldIdx})"><i data-lucide="x" class="w-3 h-3"></i></button>
    `;
    container.appendChild(row);
    lucide.createIcons();
    renderPreview();
}

function removeColumn(btn, fieldIdx) {
    const container = btn.closest('.table-columns-container');
    const rows = container.querySelectorAll('.column-row');
    if (rows.length <= 1) return;

    const row = btn.closest('.column-row');
    const idx = Array.from(rows).indexOf(row);
    row.remove();

    if (fieldIdx < state.fields.length && state.fields[fieldIdx].columns) {
        state.fields[fieldIdx].columns.splice(idx, 1);
    }

    // Hide remove button if only 1 column left
    const remaining = container.querySelectorAll('.column-row');
    if (remaining.length === 1) {
        const btn = remaining[0].querySelector('button');
        if (btn) btn.style.visibility = 'hidden';
    }
    renderPreview();
}

function onColLabelChange(input, fieldIdx, colIdx) {
    if (fieldIdx >= state.fields.length) return;
    const cols = state.fields[fieldIdx].columns;
    if (colIdx >= (cols || []).length) return;
    const label = input.value.trim();
    cols[colIdx].label = label;
    if (label) {
        const existing = new Set(cols.map((c, i) => i !== colIdx ? c.key : ''));
        let key = label.replace(/[^\w一-鿿㐀-䶿_-]/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, '').slice(0, 30);
        if (!key || existing.has(key)) key = 'col_' + colIdx;
        cols[colIdx].key = key;
    }
    renderPreview();
}

function onColTypeChange(select, fieldIdx, colIdx) {
    if (fieldIdx >= state.fields.length) return;
    const cols = state.fields[fieldIdx].columns;
    if (colIdx >= (cols || []).length) return;
    cols[colIdx].field_type = select.value;

    const rowDiv = select.closest('.column-row');
    const formulaInput = rowDiv?.querySelector('.col-formula-input');
    if (formulaInput) formulaInput.classList.toggle('hidden', select.value !== 'calculated');
    renderPreview();
}

function onColFormulaChange(input, fieldIdx, colIdx) {
    if (fieldIdx >= state.fields.length) return;
    const cols = state.fields[fieldIdx].columns;
    if (colIdx >= (cols || []).length) return;
    cols[colIdx].formula = input.value.trim();
    renderPreview();
}

// ═══════════════════════════════════════════
//  Template Name
// ═══════════════════════════════════════════

function onTemplateNameChange() {
    state.templateName = document.getElementById('templateName').value.trim();
    schedulePreview();
}

// ═══════════════════════════════════════════
//  Preview Rendering
// ═══════════════════════════════════════════

function schedulePreview() {
    if (previewDebounce) clearTimeout(previewDebounce);
    previewDebounce = setTimeout(renderPreview, PREVIEW_DELAY);
}

function renderPreview() {
    const titleEl = document.getElementById('previewTitle');
    const contentEl = document.getElementById('previewContent');

    const tplName = state.templateName || '合同文档';
    titleEl.textContent = tplName;

    if (state.fields.length === 0) {
        titleEl.textContent = '合同文档';
        contentEl.innerHTML = `
            <div class="text-base-content/40 text-center py-8">
                <i data-lucide="file-text" class="w-8 h-8 mx-auto mb-2 opacity-30"></i>
                添加字段后将在此处实时预览
            </div>`;
        lucide.createIcons();
        return;
    }

    let html = '<div class="space-y-4 text-sm">';
    state.fields.forEach((f, i) => {
        html += '<div class="preview-field bg-base-200/50 rounded p-3">';
        html += `<div class="font-semibold text-xs text-base-content/70 mb-1">${escapeHtml(f.label || '字段' + (i+1))}`;
        if (f.required) html += ' <span class="text-error text-xs">*</span>';
        html += '</div>';

        switch (f.field_type) {
            case 'text':
                html += `<div class="preview-input-mock bg-base-100 border border-dashed border-base-300 rounded px-2 py-1 text-sm text-base-content/40">
                    [${escapeHtml(f.label || '文本')}]
                </div>`;
                break;
            case 'textarea':
                html += `<div class="preview-input-mock bg-base-100 border border-dashed border-base-300 rounded px-2 py-3 text-sm text-base-content/40">
                    [${escapeHtml(f.label || '多行文本')}]
                </div>`;
                break;
            case 'select':
                const opts = (f.options || []).filter(Boolean);
                html += `<div class="preview-input-mock bg-base-100 border border-dashed border-base-300 rounded px-2 py-1 text-sm">
                    <span class="text-base-content/60">${opts.length ? opts.join(' / ') : '选项1 / 选项2 / ...'}</span>
                </div>`;
                break;
            case 'calculated':
                html += `<div class="preview-input-mock bg-base-100 border border-dashed border-base-200 rounded px-2 py-1 text-sm">
                    <code class="text-xs text-accent">${escapeHtml(f.formula || '?')}</code>
                    <span class="text-base-content/30 ml-2">= 自动计算</span>
                </div>`;
                break;
            case 'table':
                const cols = f.columns || [];
                html += `<div class="preview-table-mock overflow-x-auto">
                    <table class="table table-xs table-zebra border border-base-300 rounded">
                        <thead>
                            <tr class="bg-base-200">
                                ${cols.map(c => `<th class="text-xs font-semibold">${escapeHtml(c.label || '列')}</th>`).join('')}
                            </tr>
                        </thead>
                        <tbody>
                            <tr>
                                ${cols.map(c => {
                                    const ph = c.field_type === 'calculated' ? '[自动计算]' : '[' + escapeHtml(c.label || '值') + ']';
                                    return `<td class="text-xs text-base-content/40">${ph}</td>`;
                                }).join('')}
                            </tr>
                        </tbody>
                    </table>
                </div>`;
                break;
        }
        html += '</div>';
    });
    html += '</div>';

    contentEl.innerHTML = html;
    lucide.createIcons();
}

// ═══════════════════════════════════════════
//  Collect & Save
// ═══════════════════════════════════════════

function collectFieldData() {
    const fields = state.fields.map((f, i) => {
        const field = {
            key: f.key || '',
            label: f.label || '',
            field_type: f.field_type || 'text',
            required: !!f.required,
            location: f.location || { type: 'paragraph', body_index: i, placeholder: '' },
        };

        if (f.field_type === 'select') {
            field.options = (f.options || []).filter(Boolean);
            field.default_value = f.default_value || '';
        } else if (f.field_type === 'calculated') {
            field.formula = f.formula || '';
            field.decimal_places = f.decimal_places || 2;
        } else if (f.field_type === 'table') {
            field.columns = (f.columns || []).map(c => ({
                key: c.key || '',
                label: c.label || '',
                field_type: c.field_type || 'text',
                formula: c.formula || '',
            }));
        } else {
            field.default_value = f.default_value || '';
        }
        return field;
    });
    return fields;
}

async function saveTemplate() {
    const tplName = state.templateName || document.getElementById('templateName').value.trim();
    if (!tplName) {
        showToast('请输入模板名称', 'error');
        return;
    }
    state.templateName = tplName;

    // sync state from DOM
    syncAllFieldsFromDOM();

    if (state.fields.length === 0) {
        showToast('请至少添加一个字段', 'error');
        return;
    }

    showLoading('正在保存模板…');

    const payload = {
        template_name: state.templateName,
        source_docx: state.storedName,
        fields: collectFieldData(),
    };

    try {
        const resp = await fetch('/api/builder/save', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json', 'X-CSRF-Token': CSRF_TOKEN },
            body: JSON.stringify(payload),
        });
        const data = await resp.json();
        if (!data.success) {
            hideLoading();
            showToast(data.error || '保存失败', 'error');
            return;
        }
        showToast(data.message || '模板已保存', 'success');
        setTimeout(() => {
            window.location.href = data.redirect || '/templates';
        }, 800);
    } catch (err) {
        hideLoading();
        showToast('网络错误：' + err.message, 'error');
    }
}

function syncAllFieldsFromDOM() {
    // walk all field cards and sync label + required + type-specific data back to state
    const cards = getFieldCards();
    cards.forEach((card, domIdx) => {
        const idx = parseInt(card.dataset.fieldIndex);
        if (isNaN(idx) || idx >= state.fields.length) return;

        const labelInput = card.querySelector('.field-label-input');
        if (labelInput) state.fields[idx].label = labelInput.value.trim();

        const typeSelect = card.querySelector('.field-type-select');
        if (typeSelect) state.fields[idx].field_type = typeSelect.value;

        const reqCheck = card.querySelector('.field-required-check');
        if (reqCheck) state.fields[idx].required = reqCheck.checked;

        const optionsTa = card.querySelector('.field-options-input');
        if (optionsTa) state.fields[idx].options = optionsTa.value.split('\n').map(s => s.trim()).filter(Boolean);

        const formulaInput = card.querySelector('.field-formula-input');
        if (formulaInput) state.fields[idx].formula = formulaInput.value.trim();

        const decimalSel = card.querySelector('.field-decimal-select');
        if (decimalSel) state.fields[idx].decimal_places = parseInt(decimalSel.value) || 2;

        const defaultInput = card.querySelector('.field-default-input');
        if (defaultInput) state.fields[idx].default_value = defaultInput.value || defaultInput.textContent || '';

        // columns
        const colRows = card.querySelectorAll('.column-row');
        if (colRows.length > 0) {
            const columns = [];
            colRows.forEach(row => {
                const label = row.querySelector('.col-label-input')?.value?.trim() || '';
                const type = row.querySelector('.col-type-select')?.value || 'text';
                const formula = row.querySelector('.col-formula-input')?.value?.trim() || '';
                columns.push({ key: '', label: label, field_type: type, formula: formula });
            });
            state.fields[idx].columns = columns;
        }
    });
}

// ═══════════════════════════════════════════
//  Init
// ═══════════════════════════════════════════

function setupDropZone() {
    const zone = document.getElementById('dropZone');
    if (!zone) return;
    ['dragenter', 'dragover'].forEach(evt => {
        zone.addEventListener(evt, function(e) {
            e.preventDefault();
            zone.classList.add('dragover');
        });
    });
    ['dragleave', 'drop'].forEach(evt => {
        zone.addEventListener(evt, function(e) {
            e.preventDefault();
            zone.classList.remove('dragover');
        });
    });
    zone.addEventListener('drop', function(e) {
        const files = e.dataTransfer.files;
        if (files.length > 0) {
            document.getElementById('fileInput').files = files;
            uploadDocx(files[0]);
        }
    });
    zone.addEventListener('click', function() {
        document.getElementById('fileInput').click();
    });
}

document.addEventListener('DOMContentLoaded', function() {
    setupDropZone();

    // Preload from server if available
    const preload = window.__builder_preload;
    if (preload && preload.fields && preload.fields.length > 0) {
        state.fields = preload.fields.map((f, i) => {
            f.id = i;
            if (!f.key) f.key = makeFieldKey(f.label || '', 'field_' + i);
            return f;
        });
        state.rawName = preload.rawName || '';
        state.storedName = preload.storedName || '';
        fieldCounter = state.fields.length;

        if (state.rawName && !state.templateName) {
            state.templateName = state.rawName.replace(/\.docx$/i, '');
            document.getElementById('templateName').value = state.templateName;
        }
        if (state.storedName) {
            document.getElementById('dropZone').classList.add('hidden');
            document.getElementById('uploadStatus').classList.remove('hidden');
            document.getElementById('uploadStatusText').textContent =
                (state.rawName || state.storedName) + '  ·  检测到 ' + state.fields.length + ' 个字段';
        }
    }

    renderAllFields();
    renderPreview();
});
