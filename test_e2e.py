"""Full end-to-end test: load template, apply all fields, verify output"""
import glob, os, sys, json
sys.path.insert(0, os.path.dirname(__file__))
import docx_builder
import field_eval
from docx import Document
from docx.oxml.ns import qn

if __name__ != '__main__':
    import unittest
    raise unittest.SkipTest('test_e2e.py 是脚本式集成测试，请用 python test_e2e.py 直接运行')

BASE = os.path.dirname(__file__)

# 1. Load template
template_candidates = [
    os.path.join(BASE, 'templates', 'Template1_Test.contract-template'),
    os.path.join(BASE, 'templates', '订货.contract-template'),
]
tpl_path = next((p for p in template_candidates if os.path.exists(p)), None)
if tpl_path is None:
    available = sorted(glob.glob(os.path.join(BASE, 'templates', '*.contract-template')))
    if not available:
        print('No contract template found.')
        sys.exit(1)
    tpl_path = available[0]
with open(tpl_path, 'r', encoding='utf-8') as f:
    tpl = json.load(f)

print(f"Template: {tpl['template_name']}")
fields = tpl['fields']

# 2. Simulate field values (user input)
field_values = {}
for idx, f in enumerate(fields):
    fid = f.get('id', idx)
    key = f['key']
    if f['field_type'] == 'table':
        # Simulate one row of table data
        row = {}
        for c in f.get('columns', []):
            row[c['key']] = f'{c["label"]}_测试'
        field_values[key] = [row]
    else:
        field_values[key] = f'接报_{key}'

print(f"\nField values:")
for k, v in field_values.items():
    print(f"  {k}: {v}")

# 3. Open source docx and apply fields
src = tpl.get('source_docx', '')
src_path = os.path.join(BASE, 'uploads', src)
if not os.path.exists(src_path):
    print(f"\nSource docx not found: {src_path}")
    sys.exit(1)

doc = Document(src_path)

ordered_fields = field_eval.sort_fields_by_dependency(fields)

print(f"\nApplying {len(ordered_fields)} fields in order:")
for field in ordered_fields:
    ftype = field['field_type']
    key = field['key']
    location = field.get('location', {})
    print(f"  [{field.get('id', '?')}] {key} ({ftype}) loc={location}")

    if ftype == 'table':
        try:
            docx_builder.apply_table_field(doc, field, field_values.get(key, []))
            print("    [OK] table done")
        except Exception as e:
            print(f"    [ERR] {e}")
    else:
        try:
            docx_builder.apply_text_field(doc, location, field_values.get(key, ''), field.get('label', ''), key)
            print(f"    [OK] '{field_values.get(key, '')}' written")
        except Exception as e:
            print(f"    [ERR] {e}")
            import traceback
            traceback.print_exc()

# 4. Verify output
print(f"\n--- Verification ---")

# Read P[0]
body = doc.element.body
p0_text = ''.join(t.text or '' for t in body[0].iter(qn('w:t')))
print(f"P[0]: \"{p0_text}\"")

if '接报_密级' in p0_text:
    print("  [OK] '密级' replaced")
else:
    print("  [FAIL] '密级' NOT replaced!")

if '接报_合同编号' in p0_text:
    print("  [OK] '合同编号' replaced")
else:
    print("  [FAIL] '合同编号' NOT replaced!")

# Check P[5] for 合同名称
p5 = body
p5_idx = 0
for child in body:
    tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
    if tag == 'p':
        if p5_idx == 5:
            p5_text = ''.join(t.text or '' for t in child.iter(qn('w:t')))
            print(f"P[5]: \"{p5_text}\"")
            if '接报_合同名称' in p5_text:
                print("  [OK] '合同名称' replaced")
            else:
                print("  [FAIL] '合同名称' NOT replaced!")
            break
        p5_idx += 1

# 5. Save output
output_path = os.path.join(BASE, 'output', 'test_verify_output.docx')
doc.save(output_path)
print(f"\nOutput saved: {output_path}")
print("DONE")
