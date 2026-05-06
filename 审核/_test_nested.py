import os, sys
sys.path.insert(0, r'C:\Users\xiaohe\OneDrive\桌面\Claude code')
from importlib import reload

# Use the fixed script's functions directly
import importlib.util
spec = importlib.util.spec_from_file_location("word_tool", r"C:\Users\xiaohe\OneDrive\桌面\Claude code\word替换工具.py")
tool = importlib.util.module_from_spec(spec)
spec.loader.exec_module(tool)

# Test on the new file with nested tables
d = r'C:\Users\xiaohe\OneDrive\桌面\Claude code\新建文件夹\文件内容替换'
xlsx_path = None
for f in os.listdir(d):
    if f.endswith('.xlsx'):
        xlsx_path = os.path.join(d, f)
        break

mapping = tool.load_mapping(xlsx_path)
print(f"Mapping loaded: {len(mapping)} entries")
print(f"Has 公司名称*: {('公司名称*' in mapping)}")

# Test on the problematic file
test_file = os.path.join(d, '11-08-01现场审核清单和记录.docx')
out_file = os.path.join(d, '_test_output.docx')

count = tool.process_document(test_file, out_file, mapping)
print(f"Replacements in 11-08-01: {count}")

# Check if 公司名称* was replaced
from docx import Document
doc = Document(out_file)
found_remaining = False
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            if '公司名称*' in cell.text:
                print(f"  STILL HAS 公司名称* in cell!")
                found_remaining = True
            # Check nested tables too
            for nt in cell.tables:
                for nr in nt.rows:
                    for nc in nr.cells:
                        if '公司名称*' in nc.text:
                            print(f"  STILL HAS 公司名称* in nested table!")
                            found_remaining = True

if not found_remaining:
    print("SUCCESS: 公司名称* was replaced!")

# Check what it was replaced with
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            if '无锡市传渝' in cell.text:
                print(f"  Found replacement: {cell.text[:100]}")
            for nt in cell.tables:
                for nr in nt.rows:
                    for nc in nr.cells:
                        if '无锡市传渝' in nc.text:
                            print(f"  Found in nested table: {nc.text[:100]}")

# Cleanup test output
os.remove(out_file)
