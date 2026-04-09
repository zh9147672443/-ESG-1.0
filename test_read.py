import pandas as pd
from docx import Document
from config import EXCEL_PATH, MAIN_DOCX_PATH, SUPP_DOCX_PATH

print("=== 文件存在性检查 ===")
print("Excel exists:", EXCEL_PATH.exists(), EXCEL_PATH)
print("Main doc exists:", MAIN_DOCX_PATH.exists(), MAIN_DOCX_PATH)
print("Supp doc exists:", SUPP_DOCX_PATH.exists(), SUPP_DOCX_PATH)

print("\n=== Excel 测试 ===")
if EXCEL_PATH.exists():
    xls = pd.ExcelFile(EXCEL_PATH)
    print("sheet 数量:", len(xls.sheet_names))
    for s in xls.sheet_names:
        print(" -", s)

print("\n=== Word 主文测试 ===")
if MAIN_DOCX_PATH.exists():
    doc = Document(MAIN_DOCX_PATH)
    print("主文段落数:", len(doc.paragraphs))
    print("主文表格数:", len(doc.tables))

print("\n=== Word 补充文档测试 ===")
if SUPP_DOCX_PATH.exists():
    doc2 = Document(SUPP_DOCX_PATH)
    print("补充段落数:", len(doc2.paragraphs))
    print("补充表格数:", len(doc2.tables))