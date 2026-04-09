from pathlib import Path
import shutil

# ========= 1. 项目根目录 =========
# 默认就是当前这个 PyCharm 项目根目录
ROOT = Path(__file__).resolve().parent

# ========= 2. 要创建的文件夹 =========
DIRS = [
    ROOT / "data",
    ROOT / "output",
    ROOT / "scripts",
]

# ========= 3. 要生成的基础文件 =========
FILES = {
    ROOT / "config.py": '''from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "output"
SCRIPTS_DIR = ROOT / "scripts"

EXCEL_PATH = DATA_DIR / "家庭ESG数据(1).xlsx"
MAIN_DOCX_PATH = DATA_DIR / "Gendered Energy Poverty, Women's Health Burden, and the ESG Governance Gap(1).docx"
SUPP_DOCX_PATH = DATA_DIR / "实证补充(1).docx"
''',

    ROOT / ".gitignore": '''.venv/
__pycache__/
.idea/
output/*.xlsx
output/*.csv
output/*.txt
output/*.log
''',

    ROOT / "README_project.txt": '''项目说明

1. data/
   放原始文件：
   - 家庭ESG数据(1).xlsx
   - Gendered Energy Poverty, Women's Health Burden, and the ESG Governance Gap(1).docx
   - 实证补充(1).docx

2. output/
   放程序输出结果：
   - workbook_inventory.xlsx
   - compare_report.xlsx
   - compare_report.txt

3. scripts/
   放后续正式处理脚本

建议流程：
step1 先运行 setup_project.py 建立项目结构
step2 把原始 Excel 和 Word 文件放进 data/
step3 再写读取和校验脚本
''',

    ROOT / "scripts" / "01_scan_workbook.py": '''import pandas as pd
from config import EXCEL_PATH, OUTPUT_DIR

def main():
    xls = pd.ExcelFile(EXCEL_PATH)
    rows = []

    for sheet in xls.sheet_names:
        df = pd.read_excel(EXCEL_PATH, sheet_name=sheet)
        rows.append({
            "sheet_name": sheet,
            "rows": df.shape[0],
            "cols": df.shape[1],
            "columns_preview": " | ".join(map(str, df.columns[:15]))
        })

    out = pd.DataFrame(rows)
    out_path = OUTPUT_DIR / "workbook_inventory.xlsx"
    out.to_excel(out_path, index=False)
    print(f"已输出: {out_path}")

if __name__ == "__main__":
    main()
''',

    ROOT / "scripts" / "02_extract_docx_tables.py": '''from docx import Document
import pandas as pd
from config import MAIN_DOCX_PATH, SUPP_DOCX_PATH, OUTPUT_DIR

def extract_tables(docx_path, prefix):
    doc = Document(docx_path)
    summary = []

    for i, table in enumerate(doc.tables, start=1):
        rows = []
        for row in table.rows:
            rows.append([cell.text.strip() for cell in row.cells])

        df = pd.DataFrame(rows)
        out_path = OUTPUT_DIR / f"{prefix}_table_{i}.xlsx"
        df.to_excel(out_path, index=False, header=False)

        summary.append({
            "docx": docx_path.name,
            "table_index": i,
            "rows": len(rows),
            "cols": len(rows[0]) if rows else 0,
            "output_file": out_path.name
        })

    return summary

def main():
    all_info = []
    all_info.extend(extract_tables(MAIN_DOCX_PATH, "main_doc"))
    all_info.extend(extract_tables(SUPP_DOCX_PATH, "supp_doc"))

    info_df = pd.DataFrame(all_info)
    out_path = OUTPUT_DIR / "docx_tables_inventory.xlsx"
    info_df.to_excel(out_path, index=False)
    print(f"已输出: {out_path}")

if __name__ == "__main__":
    main()
''',

    ROOT / "scripts" / "03_compare_rules.py": '''# 这里后面写论文表格和 Excel sheet 的映射规则

TABLE_MAP = {
    "Table 1": {"excel_sheet": "summary_statistics"},
    "Table 2": {"excel_sheet": "correlation_matrix"},
    "Table 3": {"excel_sheet": "main_regressions"},
    "Table 4": {"excel_sheet": "robustness_regressions"},
}
''',

    ROOT / "scripts" / "04_generate_report.py": '''print("这里后面写最终比对报告生成逻辑")'''
}


def ensure_dirs():
    for d in DIRS:
        d.mkdir(parents=True, exist_ok=True)
        print(f"[已创建文件夹] {d}")


def ensure_files():
    for file_path, content in FILES.items():
        file_path.parent.mkdir(parents=True, exist_ok=True)
        if not file_path.exists():
            file_path.write_text(content, encoding="utf-8")
            print(f"[已创建文件] {file_path}")
        else:
            print(f"[已存在，跳过] {file_path}")


def copy_user_files():
    print("\\n现在可以把你的原始文件复制到 data 文件夹。")
    print("如果你现在就想自动复制，请把文件完整路径逐个粘贴进来。")
    print("一行一个，直接回车结束。")
    print("例如：D:\\\\桌面\\\\家庭ESG数据(1).xlsx")
    print("-" * 60)

    paths = []
    while True:
        p = input("文件路径：").strip().strip('"')
        if not p:
            break
        paths.append(Path(p))

    if not paths:
        print("你这一步选择了不自动复制。")
        print(f"请手动把文件放到：{ROOT / 'data'}")
        return

    data_dir = ROOT / "data"
    for src in paths:
        if not src.exists():
            print(f"[未找到文件，跳过] {src}")
            continue
        dst = data_dir / src.name
        shutil.copy2(src, dst)
        print(f"[已复制] {src} -> {dst}")


def main():
    print("=" * 60)
    print("开始初始化项目结构")
    print("=" * 60)

    ensure_dirs()
    ensure_files()
    copy_user_files()

    print("\\n初始化完成。")
    print("你现在应该能看到这些目录：")
    print(f"1. {ROOT / 'data'}")
    print(f"2. {ROOT / 'output'}")
    print(f"3. {ROOT / 'scripts'}")
    print("\\n下一步：把原始 Excel 和 Word 文件放进 data 文件夹。")


if __name__ == "__main__":
    main()