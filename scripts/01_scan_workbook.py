import pandas as pd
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
