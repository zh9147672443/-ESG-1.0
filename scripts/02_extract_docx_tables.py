from docx import Document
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
