import pandas as pd
from pathlib import Path
from config import OUTPUT_DIR

def main():
    files = sorted(OUTPUT_DIR.glob("main_doc_table_*.xlsx"))

    rows = []
    for f in files:
        try:
            df = pd.read_excel(f, header=None)
            df = df.dropna(how="all").dropna(axis=1, how="all")
            preview = ""
            if not df.empty:
                vals = df.iloc[0:3, 0:4].fillna("").astype(str).values.tolist()
                preview = " || ".join([" | ".join(r) for r in vals])
            rows.append({
                "file_name": f.name,
                "rows": df.shape[0],
                "cols": df.shape[1],
                "preview": preview[:300]
            })
        except Exception as e:
            rows.append({
                "file_name": f.name,
                "rows": "",
                "cols": "",
                "preview": f"ERROR: {e}"
            })

    out = pd.DataFrame(rows)
    out_path = OUTPUT_DIR / "main_doc_tables_preview.xlsx"
    out.to_excel(out_path, index=False)
    print(f"已输出: {out_path}")

if __name__ == "__main__":
    main()