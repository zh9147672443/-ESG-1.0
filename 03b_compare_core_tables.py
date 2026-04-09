import re
import math
import pandas as pd
from pathlib import Path
from config import EXCEL_PATH, OUTPUT_DIR

# =========================
# 参数
# =========================
TOL = 0.02  # 数值容差，处理四舍五入


# =========================
# 基础工具函数
# =========================
def norm_text(x):
    if pd.isna(x):
        return ""
    s = str(x).strip().lower()
    s = s.replace("\n", " ").replace("\t", " ")
    s = s.replace("–", "-").replace("—", "-")
    s = s.replace("％", "%")
    s = re.sub(r"\s+", " ", s)
    return s


def norm_key(x):
    s = norm_text(x)
    s = s.replace("’", "'")
    s = re.sub(r"\s+", " ", s)
    return s


def to_num(x):
    if pd.isna(x):
        return None

    s = str(x).strip()
    s = s.replace(",", "")
    s = s.replace("%", "")
    s = s.replace("％", "")
    s = s.replace("−", "-")
    s = s.replace("–", "-").replace("—", "-")

    # 括号标准误这种 "(0.224)"
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1]

    try:
        return float(s)
    except Exception:
        return None


def compare_value(a, b, tol=TOL):
    na = to_num(a)
    nb = to_num(b)

    if na is not None and nb is not None:
        if math.isclose(na, nb, abs_tol=tol):
            return "Match"
        elif round(na, 2) == round(nb, 2):
            return "Rounded Match"
        else:
            return "Mismatch"

    sa = norm_text(a)
    sb = norm_text(b)
    return "Match" if sa == sb else "Mismatch"


# =========================
# 读取 Word 导出的表
# =========================
def load_doc_table(path: Path):
    df = pd.read_excel(path, header=None)
    df = df.dropna(how="all").dropna(axis=1, how="all")

    headers = []
    first_row = df.iloc[0].tolist()

    for i, v in enumerate(first_row):
        h = norm_text(v)
        if not h:
            h = f"col_{i}"
        headers.append(h)

    out = df.iloc[1:].copy()
    out.columns = headers
    out = out.dropna(how="all")
    out = out.reset_index(drop=True)
    return out


# =========================
# 读取 Excel sheet
# =========================
def load_excel_sheet(sheet_name: str):
    df = pd.read_excel(EXCEL_PATH, sheet_name=sheet_name)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df.columns = [norm_text(c) if norm_text(c) else f"col_{i}" for i, c in enumerate(df.columns)]
    df = df.reset_index(drop=True)
    return df


# =========================
# 列名别名映射
# 让 Word 表头 和 Excel 表头 对齐
# =========================
def apply_column_aliases(df: pd.DataFrame, table_label: str):
    rename_map = {}

    if table_label == "Main Table 1":
        rename_map = {
            "variable": "variable",
            "n": "n",
            "mean": "mean",
            "sd": "sd",
            "min": "min",
            "median": "median",
            "max": "max",
        }

    elif table_label == "Main Table 2":
        # 相关矩阵一般不需要这里特别处理
        rename_map = {}

    elif table_label == "Main Table 5":
        rename_map = {
            "clean-cooking tercile": "clean_tercile",
            "mean oop (%)": "oop_mean",
            "mean unpaid work (hours/day)": "unpaid_mean",
            "mean clean-cooking access (%)": "clean_mean",
            "n": "n",
        }

    elif table_label == "Main Table 6":
        rename_map = {
            "region": "region",
            "countries": "countries",
            "women unpaid work": "unpaid_mean",
            "clean-cooking access": "clean_mean",
            "oop share": "oop_mean",
            "energy-poverty index": "energy_mean",
        }

    new_cols = []
    for c in df.columns:
        cc = norm_text(c)
        new_cols.append(rename_map.get(cc, cc))

    df.columns = new_cols
    return df


# =========================
# 通用 keyed table 比对
# 适合 Table 1 / 5 / 6
# =========================
def compare_keyed_table(doc_file: str, sheet_name: str, table_label: str):
    doc_path = OUTPUT_DIR / doc_file
    if not doc_path.exists():
        raise FileNotFoundError(f"未找到 Word 导出表: {doc_path}")

    doc_df = load_doc_table(doc_path)
    xls_df = load_excel_sheet(sheet_name)

    doc_df = apply_column_aliases(doc_df, table_label)
    xls_df = apply_column_aliases(xls_df, table_label)

    doc_key_col = doc_df.columns[0]
    xls_key_col = xls_df.columns[0]

    doc_df["_key"] = doc_df[doc_key_col].map(norm_key)
    xls_df["_key"] = xls_df[xls_key_col].map(norm_key)

    common_cols = [
        c for c in doc_df.columns
        if c in xls_df.columns and c not in [doc_key_col, xls_key_col, "_key"]
    ]

    results = []

    doc_keys = set(doc_df["_key"])
    xls_keys = set(xls_df["_key"])
    common_keys = sorted(k for k in (doc_keys & xls_keys) if k)

    for key in common_keys:
        drow = doc_df.loc[doc_df["_key"] == key].iloc[0]
        xrow = xls_df.loc[xls_df["_key"] == key].iloc[0]

        for col in common_cols:
            dval = drow[col]
            xval = xrow[col]
            status = compare_value(dval, xval)

            results.append({
                "table": table_label,
                "doc_file": doc_file,
                "excel_sheet": sheet_name,
                "key": key,
                "column": col,
                "doc_value": dval,
                "excel_value": xval,
                "status": status
            })

    return pd.DataFrame(results)


# =========================
# 相关矩阵专用比对
# =========================
def compare_correlation_table():
    doc_file = "main_doc_table_2.xlsx"
    sheet_name = "correlation_matrix"
    table_label = "Main Table 2"

    doc_path = OUTPUT_DIR / doc_file
    if not doc_path.exists():
        raise FileNotFoundError(f"未找到 Word 导出表: {doc_path}")

    doc_df = load_doc_table(doc_path)
    xls_df = load_excel_sheet(sheet_name)

    doc_row_col = doc_df.columns[0]
    xls_row_col = xls_df.columns[0]

    doc_df["_row"] = doc_df[doc_row_col].map(norm_key)
    xls_df["_row"] = xls_df[xls_row_col].map(norm_key)

    doc_cols = [c for c in doc_df.columns if c not in [doc_row_col, "_row"]]
    xls_cols = [c for c in xls_df.columns if c not in [xls_row_col, "_row"]]
    common_cols = sorted(set(doc_cols) & set(xls_cols))
    common_rows = sorted(set(doc_df["_row"]) & set(xls_df["_row"]))

    results = []

    for r in common_rows:
        drow = doc_df.loc[doc_df["_row"] == r].iloc[0]
        xrow = xls_df.loc[xls_df["_row"] == r].iloc[0]

        for c in common_cols:
            dval = drow[c]
            xval = xrow[c]
            status = compare_value(dval, xval, tol=0.01)

            results.append({
                "table": table_label,
                "doc_file": doc_file,
                "excel_sheet": sheet_name,
                "key": r,
                "column": c,
                "doc_value": dval,
                "excel_value": xval,
                "status": status
            })

    return pd.DataFrame(results)


# =========================
# 汇总
# =========================
def build_summary(all_results: pd.DataFrame):
    summary = (
        all_results.groupby(["table", "status"])
        .size()
        .reset_index(name="count")
        .sort_values(["table", "status"])
    )
    return summary


# =========================
# 主程序
# 注意：
# Word 导出表序号 != 论文 Table 编号
# 这里用的是你当前文档的真实映射：
# main_doc_table_1 -> Table 1
# main_doc_table_2 -> Table 2
# main_doc_table_3 -> Table 5
# main_doc_table_4 -> Table 6
# =========================
def main():
    frames = []

    # Main Table 1
    frames.append(compare_keyed_table(
        doc_file="main_doc_table_1.xlsx",
        sheet_name="summary_statistics",
        table_label="Main Table 1"
    ))

    # Main Table 2
    frames.append(compare_correlation_table())

    # Main Table 5
    frames.append(compare_keyed_table(
        doc_file="main_doc_table_3.xlsx",
        sheet_name="tercile_statistics",
        table_label="Main Table 5"
    ))

    # Main Table 6
    frames.append(compare_keyed_table(
        doc_file="main_doc_table_4.xlsx",
        sheet_name="region_statistics",
        table_label="Main Table 6"
    ))

    all_results = pd.concat(frames, ignore_index=True)
    summary = build_summary(all_results)
    mismatches = all_results[all_results["status"] == "Mismatch"].copy()

    out_xlsx = OUTPUT_DIR / "compare_core_tables.xlsx"
    out_txt = OUTPUT_DIR / "compare_core_tables_summary.txt"

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        all_results.to_excel(writer, sheet_name="all_results", index=False)
        summary.to_excel(writer, sheet_name="summary", index=False)
        mismatches.to_excel(writer, sheet_name="mismatches", index=False)

    with open(out_txt, "w", encoding="utf-8") as f:
        f.write("=== 核心表格比对摘要 ===\n")
        for _, row in summary.iterrows():
            f.write(f"{row['table']} | {row['status']} | {row['count']}\n")
        f.write("\n")
        f.write(f"总条数: {len(all_results)}\n")
        f.write(f"Mismatch 条数: {len(mismatches)}\n")

    print(f"已输出: {out_xlsx}")
    print(f"已输出: {out_txt}")
    print("先打开 compare_core_tables_summary.txt 看每张表匹配了多少项。")


if __name__ == "__main__":
    main()