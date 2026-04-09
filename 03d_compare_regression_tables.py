import re
import math
import pandas as pd
from pathlib import Path
from config import EXCEL_PATH, OUTPUT_DIR

TOL = 0.02


# =========================
# 基础工具
# =========================
def norm_text(x):
    if pd.isna(x):
        return ""
    s = str(x).strip().lower()
    s = s.replace("\n", " ").replace("\t", " ")
    s = s.replace("–", "-").replace("—", "-").replace("−", "-")
    s = s.replace("％", "%")
    s = re.sub(r"\s+", " ", s)
    return s


def clean_numeric_text(x):
    if pd.isna(x):
        return ""
    s = str(x).strip()
    s = s.replace(",", "")
    s = s.replace("%", "")
    s = s.replace("％", "")
    s = s.replace("−", "-").replace("–", "-").replace("—", "-")
    s = s.replace("*", "")
    if s.startswith("(") and s.endswith(")"):
        s = s[1:-1]
    return s.strip()


def to_num(x):
    s = clean_numeric_text(x)
    if not s:
        return None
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


def normalize_term(term):
    t = norm_text(term)

    mapping = {
        "clean-cooking deficit": "clean_cooking_deficit",
        "clean cooking deficit": "clean_cooking_deficit",
        "women unpaid work": "female_unpaid_hours",
        "female unpaid work": "female_unpaid_hours",
        "female_unpaid_hours": "female_unpaid_hours",
        "electricity deficit": "electricity_deficit",
        "energy-poverty index": "energy_poverty_index",
        "energy poverty index": "energy_poverty_index",
        "energy_poverty_index": "energy_poverty_index",
        "observations": "observations",
        "r-squared": "r_squared",
        "r squared": "r_squared",
        "r_squared": "r_squared",
        "p-value": "p_value",
        "p value": "p_value",
        "p_value": "p_value",
        "coefficient": "coefficient",
        "se": "se",
    }

    return mapping.get(t, t)


def normalize_main_model(model):
    s = norm_text(model)
    m = re.search(r"(\d+)", s)
    return m.group(1) if m else s


def normalize_robust_model(model):
    s = norm_text(model)

    if "m4" in s:
        return "m4"
    if "m6" in s:
        return "m6"
    if "m8" in s:
        return "m8"
    if "m9" in s:
        return "m9"

    return s


def normalize_metric(metric):
    m = norm_text(metric)
    mapping = {
        "coefficient": "coefficient",
        "coef": "coefficient",
        "se": "se",
        "std_error": "se",
        "standard_error": "se",
        "p_value": "p_value",
        "p-value": "p_value",
        "value": "value",
    }
    return mapping.get(m, m)


# =========================
# 读取 Word 导出的表
# =========================
def load_doc_raw(path: Path):
    df = pd.read_excel(path, header=None)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df = df.reset_index(drop=True)
    return df


# =========================
# 解析 Word 主文 Table 3
# 文件：output/main_doc_table_5.xlsx
# =========================
def parse_doc_table3(path: Path):
    df = load_doc_raw(path)

    header = [norm_text(x) if norm_text(x) else f"col_{i}" for i, x in enumerate(df.iloc[0].tolist())]
    body = df.iloc[1:].copy()
    body.columns = header
    body = body.dropna(how="all").reset_index(drop=True)

    cols = list(body.columns)
    term_col = cols[0]

    # 找模型列：(1) (2) (3) ...
    model_positions = []
    for i, c in enumerate(cols[1:], start=1):
        if re.fullmatch(r"\(\d+\)", c):
            model_positions.append(i)

    records = []

    for _, row in body.iterrows():
        term_key = normalize_term(row[term_col])

        if not term_key:
            continue

        # 普通变量行：系数 + se
        if term_key not in ["observations", "r_squared"]:
            for pos in model_positions:
                model_key = normalize_main_model(cols[pos])
                coef_val = row.iloc[pos]

                se_val = None
                if pos + 1 < len(cols):
                    se_val = row.iloc[pos + 1]

                if norm_text(coef_val) == "" and norm_text(se_val) == "":
                    continue

                if norm_text(coef_val) != "":
                    records.append({
                        "table": "Main Table 3",
                        "model": model_key,
                        "term": term_key,
                        "metric": "coefficient",
                        "doc_value": coef_val,
                    })

                if se_val is not None and norm_text(se_val) != "":
                    records.append({
                        "table": "Main Table 3",
                        "model": model_key,
                        "term": term_key,
                        "metric": "se",
                        "doc_value": se_val,
                    })

        # observations / r_squared
        else:
            for pos in model_positions:
                model_key = normalize_main_model(cols[pos])
                val = row.iloc[pos]

                if norm_text(val) == "":
                    continue

                records.append({
                    "table": "Main Table 3",
                    "model": model_key,
                    "term": term_key,
                    "metric": "value",
                    "doc_value": val,
                })

    out = pd.DataFrame(records)
    out = out.drop_duplicates(subset=["table", "model", "term", "metric", "doc_value"])
    return out


# =========================
# 解析 Word 主文 Table 4
# 文件：output/main_doc_table_6.xlsx
# =========================
def parse_doc_table4(path: Path):
    df = load_doc_raw(path)

    header = [norm_text(x) if norm_text(x) else f"col_{i}" for i, x in enumerate(df.iloc[0].tolist())]
    body = df.iloc[1:].copy()
    body.columns = header
    body = body.dropna(how="all").reset_index(drop=True)

    # 预期列：model | term | coefficient | se | p-value
    model_col = body.columns[0]
    term_col = body.columns[1]
    coef_col = body.columns[2]
    se_col = body.columns[3] if len(body.columns) > 3 else None
    p_col = body.columns[4] if len(body.columns) > 4 else None

    records = []

    for _, row in body.iterrows():
        model_key = normalize_robust_model(row[model_col])
        term_key = normalize_term(row[term_col])

        if not model_key or not term_key:
            continue

        coef_val = row[coef_col]
        se_val = row[se_col] if se_col else None
        p_val = row[p_col] if p_col else None

        if norm_text(coef_val) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "coefficient",
                "doc_value": coef_val,
            })

        if se_val is not None and norm_text(se_val) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "se",
                "doc_value": se_val,
            })

        if p_val is not None and norm_text(p_val) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "p_value",
                "doc_value": p_val,
            })

    out = pd.DataFrame(records)
    out = out.drop_duplicates(subset=["table", "model", "term", "metric", "doc_value"])
    return out


# =========================
# Excel: regressions_long
# =========================
def load_regressions_long():
    xls = pd.ExcelFile(EXCEL_PATH)
    if "regressions_long" not in xls.sheet_names:
        raise ValueError(f"Excel 里没有 regressions_long。当前 sheet 有：{xls.sheet_names}")

    df = pd.read_excel(EXCEL_PATH, sheet_name="regressions_long")
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df.columns = [norm_text(c) for c in df.columns]

    col_model = None
    col_term = None
    col_coef = None
    col_se = None
    col_p = None
    col_n = None
    col_r2 = None

    for c in df.columns:
        if col_model is None and c == "model":
            col_model = c
        if col_term is None and c == "term":
            col_term = c
        if col_coef is None and ("coef" in c or "coefficient" in c or "estimate" in c):
            col_coef = c
        if col_se is None and (c == "se" or "std_error" in c or "standard_error" in c or "std error" in c):
            col_se = c
        if col_p is None and ("p_value" in c or "p-value" in c or c == "p"):
            col_p = c
        if col_n is None and (c == "n" or "observation" in c):
            col_n = c
        if col_r2 is None and ("r_squared" in c or "r-squared" in c or c == "r2"):
            col_r2 = c

    if not all([col_model, col_term, col_coef, col_se]):
        raise ValueError(
            f"regressions_long 列识别失败。\n"
            f"识别到：model={col_model}, term={col_term}, coefficient={col_coef}, se={col_se}\n"
            f"当前列：{list(df.columns)}"
        )

    records = []

    # 系数和SE：按每一行提取
    for _, row in df.iterrows():
        model_key = normalize_main_model(row[col_model])
        term_key = normalize_term(row[col_term])

        if norm_text(row[col_coef]) != "":
            records.append({
                "table": "Main Table 3",
                "model": model_key,
                "term": term_key,
                "metric": "coefficient",
                "excel_value": row[col_coef],
            })

        if norm_text(row[col_se]) != "":
            records.append({
                "table": "Main Table 3",
                "model": model_key,
                "term": term_key,
                "metric": "se",
                "excel_value": row[col_se],
            })

    # observations / r_squared：按 model 去重后提取
    if col_n or col_r2:
        model_summary = df[[c for c in [col_model, col_n, col_r2] if c is not None]].drop_duplicates(subset=[col_model])

        for _, row in model_summary.iterrows():
            model_key = normalize_main_model(row[col_model])

            if col_n and norm_text(row[col_n]) != "":
                records.append({
                    "table": "Main Table 3",
                    "model": model_key,
                    "term": "observations",
                    "metric": "value",
                    "excel_value": row[col_n],
                })

            if col_r2 and norm_text(row[col_r2]) != "":
                records.append({
                    "table": "Main Table 3",
                    "model": model_key,
                    "term": "r_squared",
                    "metric": "value",
                    "excel_value": row[col_r2],
                })

    out = pd.DataFrame(records)
    out = out.drop_duplicates(subset=["table", "model", "term", "metric", "excel_value"])
    return out


# =========================
# Excel: robustness_regressions
# =========================
def load_robustness_regressions():
    xls = pd.ExcelFile(EXCEL_PATH)
    if "robustness_regressions" not in xls.sheet_names:
        raise ValueError(f"Excel 里没有 robustness_regressions。当前 sheet 有：{xls.sheet_names}")

    df = pd.read_excel(EXCEL_PATH, sheet_name="robustness_regressions")
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df.columns = [norm_text(c) for c in df.columns]

    col_model = None
    col_term = None
    col_coef = None
    col_se = None
    col_p = None

    for c in df.columns:
        if col_model is None and "model" in c:
            col_model = c
        if col_term is None and ("term" in c or "variable" in c):
            col_term = c
        if col_coef is None and ("coef" in c or "coefficient" in c or "estimate" in c):
            col_coef = c
        if col_se is None and (c == "se" or "std_error" in c or "standard_error" in c or "std error" in c):
            col_se = c
        if col_p is None and ("p-value" in c or "p_value" in c or c == "p"):
            col_p = c

    if not all([col_model, col_term, col_coef, col_se]):
        raise ValueError(
            f"robustness_regressions 列识别失败。\n"
            f"识别到：model={col_model}, term={col_term}, coefficient={col_coef}, se={col_se}\n"
            f"当前列：{list(df.columns)}"
        )

    records = []

    for _, row in df.iterrows():
        model_key = normalize_robust_model(row[col_model])
        term_key = normalize_term(row[col_term])

        if norm_text(row[col_coef]) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "coefficient",
                "excel_value": row[col_coef],
            })

        if norm_text(row[col_se]) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "se",
                "excel_value": row[col_se],
            })

        if col_p and norm_text(row[col_p]) != "":
            records.append({
                "table": "Main Table 4",
                "model": model_key,
                "term": term_key,
                "metric": "p_value",
                "excel_value": row[col_p],
            })

    out = pd.DataFrame(records)
    out = out.drop_duplicates(subset=["table", "model", "term", "metric", "excel_value"])
    return out


# =========================
# 比对
# =========================
def compare_frames(doc_df: pd.DataFrame, xls_df: pd.DataFrame):
    doc_df = doc_df.copy()
    xls_df = xls_df.copy()

    doc_df["metric"] = doc_df["metric"].map(normalize_metric)
    xls_df["metric"] = xls_df["metric"].map(normalize_metric)

    merged = pd.merge(
        doc_df,
        xls_df,
        on=["table", "model", "term", "metric"],
        how="outer"
    )

    merged["status"] = merged.apply(
        lambda r: compare_value(r.get("doc_value"), r.get("excel_value")),
        axis=1
    )

    return merged


def build_summary(df):
    return (
        df.groupby(["table", "status"])
        .size()
        .reset_index(name="count")
        .sort_values(["table", "status"])
    )


# =========================
# 主程序
# =========================
def main():
    doc_t3_path = OUTPUT_DIR / "main_doc_table_5.xlsx"   # 实际是论文 Table 3
    doc_t4_path = OUTPUT_DIR / "main_doc_table_6.xlsx"   # 实际是论文 Table 4

    if not doc_t3_path.exists():
        raise FileNotFoundError(f"未找到 {doc_t3_path}")
    if not doc_t4_path.exists():
        raise FileNotFoundError(f"未找到 {doc_t4_path}")

    doc_t3 = parse_doc_table3(doc_t3_path)
    doc_t4 = parse_doc_table4(doc_t4_path)

    xls_t3 = load_regressions_long()
    xls_t4 = load_robustness_regressions()

    cmp_t3 = compare_frames(doc_t3, xls_t3)
    cmp_t4 = compare_frames(doc_t4, xls_t4)

    all_results = pd.concat([cmp_t3, cmp_t4], ignore_index=True)
    summary = build_summary(all_results)
    mismatches = all_results[all_results["status"] == "Mismatch"].copy()

    out_xlsx = OUTPUT_DIR / "compare_regression_tables.xlsx"
    out_txt = OUTPUT_DIR / "compare_regression_tables_summary.txt"

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        cmp_t3.to_excel(writer, sheet_name="table3_results", index=False)
        cmp_t4.to_excel(writer, sheet_name="table4_results", index=False)
        summary.to_excel(writer, sheet_name="summary", index=False)
        mismatches.to_excel(writer, sheet_name="mismatches", index=False)

    with open(out_txt, "w", encoding="utf-8") as f:
        f.write("=== 回归表比对摘要 ===\n")
        for _, row in summary.iterrows():
            f.write(f"{row['table']} | {row['status']} | {row['count']}\n")
        f.write("\n")
        f.write(f"总条数: {len(all_results)}\n")
        f.write(f"Mismatch 条数: {len(mismatches)}\n")

    print(f"已输出: {out_xlsx}")
    print(f"已输出: {out_txt}")
    print("先打开 compare_regression_tables_summary.txt")
    print("再看 compare_regression_tables.xlsx 里的 mismatches 工作表")


if __name__ == "__main__":
    main()