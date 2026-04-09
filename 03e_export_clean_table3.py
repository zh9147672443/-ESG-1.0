import pandas as pd
from config import EXCEL_PATH, OUTPUT_DIR

def fmt_coef(x, stars=""):
    if pd.isna(x):
        return ""
    return f"{x:.3f}{stars}"

def fmt_se(x):
    if pd.isna(x):
        return ""
    return f"({x:.3f})"

def pretty_term(term):
    mapping = {
        "clean_cooking_deficit": "Clean-cooking deficit",
        "female_unpaid_hours": "Women unpaid work",
        "electricity_deficit": "Electricity deficit",
        "energy_poverty_index": "Energy-poverty index",
    }
    return mapping.get(term, term)

def main():
    df = pd.read_excel(EXCEL_PATH, sheet_name="regressions_long")

    # 只保留主文 Table 3 应出现的模型
    keep_models = ["M1", "M2", "M3", "M4", "M5", "M6"]
    df = df[df["model"].isin(keep_models)].copy()

    model_order = ["M1", "M2", "M3", "M4", "M5", "M6"]
    term_order = [
        "clean_cooking_deficit",
        "female_unpaid_hours",
        "electricity_deficit",
        "energy_poverty_index",
    ]

    rows = []

    # 系数行 + SE行
    for term in term_order:
        coef_row = {"Term": pretty_term(term)}
        se_row = {"Term": ""}

        for m in model_order:
            sub = df[(df["model"] == m) & (df["term"] == term)]
            if sub.empty:
                coef_row[m] = ""
                se_row[m] = ""
            else:
                coef = sub["coefficient"].iloc[0]
                se = sub["std_error"].iloc[0]
                stars = str(sub["stars"].iloc[0]) if "stars" in sub.columns and pd.notna(sub["stars"].iloc[0]) else ""

                coef_row[m] = fmt_coef(coef, stars)
                se_row[m] = fmt_se(se)

        rows.append(coef_row)
        rows.append(se_row)

    # Observations
    obs_row = {"Term": "Observations"}
    for m in model_order:
        sub = df[df["model"] == m]
        obs_row[m] = int(sub["n"].iloc[0]) if not sub.empty else ""
    rows.append(obs_row)

    # R-squared
    r2_row = {"Term": "R-squared"}
    for m in model_order:
        sub = df[df["model"] == m]
        r2_row[m] = f"{sub['r_squared'].iloc[0]:.3f}" if not sub.empty else ""
    rows.append(r2_row)

    out = pd.DataFrame(rows)
    out = out[["Term"] + model_order]

    out_path = OUTPUT_DIR / "clean_table3_from_excel.xlsx"
    out.to_excel(out_path, index=False)

    print(f"已输出: {out_path}")

if __name__ == "__main__":
    main()