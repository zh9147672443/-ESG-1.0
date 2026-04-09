import re
import pandas as pd
from config import OUTPUT_DIR

MAIN_RAW = OUTPUT_DIR / "main_doc_numeric_claims.xlsx"
SUPP_RAW = OUTPUT_DIR / "supp_doc_numeric_claims.xlsx"

STRONG_KEEP_WORDS = [
    "mean", "sd", "median", "max", "min",
    "coefficient", "coefficients", "r-squared", "r squared",
    "observations", "significant", "p-value", "p value",
    "hc3", "standard errors", "2sls", "twfe", "did",
    "first stage", "reduced form", "event-study", "event study",
    "tercile", "regional means", "leave-one-out", "winsorized",
    "robust regression", "energy-poverty index", "clean-cooking deficit"
]

DROP_IF_CONTAINS = [
    "references",
    "section ",
    "figure ",
    "appendix figure",
    "keywords:",
    "jel codes:",
    "related literature"
]

def normalize_text(text):
    text = str(text).strip()
    text = re.sub(r"\s+", " ", text)
    return text

def is_heading_like(text):
    t = text.strip().lower()
    if re.fullmatch(r"\d+(\.\d+)?[a-zA-Z]?", t):
        return True
    if re.fullmatch(r"\d+(\.\d+)?\s+.+", t):
        return True
    return False

def citation_year_count(text):
    return len(re.findall(r"\((19|20)\d{2}\)", text))

def should_keep(row):
    text = normalize_text(row["text"])
    t = text.lower()

    if not text:
        return False

    if any(x in t for x in DROP_IF_CONTAINS):
        return False

    if is_heading_like(text):
        return False

    # Table 标题保留
    if t.startswith("table "):
        return True

    # 过多文献年份，通常是文献综述，不保留
    if citation_year_count(text) >= 3:
        return False

    # 只保留强结果句
    if any(word in t for word in STRONG_KEEP_WORDS):
        return True

    return False

def clean_file(input_path, output_path):
    df = pd.read_excel(input_path)
    df["text"] = df["text"].astype(str).map(normalize_text)
    cleaned = df[df.apply(should_keep, axis=1)].copy()
    cleaned.to_excel(output_path, index=False)
    print(f"已输出: {output_path}")

def main():
    clean_file(MAIN_RAW, OUTPUT_DIR / "main_doc_numeric_claims_clean.xlsx")
    clean_file(SUPP_RAW, OUTPUT_DIR / "supp_doc_numeric_claims_clean.xlsx")

if __name__ == "__main__":
    main()