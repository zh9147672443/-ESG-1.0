import re
import pandas as pd
from docx import Document
from config import MAIN_DOCX_PATH, SUPP_DOCX_PATH, OUTPUT_DIR

KEYWORDS = [
    "mean", "sd", "median", "max", "min", "correlation", "coefficient",
    "coefficients", "p-value", "p value", "r-squared", "r squared",
    "observations", "significant", "significance", "regression",
    "deficit", "index", "share", "model", "models", "sample", "tercile",
    "region", "robust", "iv", "2sls", "twfe", "did", "event-study",
    "event study", "hc3", "standard errors", "se", "estimate", "estimates"
]

EXCLUDE_STARTS = [
    "references",
    "appendix figure",
    "figure ",
    "notes.",
    "keywords:",
    "jel codes:"
]

NUMBER_RE = re.compile(r"""
    [-+]?\d*\.\d+     # 小数
    |[-+]?\d+         # 整数
    |\(\d*\.\d+\)     # 括号小数
    |\(\d+\)          # 括号整数
    |\d+%             # 百分数
""", re.VERBOSE)

def normalize_text(text: str) -> str:
    text = text.replace("\n", " ").replace("\t", " ").strip()
    text = re.sub(r"\s+", " ", text)
    return text

def classify_claim(text: str) -> str:
    t = text.lower()

    if any(x in t for x in ["r-squared", "coefficient", "coefficients", "regression", "hc3", "standard errors", "2sls", "twfe", "did"]):
        return "regression_or_model"
    if any(x in t for x in ["mean", "sd", "median", "max", "min", "sample"]):
        return "summary_stats"
    if "correlation" in t:
        return "correlation"
    if any(x in t for x in ["tercile", "region"]):
        return "group_stats"
    return "other_numeric_claim"

def should_keep_paragraph(text: str) -> bool:
    t = text.lower().strip()
    if not t:
        return False

    # 排除明显不需要核验的段落开头
    if any(t.startswith(x) for x in EXCLUDE_STARTS):
        return False

    # 至少有数字
    if not re.search(r"\d", t):
        return False

    # 至少有一个统计关键词
    if not any(k in t for k in KEYWORDS):
        return False

    return True

def extract_numeric_claims(docx_path, output_name):
    doc = Document(docx_path)
    rows = []

    for i, para in enumerate(doc.paragraphs, start=1):
        text = normalize_text(para.text)
        if not should_keep_paragraph(text):
            continue

        numbers = NUMBER_RE.findall(text)
        rows.append({
            "paragraph_index": i,
            "claim_type": classify_claim(text),
            "text": text,
            "numbers_found": " | ".join(numbers),
            "numbers_count": len(numbers)
        })

    df = pd.DataFrame(rows)
    out_path = OUTPUT_DIR / output_name
    df.to_excel(out_path, index=False)
    print(f"已输出: {out_path}")

def main():
    extract_numeric_claims(MAIN_DOCX_PATH, "main_doc_numeric_claims.xlsx")
    extract_numeric_claims(SUPP_DOCX_PATH, "supp_doc_numeric_claims.xlsx")

if __name__ == "__main__":
    main()