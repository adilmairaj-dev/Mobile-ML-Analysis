"""
Mobile Sales Dataset - Comprehensive Data Analysis
Answers all 10 questions from MOBILE 10 QUESTIONS.pdf
"""

from pathlib import Path
import re
import zipfile
import xml.etree.ElementTree as ET

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
DATASET_PATH = PROJECT_ROOT / "ORIGINAL-DATASET" / "Mobile_Dataset.xlsx"
REPORT_PATH = SCRIPT_DIR / "analysis_report.txt"


# ---------------------------------------------------------------------------
# Excel loader (uses pandas/openpyxl if available, otherwise stdlib fallback)
# ---------------------------------------------------------------------------
def _col_to_idx(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def load_dataset(xlsx_path: Path = DATASET_PATH, sheet_name: str = "Sales") -> pd.DataFrame:
    """Load the Excel dataset with a pure-stdlib fallback when openpyxl is absent."""
    try:
        return pd.read_excel(xlsx_path, sheet_name=sheet_name)
    except ImportError:
        pass

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(xlsx_path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = wb.findall(".//m:sheets/m:sheet", ns)
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {r.attrib["Id"]: r.attrib["Target"] for r in rels}

        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", ns):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))

        rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        target_sheet = None
        for s in sheets:
            if s.attrib.get("name") == sheet_name:
                target_sheet = s
                break
        if target_sheet is None:
            target_sheet = sheets[0]

        target = rid_to_target[target_sheet.attrib[rel_attr]]
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")

        root = ET.fromstring(z.read(target))
        rows = []
        max_col = 0
        for row in root.findall(".//m:sheetData/m:row", ns):
            rdict = {}
            for c in row.findall("m:c", ns):
                ref = c.attrib["r"]
                ci = _col_to_idx(re.match(r"[A-Z]+", ref).group(0))
                max_col = max(max_col, ci + 1)
                cell_type = c.attrib.get("t")
                v = c.find("m:v", ns)
                if v is None:
                    is_el = c.find("m:is", ns)
                    val = (
                        "".join(x.text or "" for x in is_el.findall(".//m:t", ns))
                        if is_el is not None
                        else None
                    )
                elif cell_type == "s":
                    val = shared_strings[int(v.text)]
                elif cell_type == "b":
                    val = bool(int(v.text))
                else:
                    try:
                        fv = float(v.text)
                        val = int(fv) if fv.is_integer() else fv
                    except ValueError:
                        val = v.text
                rdict[ci] = val
            rows.append(rdict)

        data = [[r.get(i) for i in range(max_col)] for r in rows]
        return pd.DataFrame(data[1:], columns=data[0])


# ---------------------------------------------------------------------------
# Cleaning & Feature Engineering
# ---------------------------------------------------------------------------
STANDARD_MEMORY_GB = {1, 1.5, 2, 3, 4, 6, 8, 12, 16}
STANDARD_STORAGE_GB = {2, 4, 8, 16, 32, 64, 128, 256, 512, 1024}


def clean_dataset(raw_df: pd.DataFrame) -> pd.DataFrame:
    df = raw_df.copy()

    # Clean whitespace in text columns
    for col in ["Brands", "Models", "Colors", "Mobile"]:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)

    # Coerce numeric columns
    for col in ["Memory", "Storage", "Selling Price", "Original Price", "Discount", "Rating"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    if "R" in df.columns:
        df["R"] = pd.to_numeric(df["R"], errors="coerce")

    # Normalize Storage == 1 (1 TB flagships: iPhone 13 Pro / Pro Max, Galaxy S10 Plus) -> 1024 GB
    df.loc[(df["Storage"] == 1) & (df["Selling Price"] >= 100000), "Storage"] = 1024

    # Derived columns
    df["Model_Key"] = df["Brands"] + " " + df["Models"]
    df["Discount_Pct"] = np.where(
        df["Original Price"] > 0, (df["Discount"] / df["Original Price"]) * 100.0, 0.0
    )
    df["Has_Standard_Specs"] = (
        df["Memory"].isin(STANDARD_MEMORY_GB) & df["Storage"].isin(STANDARD_STORAGE_GB)
    )
    return df


def minmax(series: pd.Series) -> pd.Series:
    rng = series.max() - series.min()
    if rng == 0:
        return pd.Series(0.5, index=series.index)
    return (series - series.min()) / rng


# ---------------------------------------------------------------------------
# Individual Question Analyses
# ---------------------------------------------------------------------------
def answer_q1(df: pd.DataFrame) -> dict:
    total_listings = df["Brands"].value_counts()
    distinct_models = df.groupby("Brands")["Models"].nunique().sort_values(ascending=False)
    summary = pd.DataFrame({
        "Total_Listings": total_listings,
        "Distinct_Models": distinct_models,
    }).sort_values("Total_Listings", ascending=False)
    return {"summary": summary}


def answer_q2(df: pd.DataFrame) -> pd.DataFrame:
    # Deduplicate by Brand + Model (take highest selling price variant for each model)
    top10 = (
        df.sort_values(["Selling Price", "Rating"], ascending=[False, False])
        .drop_duplicates(subset=["Brands", "Models"])
        .head(10)[["Brands", "Models", "Memory", "Storage", "Selling Price", "Original Price", "Rating"]]
        .reset_index(drop=True)
    )
    top10.index += 1
    return top10


def answer_q3(df: pd.DataFrame) -> pd.DataFrame:
    res = (
        df.groupby("Brands")
        .agg(
            Count=("Selling Price", "count"),
            Avg_Selling_Price=("Selling Price", "mean"),
            Median_Selling_Price=("Selling Price", "median"),
            Min_Price=("Selling Price", "min"),
            Max_Price=("Selling Price", "max"),
        )
        .sort_values("Avg_Selling_Price", ascending=False)
    )
    return res


def answer_q4(df: pd.DataFrame) -> pd.DataFrame:
    res = (
        df.groupby("Brands")
        .agg(
            Count=("Discount", "count"),
            Avg_Discount=("Discount", "mean"),
            Avg_Discount_Pct=("Discount_Pct", "mean"),
            Max_Discount=("Discount", "max"),
            Pct_Models_Discounted=("Discount", lambda s: (s > 0).mean() * 100.0),
        )
        .sort_values("Avg_Discount", ascending=False)
    )
    return res


def answer_q5(df: pd.DataFrame) -> dict:
    res = (
        df.groupby("Brands")
        .agg(
            Count=("Rating", "count"),
            Avg_Rating=("Rating", "mean"),
            Avg_Selling_Price=("Selling Price", "mean"),
        )
        .sort_values("Avg_Rating", ascending=False)
    )
    corr = res["Avg_Rating"].corr(res["Avg_Selling_Price"])
    return {"summary": res, "correlation": corr}


def answer_q6(df: pd.DataFrame) -> dict:
    std_df = df[df["Storage"].isin(STANDARD_STORAGE_GB)].copy()
    std_summary = (
        std_df.groupby("Storage")
        .agg(
            Count=("Selling Price", "count"),
            Avg_Selling_Price=("Selling Price", "mean"),
            Median_Selling_Price=("Selling Price", "median"),
            Std_Selling_Price=("Selling Price", "std"),
            Avg_Rating=("Rating", "mean"),
        )
        .sort_index()
    )
    non_std_count = int((~df["Storage"].isin(STANDARD_STORAGE_GB)).sum())
    corr_pearson = std_df["Storage"].corr(std_df["Selling Price"])
    corr_spearman = std_df["Storage"].corr(std_df["Selling Price"], method="spearman")
    return {
        "summary": std_summary,
        "non_std_count": non_std_count,
        "corr_pearson": corr_pearson,
        "corr_spearman": corr_spearman,
    }


def answer_q7(df: pd.DataFrame) -> pd.DataFrame:
    top10 = (
        df[df["Discount"] > 0]
        .sort_values(["Discount", "Discount_Pct"], ascending=[False, False])
        .drop_duplicates(subset=["Brands", "Models"])
        .head(10)[["Brands", "Models", "Original Price", "Selling Price", "Discount", "Discount_Pct", "Rating"]]
        .reset_index(drop=True)
    )
    top10.index += 1
    return top10


def answer_q8(df: pd.DataFrame, min_count: int = 10) -> pd.DataFrame:
    std_df = df[df["Has_Standard_Specs"]].copy()
    combo = (
        std_df.groupby(["Memory", "Storage"])
        .agg(
            Count=("Selling Price", "count"),
            Avg_Selling_Price=("Selling Price", "mean"),
            Median_Selling_Price=("Selling Price", "median"),
            Avg_Rating=("Rating", "mean"),
        )
        .reset_index()
    )
    combo = combo[combo["Count"] >= min_count].copy()
    combo["Price_Score"] = 1.0 - minmax(combo["Avg_Selling_Price"])
    combo["Rating_Score"] = minmax(combo["Avg_Rating"])
    combo["Balance_Score"] = (0.5 * combo["Rating_Score"] + 0.5 * combo["Price_Score"]) * 100.0
    combo["Config"] = combo["Memory"].apply(lambda x: f"{x:g}GB") + " / " + combo["Storage"].apply(lambda x: f"{int(x)}GB")
    combo = combo.sort_values("Balance_Score", ascending=False).reset_index(drop=True)
    combo.index += 1
    return combo


def answer_q9(df: pd.DataFrame) -> pd.DataFrame:
    # Use clean standard-spec rows with valid non-negative discount; deduplicate by model+memory+storage
    clean = df[df["Has_Standard_Specs"] & (df["Discount"] >= 0)].copy()
    dedup = (
        clean.sort_values(["Rating", "Discount_Pct", "Selling Price"], ascending=[False, False, True])
        .drop_duplicates(subset=["Brands", "Models", "Memory", "Storage"])
        .copy()
    )

    # Min-max normalize all 5 factors
    dedup["n_rating"] = minmax(dedup["Rating"])
    dedup["n_price_inv"] = 1.0 - minmax(dedup["Selling Price"])
    dedup["n_storage"] = minmax(dedup["Storage"])
    dedup["n_memory"] = minmax(dedup["Memory"])
    dedup["n_discount_pct"] = minmax(dedup["Discount_Pct"])

    # Weighted Value Score (0-100):
    #   30% Customer Rating + 25% Affordability (inverse price)
    #   + 15% Storage + 15% Memory + 15% Discount %
    dedup["Value_Score"] = (
        0.30 * dedup["n_rating"]
        + 0.25 * dedup["n_price_inv"]
        + 0.15 * dedup["n_storage"]
        + 0.15 * dedup["n_memory"]
        + 0.15 * dedup["n_discount_pct"]
    ) * 100.0

    top10 = (
        dedup.sort_values("Value_Score", ascending=False)
        .head(10)[[
            "Brands", "Models", "Memory", "Storage",
            "Selling Price", "Original Price", "Discount", "Discount_Pct", "Rating", "Value_Score"
        ]]
        .reset_index(drop=True)
    )
    top10.index += 1
    return top10


def answer_q10(df: pd.DataFrame) -> dict:
    # Define "Good Product" using median Rating threshold (>= 4.3) for a balanced binary target.
    # Also compute sensitivity against the existing sheet column R == 5 (Rating > 4.0).
    clean = df[df["Has_Standard_Specs"] & (df["Discount"] >= 0)].copy()
    clean["Good_Product"] = (clean["Rating"] >= 4.3).astype(int)
    clean["Good_Product_R5"] = (clean["Rating"] > 4.0).astype(int)

    features = ["Rating", "Selling Price", "Original Price", "Storage", "Memory", "Discount", "Discount_Pct"]
    corr_rows = []
    for f in features:
        corr_rows.append({
            "Feature": f,
            "Pearson_r": clean[f].corr(clean["Good_Product"]),
            "Spearman_rho": clean[f].corr(clean["Good_Product"], method="spearman"),
            "Pearson_r_vs_R5": clean[f].corr(clean["Good_Product_R5"]),
            "Mean_Good": clean.loc[clean["Good_Product"] == 1, f].mean(),
            "Mean_Not_Good": clean.loc[clean["Good_Product"] == 0, f].mean(),
        })
    corr_df = pd.DataFrame(corr_rows).sort_values("Pearson_r", key=lambda s: s.abs(), ascending=False).reset_index(drop=True)
    return {
        "df": clean,
        "corr_table": corr_df,
        "good_count": int(clean["Good_Product"].sum()),
        "total_count": len(clean),
        "good_pct": float(clean["Good_Product"].mean() * 100.0),
    }


# ---------------------------------------------------------------------------
# Main report runner
# ---------------------------------------------------------------------------
def build_report(raw_df: pd.DataFrame, df: pd.DataFrame) -> str:
    lines = []
    add = lines.append

    add("=" * 78)
    add("MOBILE SALES DATASET - DATA ANALYSIS REPORT")
    add("=" * 78)
    add(f"Source file       : {DATASET_PATH}")
    add(f"Rows x Columns    : {raw_df.shape[0]} rows x {raw_df.shape[1]} columns")
    add(f"Exact duplicates  : {raw_df.duplicated().sum()}")
    add(f"Missing values    : {int(df[['Brands','Models','Memory','Storage','Selling Price','Original Price','Discount','Rating']].isna().sum().sum())} "
        f"(1 blank Memory cell coerced to NaN)")
    add(f"Standard-spec rows: {int(df['Has_Standard_Specs'].sum())} / {len(df)} "
        f"(excludes MB-scale/artifact Memory & non-standard Storage rows; 14 '1 TB' rows mapped to 1024 GB)")
    add(f"Unique brands     : {df['Brands'].nunique()}")
    add(f"Unique models     : {df['Model_Key'].nunique()}")
    add(f"Negative discounts: {int((df['Discount'] < 0).sum())}")
    add(f"Discounted rows   : {int((df['Discount'] > 0).sum())} ({(df['Discount'] > 0).mean() * 100:.1f}%)")
    add(f"Price range (INR) : {df['Selling Price'].min():,.0f} - {df['Selling Price'].max():,.0f} "
        f"(mean {df['Selling Price'].mean():,.2f}, median {df['Selling Price'].median():,.0f})")
    add(f"Rating range      : {df['Rating'].min():.1f} - {df['Rating'].max():.1f} "
        f"(mean {df['Rating'].mean():.2f}, median {df['Rating'].median():.1f})")
    add("")

    # Q1
    q1 = answer_q1(df)
    top_brand_list = q1["summary"].index[0]
    top_brand_distinct = q1["summary"].sort_values("Distinct_Models", ascending=False).index[0]
    add("-" * 78)
    add("Q1. Which mobile brand has the highest number of mobile models in the dataset?")
    add("-" * 78)
    add(f"-> By total listings: {top_brand_list} ({q1['summary'].loc[top_brand_list, 'Total_Listings']} listings)")
    add(f"-> By distinct models: {top_brand_distinct} ({q1['summary'].loc[top_brand_distinct, 'Distinct_Models']} distinct models)")
    add(q1["summary"].to_string())
    add("")

    # Q2
    q2 = answer_q2(df)
    add("-" * 78)
    add("Q2. Which are the top 10 mobile models based on their selling price?")
    add("-" * 78)
    add("(Deduplicated by Brand + Model, showing highest-priced variant)")
    add(q2.to_string(formatters={
        "Selling Price": lambda x: f"{x:,.0f}",
        "Original Price": lambda x: f"{x:,.0f}",
    }))
    add("")

    # Q3
    q3 = answer_q3(df)
    add("-" * 78)
    add("Q3. What is the average selling price of mobiles for each brand?")
    add("-" * 78)
    add(q3.to_string(formatters={
        "Avg_Selling_Price": lambda x: f"{x:,.2f}",
        "Median_Selling_Price": lambda x: f"{x:,.0f}",
        "Min_Price": lambda x: f"{x:,.0f}",
        "Max_Price": lambda x: f"{x:,.0f}",
    }))
    add("")

    # Q4
    q4 = answer_q4(df)
    add("-" * 78)
    add("Q4. Which mobile brand offers the highest average discount?")
    add("-" * 78)
    add(f"-> Highest avg discount amount: {q4.index[0]} (INR {q4.iloc[0]['Avg_Discount']:,.2f})")
    top_pct_brand = q4.sort_values("Avg_Discount_Pct", ascending=False).index[0]
    add(f"-> Highest avg discount %     : {top_pct_brand} ({q4.loc[top_pct_brand, 'Avg_Discount_Pct']:.2f}%)")
    add(q4.to_string(formatters={
        "Avg_Discount": lambda x: f"{x:,.2f}",
        "Avg_Discount_Pct": lambda x: f"{x:.2f}%",
        "Max_Discount": lambda x: f"{x:,.0f}",
        "Pct_Models_Discounted": lambda x: f"{x:.1f}%",
    }))
    add("")

    # Q5
    q5 = answer_q5(df)
    add("-" * 78)
    add("Q5. Which mobile brands have the highest average customer rating, and how")
    add("    does their average selling price compare?")
    add("-" * 78)
    add(f"-> Brand-level Pearson correlation (Avg Rating vs Avg Selling Price): r = {q5['correlation']:.3f}")
    add(q5["summary"].to_string(formatters={
        "Avg_Rating": lambda x: f"{x:.3f}",
        "Avg_Selling_Price": lambda x: f"{x:,.2f}",
    }))
    add("")

    # Q6
    q6 = answer_q6(df)
    add("-" * 78)
    add("Q6. How does mobile storage capacity affect the average selling price?")
    add("-" * 78)
    add(f"-> Standard storage tiers analyzed (excluded {q6['non_std_count']} non-standard rows)")
    add(f"-> Pearson r = {q6['corr_pearson']:.3f} | Spearman rho = {q6['corr_spearman']:.3f}")
    add(q6["summary"].to_string(formatters={
        "Avg_Selling_Price": lambda x: f"{x:,.2f}",
        "Median_Selling_Price": lambda x: f"{x:,.0f}",
        "Std_Selling_Price": lambda x: f"{x:,.2f}",
        "Avg_Rating": lambda x: f"{x:.3f}",
    }))
    add("")

    # Q7
    q7 = answer_q7(df)
    add("-" * 78)
    add("Q7. Which mobile models provide the highest discount amount, and what")
    add("    percentage of their original price is discounted?")
    add("-" * 78)
    add(q7.to_string(formatters={
        "Original Price": lambda x: f"{x:,.0f}",
        "Selling Price": lambda x: f"{x:,.0f}",
        "Discount": lambda x: f"{x:,.0f}",
        "Discount_Pct": lambda x: f"{x:.2f}%",
    }))
    add("")

    # Q8
    q8 = answer_q8(df, min_count=10)
    add("-" * 78)
    add("Q8. Which combination of memory and storage offers the best balance between")
    add("    selling price and customer rating?")
    add("-" * 78)
    add("(Standard specs with >= 10 models; Balance Score = 50% norm Rating + 50% inv norm Avg Price)")
    add(q8[["Config", "Count", "Avg_Selling_Price", "Avg_Rating", "Balance_Score"]].head(12).to_string(
        formatters={
            "Avg_Selling_Price": lambda x: f"{x:,.2f}",
            "Avg_Rating": lambda x: f"{x:.3f}",
            "Balance_Score": lambda x: f"{x:.2f}",
        }
    ))
    add("")

    # Q9
    q9 = answer_q9(df)
    add("-" * 78)
    add("Q9. Top 10 mobile models providing the best value for money")
    add("-" * 78)
    add("Value Score Formula (0-100 scale, min-max normalized across unique spec variants):")
    add("  Value Score = 100 * (0.30 * norm_Rating + 0.25 * (1 - norm_SellingPrice)")
    add("                     + 0.15 * norm_Storage + 0.15 * norm_Memory + 0.15 * norm_DiscountPct)")
    add(q9.to_string(formatters={
        "Memory": lambda x: f"{x:g}",
        "Storage": lambda x: f"{int(x)}",
        "Selling Price": lambda x: f"{x:,.0f}",
        "Original Price": lambda x: f"{x:,.0f}",
        "Discount": lambda x: f"{x:,.0f}",
        "Discount_Pct": lambda x: f"{x:.1f}%",
        "Value_Score": lambda x: f"{x:.2f}",
    }))
    add("")

    # Q10
    q10 = answer_q10(df)
    add("-" * 78)
    add('Q10. Factors determining whether a mobile is classified as a "Good Product"')
    add("-" * 78)
    add("Definition: Good Product = 1 if Rating >= 4.3 (dataset median), else 0.")
    add(f"Split: {q10['good_count']} / {q10['total_count']} ({q10['good_pct']:.1f}%) standard-spec mobiles classified as Good Product.")
    add("(For comparison, the workbook's R column uses CEILING(Rating, 1); R == 5 means Rating > 4.0.)")
    add(q10["corr_table"].to_string(index=False, formatters={
        "Pearson_r": lambda x: f"{x:+.3f}",
        "Spearman_rho": lambda x: f"{x:+.3f}",
        "Pearson_r_vs_R5": lambda x: f"{x:+.3f}",
        "Mean_Good": lambda x: f"{x:,.2f}",
        "Mean_Not_Good": lambda x: f"{x:,.2f}",
    }))
    add("=" * 78)

    return "\n".join(lines)


def main() -> None:
    raw_df = load_dataset(DATASET_PATH, sheet_name="Sales")
    df = clean_dataset(raw_df)
    report = build_report(raw_df, df)
    REPORT_PATH.write_text(report, encoding="utf-8")
    print(report)
    print(f"\nReport saved to: {REPORT_PATH}")


if __name__ == "__main__":
    main()
