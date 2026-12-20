# Mobile Sales Data Analysis

Complete exploratory data analysis, answers to all 10 assignment questions, and Seaborn/Matplotlib visualizations for the Mobile Sales dataset (`Mobile_Dataset.xlsx`).

---

## Project Structure

```text
Mobile-ML-Analysis/
├── ORIGINAL-DATASET/
│   └── Mobile_Dataset.xlsx                       # Raw dataset (Sales sheet: 3,114 rows x 11 columns)
├── ORIGINAL-QUESTIONS/
│   └── MOBILE 10 QUESTIONS.pdf                   # Assignment questions (Section 2: Mobile Sales Dataset)
├── analysis/
│   ├── analysis.py                               # Cleans data, runs checks & answers all 10 questions
│   └── analysis_report.txt                       # Saved text report of all printed results
├── visualization/
│   ├── generate.py                               # Generates all 10 charts using Seaborn & Matplotlib
│   ├── q01_brand_model_counts.png
│   ├── q02_top10_expensive_models.png
│   ├── q03_avg_selling_price_by_brand.png
│   ├── q04_avg_discount_by_brand.png
│   ├── q05_brand_rating_vs_price.png
│   ├── q06_storage_vs_avg_price.png
│   ├── q07_top10_highest_discount_models.png
│   ├── q08_memory_storage_balance.png
│   ├── q09_top10_value_for_money.png
│   └── q10_good_product_factors.png
└── README.md
```

---

## Dataset Overview & Data Quality Check

- **Source:** `ORIGINAL-DATASET/Mobile_Dataset.xlsx` (workbook contains 2 sheets: `Sales` with 11 columns including rounded rating `R = CEILING(Rating, 1)`, and `Sheet1` with 10 raw columns)
- **Size:** `3,114` rows × `11` columns across **17 brands** and **922 unique models** (`Brand + Model`)
- **Price Range:** `₹1,000` – `₹1,79,900` (mean `₹26,436.63`, median `₹15,000`)
- **Rating Range:** `2.3` – `5.0` (mean `4.24`, median `4.3`)
- **Discount Coverage:** `1,193` rows discounted (`38.3%`), `1,920` rows at `0` discount, `1` row with a negative discount (`Selling Price > Original Price`)
- **Data Quality Findings:**
  - **Missing Values:** `1` blank string in `Memory` (`" "`), coerced to `NaN` during cleaning
  - **Exact Duplicate Rows:** `108` exact duplicates in the raw dataset
  - **Non-Standard Spec Values:** `184` rows contain MB-scale/artifact `Memory` values (e.g., `512`, `768`, `14`) or non-standard `Storage` values (e.g., `89` GB); **2,930 / 3,114** rows have clean standard specs
  - **1 TB Flagship Normalization:** `14` rows recorded with `Storage = 1` and `Selling Price ≥ ₹1,00,000` (`Apple iPhone 13 Pro`, `Apple iPhone 13 Pro Max`, `SAMSUNG Galaxy S10 Plus`) represent **1 TB** flagships and were mapped to `1024 GB`

---

## Summary of All 10 Questions & Key Findings

| # | Question | Key Answer |
|---|----------|------------|
| **Q1** | Brand with the highest number of mobile models | **SAMSUNG** — **719 total listings** and **210 distinct models** (ahead of Apple's 387 listings / 25 distinct, and realme's 327 listings / 62 distinct). |
| **Q2** | Top 10 mobile models by selling price | **#1 Apple `iPhone 13 Pro Max (1TB)`** (**₹1,79,900**), **#2 SAMSUNG `Fold 2 5G (256GB)`** (₹1,69,999), **#3 Apple `iPhone 13 Pro (1TB)`** (₹1,69,900). |
| **Q3** | Average selling price for each brand | Highest: **Apple (₹81,986)**, **Google Pixel (₹61,392)**, **IQOO (₹37,190)** · Lowest: **GIONEE (₹7,135)** · Dataset mean: **₹26,437**. |
| **Q4** | Brand offering the highest average discount | By amount: **Motorola (₹4,323.90)**, IQOO (₹3,800.00), LG (₹3,044.60) · By percentage: **POCO (14.35%)**, Motorola (12.75%), IQOO (9.07%). |
| **Q5** | Highest-rated brands vs. average selling price | **Apple (4.52★, ₹81,986)**, **Google Pixel (4.51★, ₹61,392)**, **IQOO (4.40★, ₹37,190)**, **POCO (4.39★, ₹16,871)**, **realme (4.38★, ₹16,397)**. Brand-level correlation: **r = 0.625**. |
| **Q6** | How storage capacity affects average selling price | Strong positive monotonic trend (**Pearson r = 0.752**, **Spearman ρ = 0.712**) — from **2 GB (₹2,037)** → **64 GB (₹21,188)** → **128 GB (₹30,404)** → **256 GB (₹66,900)** → **512 GB (₹1,21,471)** → **1 TB (₹1,71,906)**. |
| **Q7** | Models with highest discount amount & % off | **#1 Motorola `Razr`** (**₹75,000 off, 50.0%**), **#2 Motorola `Razr 5G`** (₹60,000 off, 40.0%), **#3 ASUS `ROG`** (₹57,500 off, 68.5%). |
| **Q8** | Best Memory & Storage balance (price vs. rating) | **#1 `3GB / 128GB`** (Balance Score **80.03**; 4.56★, ₹45,768), **#2 `2GB / 64GB`** (76.34), **#3 `2GB / 128GB`** (75.51). High-volume mid-range leaders: `4GB / 128GB` (72.97, n=142) & `4GB / 64GB` (72.62, n=566). |
| **Q9** | Top 10 best value-for-money mobile models | **#1 ASUS `ROG (8/128GB)`** (**65.88/100**), **#2 vivo `V20 2021 (12/256GB)`** (64.29), **#3 OPPO `F11 Pro (6/128GB)`** (64.13). |
| **Q10** | Factors determining a `"Good Product"` | Using `Rating ≥ 4.3` (**1,724 / 2,929 = 58.9%**): excluding **Rating** itself (r = +0.753, ρ = +0.862), **Storage** (ρ = +0.450, +77% higher mean), **Price** (ρ = +0.411/+0.404, ~+72% higher mean), and **Memory** (r = +0.246, ρ = +0.318) have the strongest relationships; **Discount** (r = +0.111) and **Discount %** (r = +0.101) are weakest. |

---

## Methodology & Assumptions (Advanced Questions)

### Q6 — Storage Normalization
- Standard storage tiers analyzed: `2, 4, 8, 16, 32, 64, 128, 256, 512, 1024` GB (excluded `52` non-standard rows such as `89` GB).
- Mapped `14` rows with `Storage = 1` and `Selling Price ≥ ₹1,00,000` to `1024 GB` (**1 TB**) so flagship iPhone/Galaxy models sit accurately at the top of the storage curve.

### Q8 — Memory & Storage Balance Score (0–100, higher = better balance)
- Evaluated standard RAM × Storage combinations with at least **10 models** (`n ≥ 10`).
- Min-max normalized average rating and average selling price:
  `Balance_Score = (0.50 × norm(Avg_Rating) + 0.50 × (1 − norm(Avg_Selling_Price))) × 100`

### Q9 — Composite Value-for-Money Score (0–100, higher = better value)
- Filtered to clean standard-spec rows with non-negative discounts and deduplicated by `Brand + Model + Memory + Storage`.
- Applied weighted min-max normalization across 5 factors:
  - **Customer Rating:** 30% (`higher is better`)
  - **Selling Price:** 25% (`lower is better`, inverted as `1 − norm`)
  - **Storage:** 15% (`higher is better`)
  - **Memory (RAM):** 15% (`higher is better`)
  - **Discount %:** 15% (`higher is better`)
- Formula:
  `Value_Score = 100 × (0.30 × n_rating + 0.25 × (1 − n_price) + 0.15 × n_storage + 0.15 × n_memory + 0.15 × n_discount_pct)`

### Q10 — "Good Product" Classification
- Since the dataset has no pre-labeled `Good Product` column, it is defined using the dataset median rating:
  - `Good_Product = 1` if `Rating ≥ 4.3`, else `0` (balanced split: **58.9%** good / **41.1%** not good).
- Also cross-checked against the workbook's `R` column (`R = 5`, meaning `Rating > 4.0`) for sensitivity comparison in `analysis_report.txt`.
- Reported both **Pearson `r`**, **Spearman `ρ`**, and feature mean lift (`% higher mean in Good vs. Not Good mobiles`).

---

## Visualizations

All 10 charts in `visualization/` were created with **Seaborn** and **Matplotlib** (`220 DPI`) using a cohesive theme, INR formatting, direct data labels, and visually reviewed to avoid clipping or overlapping text.

| Chart File | Question |
|------------|----------|
| `q01_brand_model_counts.png` | Total listings vs. distinct models per brand |
| `q02_top10_expensive_models.png` | Top 10 most expensive models (with rating & storage) |
| `q03_avg_selling_price_by_brand.png` | Average selling price by brand with dataset mean line |
| `q04_avg_discount_by_brand.png` | Side-by-side average discount amount (₹) & percentage (%) |
| `q05_brand_rating_vs_price.png` | Brand rating vs. selling price scatter plot with trendline |
| `q06_storage_vs_avg_price.png` | Storage tier average price trend & distribution boxplots |
| `q07_top10_highest_discount_models.png` | Top 10 models by highest discount amount & % off |
| `q08_memory_storage_balance.png` | RAM × Storage Balance Score heatmap & price vs. rating scatter |
| `q09_top10_value_for_money.png` | Top 10 best value-for-money models by composite score |
| `q10_good_product_factors.png` | Factor correlations (Pearson/Spearman) & Good Product feature lift |

---

## How to Run

### Requirements
- Python 3.x
- Packages: `pandas`, `numpy`, `matplotlib`, `seaborn` *(optional: `openpyxl`; `analysis.py` includes a built-in pure-stdlib `.xlsx` reader fallback)*

### Run the Analysis (prints & saves `analysis/analysis_report.txt`)
```bash
python analysis/analysis.py
```

### Regenerate All 10 Charts
```bash
python visualization/generate.py
```
