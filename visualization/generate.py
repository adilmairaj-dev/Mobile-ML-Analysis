"""
Mobile Sales Dataset - Visualization Generator
Generates 10 clean, publication-quality PNG charts using seaborn and matplotlib
(one chart per question from MOBILE 10 QUESTIONS.pdf).
"""

from pathlib import Path
import sys

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
import seaborn as sns

# Reuse data loading, cleaning, and question analysis logic from analysis/analysis.py
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
sys.path.insert(0, str(PROJECT_ROOT / "analysis"))

from analysis import (  # noqa: E402
    DATASET_PATH,
    STANDARD_STORAGE_GB,
    answer_q1,
    answer_q2,
    answer_q3,
    answer_q4,
    answer_q5,
    answer_q6,
    answer_q7,
    answer_q8,
    answer_q9,
    answer_q10,
    clean_dataset,
    load_dataset,
)

# ---------------------------------------------------------------------------
# Global visual theme
# ---------------------------------------------------------------------------
sns.set_theme(style="whitegrid", context="notebook", font_scale=1.0)
plt.rcParams.update({
    "figure.facecolor": "#ffffff",
    "axes.facecolor": "#fafbfc",
    "axes.edgecolor": "#d0d7de",
    "axes.titleweight": "bold",
    "axes.labelcolor": "#24292f",
    "xtick.color": "#424a53",
    "ytick.color": "#424a53",
    "grid.color": "#e6eaef",
    "grid.linewidth": 0.8,
    "font.family": "DejaVu Sans",
    "savefig.dpi": 220,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.28,
})

PRIMARY = "#1f4e79"
TEAL = "#2a9d8f"
CORAL = "#e76f51"
AMBER = "#e9a03b"
SLATE = "#6e7781"
LIGHT_BLUE = "#5b9bd5"


def format_inr_short(val: float, _pos=None) -> str:
    if val >= 100000:
        return f"₹{val / 100000:.1f}L"
    if val >= 1000:
        return f"₹{val / 1000:.0f}k"
    return f"₹{val:.0f}"


def save_fig(fig: plt.Figure, filename: str) -> Path:
    out_path = SCRIPT_DIR / filename
    fig.savefig(out_path)
    plt.close(fig)
    print(f"Saved: {out_path.name}")
    return out_path


# ---------------------------------------------------------------------------
# Q1: Brand Model Counts (Total Listings vs Distinct Models)
# ---------------------------------------------------------------------------
def plot_q1(df: pd.DataFrame) -> None:
    q1 = answer_q1(df)["summary"].reset_index().rename(columns={"index": "Brands"})
    q1 = q1.sort_values("Total_Listings", ascending=True)

    fig, ax = plt.subplots(figsize=(11, 7))
    y = np.arange(len(q1))
    bar_h = 0.40

    bars_total = ax.barh(y + bar_h / 2, q1["Total_Listings"], height=bar_h, color=PRIMARY, label="Total Listings (variants)")
    bars_dist = ax.barh(y - bar_h / 2, q1["Distinct_Models"], height=bar_h, color=TEAL, label="Distinct Models")

    for b in bars_total:
        w = b.get_width()
        ax.text(w + 8, b.get_y() + b.get_height() / 2, f"{int(w)}", va="center", fontsize=8.5, color=PRIMARY, fontweight="bold")
    for b in bars_dist:
        w = b.get_width()
        ax.text(w + 8, b.get_y() + b.get_height() / 2, f"{int(w)}", va="center", fontsize=8.2, color="#1f7a6e")

    ax.set_yticks(y)
    ax.set_yticklabels(q1["Brands"])
    ax.set_xlabel("Number of Mobiles")
    ax.set_xlim(0, q1["Total_Listings"].max() * 1.15)
    ax.set_title("Q1. Mobile Count by Brand (Total Listings vs. Distinct Models)", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.015, "SAMSUNG leads decisively with 719 total listings and 210 distinct models", transform=ax.transAxes, fontsize=10, color=SLATE)
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#d0d7de")
    sns.despine(left=True)
    save_fig(fig, "q01_brand_model_counts.png")


# ---------------------------------------------------------------------------
# Q2: Top 10 Mobile Models by Selling Price
# ---------------------------------------------------------------------------
def plot_q2(df: pd.DataFrame) -> None:
    q2 = answer_q2(df).copy()
    q2["Label"] = (
        q2["Brands"] + " " + q2["Models"]
        + " (" + q2["Storage"].apply(lambda s: "1TB" if s == 1024 else f"{int(s)}GB") + ")"
    )
    q2 = q2.sort_values("Selling Price", ascending=True)

    fig, ax = plt.subplots(figsize=(11, 6.2))
    palette = [PRIMARY if b == "Apple" else CORAL for b in q2["Brands"]]
    bars = ax.barh(q2["Label"], q2["Selling Price"], color=palette, height=0.62, edgecolor="none")

    for b, rating in zip(bars, q2["Rating"]):
        w = b.get_width()
        ax.text(w + 2500, b.get_y() + b.get_height() / 2, f"₹{w:,.0f}  (★ {rating:.1f})",
                va="center", fontsize=8.8, color="#24292f", fontweight="medium")

    ax.xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    ax.set_xlim(0, q2["Selling Price"].max() * 1.24)
    ax.set_xlabel("Selling Price (INR)")
    ax.set_title("Q2. Top 10 Most Expensive Mobile Models", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.02, "Deduplicated by Brand + Model (highest-priced variant) | Color: Blue = Apple, Coral = SAMSUNG",
            transform=ax.transAxes, fontsize=9.8, color=SLATE)
    sns.despine(left=True)
    save_fig(fig, "q02_top10_expensive_models.png")


# ---------------------------------------------------------------------------
# Q3: Average Selling Price by Brand
# ---------------------------------------------------------------------------
def plot_q3(df: pd.DataFrame) -> None:
    q3 = answer_q3(df).reset_index().sort_values("Avg_Selling_Price", ascending=True)

    fig, ax = plt.subplots(figsize=(11, 6.8))
    colors = sns.color_palette("Blues_r", n_colors=len(q3))[::-1]
    bars = ax.barh(q3["Brands"], q3["Avg_Selling_Price"], color=colors, height=0.65)

    for b, cnt in zip(bars, q3["Count"]):
        w = b.get_width()
        ax.text(w + 1100, b.get_y() + b.get_height() / 2, f"₹{w:,.0f}  (n={cnt})",
                va="center", fontsize=8.6, color="#24292f")

    mean_all = df["Selling Price"].mean()
    ax.axvline(mean_all, color=CORAL, linestyle="--", linewidth=1.4, label=f"Dataset Mean: ₹{mean_all:,.0f}")

    ax.xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    ax.set_xlim(0, q3["Avg_Selling_Price"].max() * 1.22)
    ax.set_xlabel("Average Selling Price (INR)")
    ax.set_title("Q3. Average Selling Price by Mobile Brand", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.015, "Apple (₹81,986) and Google Pixel (₹61,392) lead the premium segment; GIONEE is lowest (₹7,135)",
            transform=ax.transAxes, fontsize=9.8, color=SLATE)
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#d0d7de")
    sns.despine(left=True)
    save_fig(fig, "q03_avg_selling_price_by_brand.png")


# ---------------------------------------------------------------------------
# Q4: Average Discount by Brand (Amount & Percentage)
# ---------------------------------------------------------------------------
def plot_q4(df: pd.DataFrame) -> None:
    q4 = answer_q4(df).reset_index()
    q4_amt = q4.sort_values("Avg_Discount", ascending=True)
    q4_pct = q4.sort_values("Avg_Discount_Pct", ascending=True)

    fig, axes = plt.subplots(1, 2, figsize=(14, 6.8), gridspec_kw={"wspace": 0.34})

    # Left: Average Discount Amount (INR)
    bars1 = axes[0].barh(q4_amt["Brands"], q4_amt["Avg_Discount"], color=PRIMARY, height=0.64)
    for b in bars1:
        w = b.get_width()
        axes[0].text(w + 70, b.get_y() + b.get_height() / 2, f"₹{w:,.0f}", va="center", fontsize=8.3)
    axes[0].set_title("Average Discount Amount (INR)", fontsize=11.5, pad=10, color="#24292f")
    axes[0].set_xlabel("Avg Discount (INR)")
    axes[0].set_xlim(0, q4_amt["Avg_Discount"].max() * 1.22)
    axes[0].xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))

    # Right: Average Discount Percentage (%)
    bars2 = axes[1].barh(q4_pct["Brands"], q4_pct["Avg_Discount_Pct"], color=TEAL, height=0.64)
    for b in bars2:
        w = b.get_width()
        axes[1].text(w + 0.25, b.get_y() + b.get_height() / 2, f"{w:.1f}%", va="center", fontsize=8.3)
    axes[1].set_title("Average Discount Percentage (%)", fontsize=11.5, pad=10, color="#24292f")
    axes[1].set_xlabel("Avg Discount (%)")
    axes[1].set_xlim(0, q4_pct["Avg_Discount_Pct"].max() * 1.22)

    fig.suptitle("Q4. Average Discount Offered by Each Brand", fontsize=14.5, fontweight="bold", x=0.04, ha="left", y=0.98)
    fig.text(0.04, 0.925, "Motorola offers the highest average discount amount (₹4,324), while POCO offers the highest discount % (14.4%)",
             fontsize=10, color=SLATE)
    fig.subplots_adjust(top=0.84)
    sns.despine(left=True)
    save_fig(fig, "q04_avg_discount_by_brand.png")


# ---------------------------------------------------------------------------
# Q5: Brand Average Rating vs Average Selling Price
# ---------------------------------------------------------------------------
def plot_q5(df: pd.DataFrame) -> None:
    q5_data = answer_q5(df)
    res = q5_data["summary"].reset_index()
    r_val = q5_data["correlation"]

    fig, ax = plt.subplots(figsize=(11.5, 6.8))
    sns.regplot(
        data=res, x="Avg_Selling_Price", y="Avg_Rating",
        scatter=False, color=CORAL, line_kws={"linestyle": "--", "linewidth": 1.6, "alpha": 0.8},
        ci=95, ax=ax
    )

    scatter = ax.scatter(
        res["Avg_Selling_Price"], res["Avg_Rating"],
        s=res["Count"] * 1.55 + 65,
        c=res["Avg_Rating"], cmap="viridis", alpha=0.88,
        edgecolors="#ffffff", linewidth=1.2, zorder=4
    )

    # Smart label offsets to avoid any overlap
    offsets = {
        "Apple": (-6, -15),
        "Google Pixel": (8, 4),
        "IQOO": (8, 2),
        "POCO": (-28, 10),
        "realme": (10, -4),
        "vivo": (10, -2),
        "Xiaomi": (-28, 12),
        "OPPO": (10, -10),
        "Infinix": (-12, -16),
        "SAMSUNG": (14, -4),
        "Motorola": (-42, -10),
        "ASUS": (8, -6),
        "Nokia": (8, 3),
        "LG": (8, -6),
        "Lenovo": (8, -9),
        "HTC": (8, -4),
        "GIONEE": (8, -2),
    }
    for _, row in res.iterrows():
        dx, dy = offsets.get(row["Brands"], (8, 4))
        ax.annotate(
            row["Brands"],
            (row["Avg_Selling_Price"], row["Avg_Rating"]),
            xytext=(dx, dy), textcoords="offset points",
            fontsize=8.6, fontweight="medium", color="#24292f", zorder=5
        )

    cbar = fig.colorbar(scatter, ax=ax, pad=0.02, fraction=0.03)
    cbar.set_label("Avg Rating", fontsize=9.5)

    ax.xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    ax.set_xlabel("Average Selling Price (INR)")
    ax.set_ylabel("Average Customer Rating (out of 5)")
    ax.set_ylim(3.78, 4.62)
    ax.set_title("Q5. Brand Average Customer Rating vs. Average Selling Price", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.015, f"Positive brand-level correlation (r = {r_val:.2f}) | Bubble size = number of models listed",
            transform=ax.transAxes, fontsize=9.8, color=SLATE)
    sns.despine()
    save_fig(fig, "q05_brand_rating_vs_price.png")


# ---------------------------------------------------------------------------
# Q6: Storage Capacity vs Average Selling Price
# ---------------------------------------------------------------------------
def plot_q6(df: pd.DataFrame) -> None:
    q6_data = answer_q6(df)
    summary = q6_data["summary"].reset_index()
    summary["Label"] = summary["Storage"].apply(lambda s: "1 TB" if s == 1024 else f"{int(s)} GB")

    std_df = df[df["Storage"].isin(STANDARD_STORAGE_GB)].copy()
    std_df["Label"] = std_df["Storage"].apply(lambda s: "1 TB" if s == 1024 else f"{int(s)} GB")
    order = summary["Label"].tolist()

    fig, axes = plt.subplots(1, 2, figsize=(14.5, 6.0), gridspec_kw={"wspace": 0.25})

    # Left: Average selling price bar + trend
    x = np.arange(len(summary))
    bars = axes[0].bar(x, summary["Avg_Selling_Price"], color=PRIMARY, width=0.62, alpha=0.92, zorder=3)
    axes[0].plot(x, summary["Avg_Selling_Price"], color=CORAL, marker="o", linewidth=2.2, markersize=6, zorder=4)
    for b in bars:
        h = b.get_height()
        axes[0].text(b.get_x() + b.get_width() / 2, h + 3500, format_inr_short(h),
                     ha="center", va="bottom", fontsize=7.8, fontweight="bold", color="#24292f")
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(order, rotation=28, ha="right")
    axes[0].yaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    axes[0].set_ylim(0, summary["Avg_Selling_Price"].max() * 1.18)
    axes[0].set_ylabel("Average Selling Price (INR)")
    axes[0].set_xlabel("Storage Capacity")
    axes[0].set_title("Average Selling Price by Storage Tier", fontsize=11.5, pad=10)

    # Right: Boxplot of selling price distribution per storage tier
    sns.boxplot(
        data=std_df, x="Label", y="Selling Price", order=order,
        color=LIGHT_BLUE, fliersize=2.5, width=0.58,
        linewidth=1.0, ax=axes[1]
    )
    axes[1].set_xticks(range(len(order)))
    axes[1].set_xticklabels(order, rotation=28, ha="right")
    axes[1].yaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    axes[1].set_ylabel("Selling Price (INR)")
    axes[1].set_xlabel("Storage Capacity")
    axes[1].set_title("Selling Price Distribution by Storage Tier", fontsize=11.5, pad=10)

    fig.suptitle("Q6. Impact of Storage Capacity on Selling Price", fontsize=14.5, fontweight="bold", x=0.04, ha="left", y=0.98)
    fig.text(
        0.04, 0.915,
        f"Strong positive relationship (Pearson r = {q6_data['corr_pearson']:.2f}, Spearman ρ = {q6_data['corr_spearman']:.2f})  |  1 TB = 14 flagship models mapped from '1'",
        fontsize=9.8, color=SLATE
    )
    fig.subplots_adjust(top=0.82)
    sns.despine()
    save_fig(fig, "q06_storage_vs_avg_price.png")


# ---------------------------------------------------------------------------
# Q7: Top 10 Models with Highest Discount Amount & Percentage
# ---------------------------------------------------------------------------
def plot_q7(df: pd.DataFrame) -> None:
    q7 = answer_q7(df).copy()
    q7["Label"] = q7["Brands"] + " " + q7["Models"]
    q7 = q7.sort_values("Discount", ascending=True)

    fig, ax = plt.subplots(figsize=(11.5, 6.4))
    y = np.arange(len(q7))
    bars = ax.barh(y, q7["Discount"], color=CORAL, height=0.62, edgecolor="none", label="Discount Amount (INR)")

    for b, pct, orig in zip(bars, q7["Discount_Pct"], q7["Original Price"]):
        w = b.get_width()
        ax.text(w + 1000, b.get_y() + b.get_height() / 2,
                f"₹{w:,.0f}  ({pct:.1f}% off ₹{orig:,.0f})",
                va="center", fontsize=8.6, color="#24292f", fontweight="medium")

    ax.set_yticks(y)
    ax.set_yticklabels(q7["Label"])
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    ax.set_xlim(0, q7["Discount"].max() * 1.38)
    ax.set_xlabel("Discount Amount (INR)")
    ax.set_title("Q7. Top 10 Mobile Models by Highest Discount Amount", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.015, "Motorola Razr offers the largest rupee discount (₹75,000, 50% off); ASUS ROG offers the highest % off here (68.5%)",
            transform=ax.transAxes, fontsize=9.6, color=SLATE)
    sns.despine(left=True)
    save_fig(fig, "q07_top10_highest_discount_models.png")


# ---------------------------------------------------------------------------
# Q8: Memory & Storage Balance (Price vs Rating)
# ---------------------------------------------------------------------------
def plot_q8(df: pd.DataFrame) -> None:
    combo = answer_q8(df, min_count=10).copy()

    # Heatmap pivot of Balance Score
    pivot = combo.pivot(index="Memory", columns="Storage", values="Balance_Score")
    pivot.index = [f"{m:g} GB" for m in pivot.index]
    pivot.columns = [f"{int(s)} GB" for s in pivot.columns]

    fig, axes = plt.subplots(1, 2, figsize=(14.5, 6.2), gridspec_kw={"wspace": 0.28})

    # Left: Heatmap of Balance Score
    sns.heatmap(
        pivot, annot=True, fmt=".1f", cmap="YlGnBu",
        linewidths=1.0, linecolor="white",
        cbar_kws={"label": "Balance Score (0-100)"},
        ax=axes[0]
    )
    axes[0].set_title("Balance Score Heatmap (RAM × Storage)", fontsize=11.5, pad=10)
    axes[0].set_xlabel("Storage Capacity")
    axes[0].set_ylabel("Memory (RAM)")

    # Right: Scatter of Avg Price vs Avg Rating for each combo
    sc = axes[1].scatter(
        combo["Avg_Selling_Price"], combo["Avg_Rating"],
        s=np.clip(combo["Count"] * 1.1, 55, 500),
        c=combo["Balance_Score"], cmap="YlGnBu",
        edgecolors="#333333", linewidth=0.7, alpha=0.92, zorder=4
    )
    q8_offsets = {
        "3GB / 128GB": (8, 4),
        "2GB / 64GB": (8, 6),
        "2GB / 128GB": (8, -11),
        "4GB / 128GB": (8, 5),
        "6GB / 64GB": (10, 10),
        "4GB / 64GB": (14, -12),
    }
    for _, row in combo.head(6).iterrows():
        dx, dy = q8_offsets.get(row["Config"], (7, 5))
        axes[1].annotate(
            row["Config"],
            (row["Avg_Selling_Price"], row["Avg_Rating"]),
            xytext=(dx, dy), textcoords="offset points",
            fontsize=8.0, fontweight="bold", color="#1f4e79",
            arrowprops=dict(arrowstyle="-", color="#9aa5b1", lw=0.7) if abs(dy) >= 10 else None
        )
    axes[1].xaxis.set_major_formatter(mticker.FuncFormatter(format_inr_short))
    axes[1].set_xlabel("Average Selling Price (INR)")
    axes[1].set_ylabel("Average Customer Rating")
    axes[1].set_title("Price vs. Rating by Configuration (n ≥ 10)", fontsize=11.5, pad=10)

    fig.suptitle("Q8. Best Memory & Storage Combinations (Price vs. Rating Balance)", fontsize=14.2, fontweight="bold", x=0.04, ha="left", y=0.98)
    fig.text(0.04, 0.915, "Balance Score = 50% normalized Rating + 50% inverse normalized Avg Price  |  Bubble size = model count",
             fontsize=9.8, color=SLATE)
    fig.subplots_adjust(top=0.82)
    sns.despine()
    save_fig(fig, "q08_memory_storage_balance.png")


# ---------------------------------------------------------------------------
# Q9: Top 10 Value for Money Models
# ---------------------------------------------------------------------------
def plot_q9(df: pd.DataFrame) -> None:
    q9 = answer_q9(df).copy()
    q9["Label"] = (
        q9["Brands"] + " " + q9["Models"]
        + " (" + q9["Memory"].apply(lambda x: f"{x:g}") + "/"
        + q9["Storage"].apply(lambda x: f"{int(x)}") + "GB)"
    )
    q9 = q9.sort_values("Value_Score", ascending=True)

    fig, ax = plt.subplots(figsize=(11.8, 6.5))
    colors = sns.color_palette("crest", n_colors=len(q9))
    bars = ax.barh(q9["Label"], q9["Value_Score"], color=colors, height=0.64)

    for b, price, rating, disc in zip(bars, q9["Selling Price"], q9["Rating"], q9["Discount_Pct"]):
        w = b.get_width()
        ax.text(w + 0.6, b.get_y() + b.get_height() / 2,
                f"{w:.1f}  |  ₹{price:,.0f}, ★{rating:.1f}, {disc:.0f}% off",
                va="center", fontsize=8.4, color="#24292f", fontweight="medium")

    ax.set_xlim(0, q9["Value_Score"].max() * 1.38)
    ax.set_xlabel("Composite Value Score (0–100)")
    ax.set_title("Q9. Top 10 Best Value-for-Money Mobile Models", fontsize=14, pad=18, loc="left")
    ax.text(0, 1.015, "Weights: 30% Rating + 25% Affordability (inv. Price) + 15% Storage + 15% RAM + 15% Discount %",
            transform=ax.transAxes, fontsize=9.6, color=SLATE)
    sns.despine(left=True)
    save_fig(fig, "q09_top10_value_for_money.png")


# ---------------------------------------------------------------------------
# Q10: Factors Determining a "Good Product"
# ---------------------------------------------------------------------------
def plot_q10(df: pd.DataFrame) -> None:
    q10 = answer_q10(df)
    corr_df = q10["corr_table"].copy().sort_values("Pearson_r", ascending=True)
    clean_df = q10["df"].copy()
    clean_df["Category"] = np.where(clean_df["Good_Product"] == 1, "Good (≥ 4.3★)", "Not Good (< 4.3★)")

    fig, axes = plt.subplots(1, 2, figsize=(14.5, 6.2), gridspec_kw={"wspace": 0.28})

    # Left: Correlation bar chart (Pearson vs Spearman)
    y = np.arange(len(corr_df))
    h = 0.36
    b1 = axes[0].barh(y + h / 2, corr_df["Pearson_r"], height=h, color=PRIMARY, label="Pearson r")
    b2 = axes[0].barh(y - h / 2, corr_df["Spearman_rho"], height=h, color=TEAL, label="Spearman ρ")
    for b in b1:
        w = b.get_width()
        axes[0].text(w + 0.015, b.get_y() + b.get_height() / 2, f"{w:.2f}", va="center", fontsize=8.0, color=PRIMARY)
    for b in b2:
        w = b.get_width()
        axes[0].text(w + 0.015, b.get_y() + b.get_height() / 2, f"{w:.2f}", va="center", fontsize=8.0, color="#1f7a6e")
    axes[0].set_yticks(y)
    axes[0].set_yticklabels(corr_df["Feature"])
    axes[0].set_xlim(0, 1.02)
    axes[0].set_xlabel("Correlation with Good Product (Rating ≥ 4.3)")
    axes[0].set_title("Factor Correlation with Good Product", fontsize=11.5, pad=10)
    axes[0].legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#d0d7de")

    # Right: Normalized Mean comparison (Good vs Not Good)
    compare_features = ["Rating", "Storage", "Memory", "Original Price", "Selling Price", "Discount", "Discount_Pct"]
    ratio_rows = []
    for f in compare_features:
        mg = clean_df.loc[clean_df["Good_Product"] == 1, f].mean()
        mn = clean_df.loc[clean_df["Good_Product"] == 0, f].mean()
        pct_diff = ((mg - mn) / mn) * 100.0 if mn != 0 else 0.0
        ratio_rows.append({"Feature": f, "Pct_Higher": pct_diff})
    ratio_df = pd.DataFrame(ratio_rows).sort_values("Pct_Higher", ascending=True)

    colors = [CORAL if v > 50 else AMBER for v in ratio_df["Pct_Higher"]]
    bars = axes[1].barh(ratio_df["Feature"], ratio_df["Pct_Higher"], color=colors, height=0.60)
    for b in bars:
        w = b.get_width()
        axes[1].text(w + 2, b.get_y() + b.get_height() / 2, f"+{w:.1f}%", va="center", fontsize=8.5, fontweight="bold", color="#24292f")
    axes[1].set_xlim(0, ratio_df["Pct_Higher"].max() * 1.22)
    axes[1].set_xlabel("% Higher Mean in Good vs. Not Good Mobiles")
    axes[1].set_title("Average Feature Lift for Good Products", fontsize=11.5, pad=10)

    fig.suptitle('Q10. Factors Determining Whether a Mobile Is a "Good Product"', fontsize=14.2, fontweight="bold", x=0.04, ha="left", y=0.98)
    fig.text(
        0.04, 0.915,
        f"Good Product = Rating ≥ 4.3 ({q10['good_count']} / {q10['total_count']} = {q10['good_pct']:.1f}%)  |  Excluding Rating itself, Storage & Memory show the strongest relationship",
        fontsize=9.6, color=SLATE
    )
    fig.subplots_adjust(top=0.82)
    sns.despine(left=True)
    save_fig(fig, "q10_good_product_factors.png")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def main() -> None:
    print(f"Loading dataset from: {DATASET_PATH}")
    df = clean_dataset(load_dataset(DATASET_PATH, sheet_name="Sales"))

    plot_q1(df)
    plot_q2(df)
    plot_q3(df)
    plot_q4(df)
    plot_q5(df)
    plot_q6(df)
    plot_q7(df)
    plot_q8(df)
    plot_q9(df)
    plot_q10(df)

    print(f"\nAll 10 visualizations generated successfully in: {SCRIPT_DIR}")


if __name__ == "__main__":
    main()
