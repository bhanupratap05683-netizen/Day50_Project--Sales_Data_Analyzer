"""
Day 50 — Sales Data Analyzer
End-to-End Pipeline: Load → Clean → Analyze → Visualize → Report
Phase 3 Capstone Project
"""

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings("ignore")

INPUT_FILE  = "Day50_Sales_Raw.xlsx"
OUTPUT_FILE = "Day50_Sales_Report.xlsx"
CHART_FILE  = "Day50_Sales_Charts.png"

# ─────────────────────────────────────────────
# STEP 1: LOAD
# ─────────────────────────────────────────────
def load_data(filepath):
    df = pd.read_excel(filepath, sheet_name="Raw_Sales_Data")
    print(f"[LOAD] Rows: {len(df)} | Columns: {list(df.columns)}")
    print(f"[LOAD] Missing values:\n{df.isnull().sum()}\n")
    return df

# ─────────────────────────────────────────────
# STEP 2: CLEAN
# ─────────────────────────────────────────────
def clean_data(df):
    original_count = len(df)

    # 2a. Remove exact duplicates
    df = df.drop_duplicates()
    print(f"[CLEAN] Duplicates removed: {original_count - len(df)}")

    # 2b. Strip whitespace + fix casing — Region, Product, Salesperson
    for col in ["Region", "Product", "Salesperson"]:
        df[col] = df[col].str.strip().str.title()

    # 2c. Fill missing Salesperson with "Unknown"
    df["Salesperson"] = df["Salesperson"].fillna("Unknown")

    # 2d. Fix missing Revenue = Units_Sold × Unit_Price
    missing_rev_mask = df["Revenue"].isnull()
    df.loc[missing_rev_mask, "Revenue"] = (
        df.loc[missing_rev_mask, "Units_Sold"] * df.loc[missing_rev_mask, "Unit_Price"]
    )
    print(f"[CLEAN] Revenue values recalculated: {missing_rev_mask.sum()}")

    # 2e. Remove outliers in Units_Sold using IQR method
    Q1 = df["Units_Sold"].quantile(0.25)
    Q3 = df["Units_Sold"].quantile(0.75)
    IQR = Q3 - Q1
    upper_bound = Q3 + 1.5 * IQR
    outlier_mask = df["Units_Sold"] > upper_bound
    print(f"[CLEAN] Outliers removed (Units_Sold > {upper_bound:.0f}): {outlier_mask.sum()} rows")
    df = df[~outlier_mask]

    # 2f. Parse Date column
    df["Date"] = pd.to_datetime(df["Date"])
    df["Month"]  = df["Date"].dt.to_period("M").astype(str)
    df["Quarter"] = df["Date"].dt.to_period("Q").astype(str)

    print(f"[CLEAN] Final clean rows: {len(df)}\n")
    return df

# ─────────────────────────────────────────────
# STEP 3: ANALYZE
# ─────────────────────────────────────────────
def analyze_data(df):
    # 3a. Revenue by Region
    region_summary = (
        df.groupby("Region")
          .agg(Total_Revenue=("Revenue", "sum"), Total_Units=("Units_Sold", "sum"), Transactions=("Revenue", "count"))
          .reset_index()
          .sort_values("Total_Revenue", ascending=False)
    )

    # 3b. Revenue by Product
    product_summary = (
        df.groupby("Product")
          .agg(Total_Revenue=("Revenue", "sum"), Avg_Units=("Units_Sold", "mean"))
          .reset_index()
          .sort_values("Total_Revenue", ascending=False)
    )

    # 3c. Monthly revenue trend
    monthly_trend = (
        df.groupby("Month")["Revenue"]
          .sum()
          .reset_index()
          .rename(columns={"Revenue": "Monthly_Revenue"})
    )

    # 3d. Salesperson performance
    sales_perf = (
        df.groupby("Salesperson")
          .agg(Total_Revenue=("Revenue", "sum"), Deals=("Revenue", "count"))
          .reset_index()
          .sort_values("Total_Revenue", ascending=False)
    )

    print("[ANALYZE] Region Summary:")
    print(region_summary.to_string(index=False))
    print("\n[ANALYZE] Product Summary:")
    print(product_summary.to_string(index=False))
    print()

    return region_summary, product_summary, monthly_trend, sales_perf

# ─────────────────────────────────────────────
# STEP 4: VISUALIZE
# ─────────────────────────────────────────────
def visualize(region_summary, product_summary, monthly_trend, sales_perf, save_path):
    fig = plt.figure(figsize=(16, 10), facecolor="#F8F9FA")
    fig.suptitle("Sales Performance Dashboard — 2024", fontsize=16, fontweight="bold", color="#1F4E79", y=0.98)

    gs = gridspec.GridSpec(2, 3, figure=fig, hspace=0.45, wspace=0.35)

    BLUE   = "#1F4E79"
    COLORS = ["#1F4E79", "#2E75B6", "#70AD47", "#ED7D31"]

    # Chart 1: Revenue by Region (bar)
    ax1 = fig.add_subplot(gs[0, 0])
    bars = ax1.bar(region_summary["Region"], region_summary["Total_Revenue"] / 1e6, color=COLORS[:len(region_summary)])
    ax1.set_title("Revenue by Region (₹M)", fontweight="bold", color=BLUE, fontsize=10)
    ax1.set_ylabel("Revenue (₹ Millions)")
    ax1.tick_params(axis="x", labelsize=8)
    for bar in bars:
        ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.01,
                 f"₹{bar.get_height():.2f}M", ha="center", va="bottom", fontsize=7)

    # Chart 2: Revenue by Product (horizontal bar)
    ax2 = fig.add_subplot(gs[0, 1])
    ax2.barh(product_summary["Product"], product_summary["Total_Revenue"] / 1e6, color=COLORS)
    ax2.set_title("Revenue by Product (₹M)", fontweight="bold", color=BLUE, fontsize=10)
    ax2.set_xlabel("Revenue (₹ Millions)")
    ax2.tick_params(axis="y", labelsize=8)

    # Chart 3: Monthly Revenue Trend (line)
    ax3 = fig.add_subplot(gs[0, 2])
    ax3.plot(monthly_trend["Month"], monthly_trend["Monthly_Revenue"] / 1e6,
             marker="o", color=BLUE, linewidth=2, markersize=5)
    ax3.fill_between(range(len(monthly_trend)), monthly_trend["Monthly_Revenue"] / 1e6,
                     alpha=0.15, color=BLUE)
    ax3.set_xticks(range(len(monthly_trend)))
    ax3.set_xticklabels(monthly_trend["Month"], rotation=45, ha="right", fontsize=7)
    ax3.set_title("Monthly Revenue Trend (₹M)", fontweight="bold", color=BLUE, fontsize=10)
    ax3.set_ylabel("Revenue (₹ Millions)")

    # Chart 4: Region share (pie)
    ax4 = fig.add_subplot(gs[1, 0])
    ax4.pie(region_summary["Total_Revenue"], labels=region_summary["Region"],
            autopct="%1.1f%%", colors=COLORS, startangle=90)
    ax4.set_title("Region Revenue Share", fontweight="bold", color=BLUE, fontsize=10)

    # Chart 5: Salesperson performance (bar)
    ax5 = fig.add_subplot(gs[1, 1:])
    x = range(len(sales_perf))
    ax5.bar(x, sales_perf["Total_Revenue"] / 1e6, color=COLORS[:len(sales_perf)])
    ax5.set_xticks(x)
    ax5.set_xticklabels(sales_perf["Salesperson"], fontsize=9)
    ax5.set_title("Salesperson Performance (₹M)", fontweight="bold", color=BLUE, fontsize=10)
    ax5.set_ylabel("Total Revenue (₹ Millions)")
    for i, (rev, deals) in enumerate(zip(sales_perf["Total_Revenue"], sales_perf["Deals"])):
        ax5.text(i, rev/1e6 + 0.01, f"₹{rev/1e6:.2f}M\n({deals} deals)",
                 ha="center", va="bottom", fontsize=8)

    plt.savefig(save_path, dpi=150, bbox_inches="tight", facecolor="#F8F9FA")
    plt.close()
    print(f"[VISUALIZE] Chart saved → {save_path}")

# ─────────────────────────────────────────────
# STEP 5: EXPORT REPORT TO EXCEL
# ─────────────────────────────────────────────
def export_report(df_clean, region_summary, product_summary, monthly_trend, sales_perf, output_path):
    HEADER_FILL  = PatternFill("solid", start_color="1F4E79")
    HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    CENTER       = Alignment(horizontal="center")
    thin         = Side(style="thin", color="D9D9D9")
    BORDER       = Border(left=thin, right=thin, top=thin, bottom=thin)
    ALT_FILL     = PatternFill("solid", start_color="EBF3FB")

    def write_sheet(ws, df, title, col_widths=None):
        ws.append([title])
        ws["A1"].font = Font(bold=True, name="Arial", size=12, color="1F4E79")
        ws.append([])
        ws.append(list(df.columns))
        for col in range(1, len(df.columns) + 1):
            c = ws.cell(row=3, column=col)
            c.fill = HEADER_FILL
            c.font = HEADER_FONT
            c.alignment = CENTER
            c.border = BORDER
        for r_idx, row in enumerate(df.itertuples(index=False), 4):
            for c_idx, val in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = Font(name="Arial", size=10)
                cell.alignment = CENTER
                cell.border = BORDER
                if r_idx % 2 == 0:
                    cell.fill = ALT_FILL
        if col_widths:
            for i, w in enumerate(col_widths, 1):
                ws.column_dimensions[get_column_letter(i)].width = w

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_clean.to_excel(writer, sheet_name="Clean_Data", index=False)
        region_summary.to_excel(writer, sheet_name="Region_Analysis", index=False)
        product_summary.to_excel(writer, sheet_name="Product_Analysis", index=False)
        monthly_trend.to_excel(writer, sheet_name="Monthly_Trend", index=False)
        sales_perf.to_excel(writer, sheet_name="Salesperson_Perf", index=False)

    print(f"[EXPORT] Report saved → {output_path}")

# ─────────────────────────────────────────────
# MAIN PIPELINE
# ─────────────────────────────────────────────
if __name__ == "__main__":
    print("=" * 55)
    print("  DAY 50 — SALES DATA ANALYZER PIPELINE")
    print("=" * 55)

    # Step 1
    df_raw = load_data(INPUT_FILE)

    # Step 2
    df_clean = clean_data(df_raw)

    # Step 3
    region_s, product_s, monthly_t, sales_p = analyze_data(df_clean)

    # Step 4
    visualize(region_s, product_s, monthly_t, sales_p, CHART_FILE)

    # Step 5
    export_report(df_clean, region_s, product_s, monthly_t, sales_p, OUTPUT_FILE)

    print("\n✅ Pipeline complete. Files generated:")
    print(f"   → {OUTPUT_FILE}")
    print(f"   → {CHART_FILE}")
