"""
generate_report.py
-------------------
Turns the cleaned data + cleaning log into automated deliverables:
  1. An Excel workbook (openpyxl) with:
       - "Cleaning Log" sheet — audit trail of every fix applied
       - "Cleaned Data" sheet — the full cleaned dataset
       - "Summary" sheet — formula-driven aggregates (SUMIFS/AVERAGEIFS/
         COUNTIFS) by Region and Category, plus a native bar chart
  2. PNG visual summaries (matplotlib) for a quick at-a-glance view.

Formulas are written as real Excel formulas (not hardcoded numbers) so
the workbook recalculates if the "Cleaned Data" sheet is edited later.
Run scripts/recalc.py on the output afterward (see main.py) to bake in
cached values that Excel/previewers can display immediately.
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PLOTS_DIR = os.path.join(_PROJECT_ROOT, "outputs", "plots")
REPORTS_DIR = os.path.join(_PROJECT_ROOT, "outputs", "reports")
os.makedirs(PLOTS_DIR, exist_ok=True)
os.makedirs(REPORTS_DIR, exist_ok=True)

FONT_NAME = "Arial"
HEADER_FILL = PatternFill(start_color="4C72B0", end_color="4C72B0", fill_type="solid")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT_NAME)


def _style_header_row(ws, row_idx, n_cols):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")


def _autofit(ws, n_cols, width=18):
    for c in range(1, n_cols + 1):
        ws.column_dimensions[get_column_letter(c)].width = width


# ---------------------------------------------------------------------
# Visual summaries (PNG)
# ---------------------------------------------------------------------
def make_plots(df, log):
    # 1. Revenue by category
    fig, ax = plt.subplots(figsize=(8, 5))
    rev_by_cat = df.groupby("Category")["Revenue"].sum().sort_values(ascending=False)
    ax.bar(rev_by_cat.index, rev_by_cat.values, color="#4C72B0")
    ax.set_title("Total Revenue by Category")
    ax.set_ylabel("Revenue ($)")
    fig.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, "revenue_by_category.png"), dpi=150)
    plt.close(fig)

    # 2. Monthly revenue trend
    fig, ax = plt.subplots(figsize=(10, 5))
    monthly = df.set_index("OrderDate").resample("ME")["Revenue"].sum()
    ax.plot(monthly.index, monthly.values, marker="o", color="#C44E52")
    ax.set_title("Monthly Revenue Trend")
    ax.set_ylabel("Revenue ($)")
    ax.set_xlabel("Month")
    fig.autofmt_xdate()
    fig.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, "monthly_revenue_trend.png"), dpi=150)
    plt.close(fig)

    # 3. Revenue by region
    fig, ax = plt.subplots(figsize=(8, 5))
    rev_by_region = df.groupby("Region")["Revenue"].sum().sort_values(ascending=False)
    ax.bar(rev_by_region.index, rev_by_region.values, color="#55A868")
    ax.set_title("Total Revenue by Region")
    ax.set_ylabel("Revenue ($)")
    fig.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, "revenue_by_region.png"), dpi=150)
    plt.close(fig)

    # 4. Data-quality summary (what the cleaning step fixed)
    fig, ax = plt.subplots(figsize=(9, 5))
    issues = {
        "Duplicates removed": log["duplicate_rows_removed"],
        "Region fixed/filled": log["Region_text_normalized"] + log["Region_missing_filled_unknown"],
        "Gender standardized/filled": log["Gender_labels_standardized"] + log["Gender_missing_filled_unknown"],
        "Quantity imputed": log["Quantity_missing_imputed_median"],
        "UnitPrice imputed": log["UnitPrice_missing_imputed_median"],
        "Revenue imputed": log["Revenue_missing_imputed_median"],
    }
    ax.barh(list(issues.keys()), list(issues.values()), color="#8172B2")
    ax.set_title("Data Quality Issues Fixed by Automated Cleaning")
    ax.set_xlabel("Number of records affected")
    fig.tight_layout()
    fig.savefig(os.path.join(PLOTS_DIR, "data_quality_summary.png"), dpi=150)
    plt.close(fig)


# ---------------------------------------------------------------------
# Excel workbook
# ---------------------------------------------------------------------
def make_excel_report(df, log):
    wb = Workbook()

    # --- Sheet 1: Cleaning Log ---
    ws_log = wb.active
    ws_log.title = "Cleaning Log"
    ws_log.append(["Cleaning Step", "Records Affected"])
    _style_header_row(ws_log, 1, 2)
    for step, count in log.items():
        ws_log.append([step.replace("_", " "), count])
    for r in range(2, ws_log.max_row + 1):
        ws_log.cell(row=r, column=1).font = BODY_FONT
        ws_log.cell(row=r, column=2).font = BODY_FONT
    _autofit(ws_log, 2, width=38)
    ws_log.column_dimensions["B"].width = 18

    # --- Sheet 2: Cleaned Data ---
    ws_data = wb.create_sheet("Cleaned Data")
    cols = list(df.columns)
    ws_data.append(cols)
    _style_header_row(ws_data, 1, len(cols))
    df_out = df.copy()
    df_out["OrderDate"] = df_out["OrderDate"].dt.strftime("%Y-%m-%d")
    for row in df_out.itertuples(index=False):
        ws_data.append(list(row))
    for r in range(2, ws_data.max_row + 1):
        for c in range(1, len(cols) + 1):
            ws_data.cell(row=r, column=c).font = BODY_FONT
    _autofit(ws_data, len(cols), width=15)

    n_rows = ws_data.max_row  # includes header
    region_col = get_column_letter(cols.index("Region") + 1)
    category_col = get_column_letter(cols.index("Category") + 1)
    revenue_col = get_column_letter(cols.index("Revenue") + 1)
    qty_col = get_column_letter(cols.index("Quantity") + 1)

    # --- Sheet 3: Summary (formula-driven) ---
    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Category", "Total Revenue", "Total Units Sold", "Avg Order Value"])
    _style_header_row(ws_sum, 1, 4)

    categories = sorted(df["Category"].dropna().unique().tolist())
    start_row = 2
    for i, cat in enumerate(categories):
        r = start_row + i
        ws_sum.cell(row=r, column=1, value=cat).font = BODY_FONT
        ws_sum.cell(row=r, column=2,
                    value=f"=SUMIFS('Cleaned Data'!{revenue_col}2:{revenue_col}{n_rows},"
                          f"'Cleaned Data'!{category_col}2:{category_col}{n_rows},A{r})").font = BODY_FONT
        ws_sum.cell(row=r, column=3,
                    value=f"=SUMIFS('Cleaned Data'!{qty_col}2:{qty_col}{n_rows},"
                          f"'Cleaned Data'!{category_col}2:{category_col}{n_rows},A{r})").font = BODY_FONT
        ws_sum.cell(row=r, column=4,
                    value=f"=AVERAGEIFS('Cleaned Data'!{revenue_col}2:{revenue_col}{n_rows},"
                          f"'Cleaned Data'!{category_col}2:{category_col}{n_rows},A{r})").font = BODY_FONT
        for c in range(2, 5):
            ws_sum.cell(row=r, column=c).number_format = "$#,##0.00"

    total_row = start_row + len(categories)
    ws_sum.cell(row=total_row, column=1, value="Grand Total").font = Font(name=FONT_NAME, bold=True)
    ws_sum.cell(row=total_row, column=2,
                value=f"=SUM(B{start_row}:B{total_row-1})").font = Font(name=FONT_NAME, bold=True)
    ws_sum.cell(row=total_row, column=3,
                value=f"=SUM(C{start_row}:C{total_row-1})").font = Font(name=FONT_NAME, bold=True)
    ws_sum.cell(row=total_row, column=2).number_format = "$#,##0.00"
    ws_sum.cell(row=total_row, column=3).number_format = "$#,##0.00"
    _autofit(ws_sum, 4, width=20)

    # Native Excel bar chart driven by the Summary sheet formulas
    chart = BarChart()
    chart.title = "Total Revenue by Category"
    chart.y_axis.title = "Revenue ($)"
    chart.x_axis.title = "Category"
    data_ref = Reference(ws_sum, min_col=2, min_row=1, max_row=start_row + len(categories) - 1)
    cats_ref = Reference(ws_sum, min_col=1, min_row=start_row, max_row=start_row + len(categories) - 1)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws_sum.add_chart(chart, "F2")

    # --- Sheet 4: Region Summary ---
    ws_region = wb.create_sheet("Region Summary")
    ws_region.append(["Region", "Total Revenue", "Order Count"])
    _style_header_row(ws_region, 1, 3)
    regions = sorted(df["Region"].dropna().unique().tolist())
    start_row_r = 2
    for i, reg in enumerate(regions):
        r = start_row_r + i
        ws_region.cell(row=r, column=1, value=reg).font = BODY_FONT
        ws_region.cell(row=r, column=2,
                        value=f"=SUMIFS('Cleaned Data'!{revenue_col}2:{revenue_col}{n_rows},"
                              f"'Cleaned Data'!{region_col}2:{region_col}{n_rows},A{r})").font = BODY_FONT
        ws_region.cell(row=r, column=3,
                        value=f"=COUNTIFS('Cleaned Data'!{region_col}2:{region_col}{n_rows},A{r})").font = BODY_FONT
        ws_region.cell(row=r, column=2).number_format = "$#,##0.00"
    _autofit(ws_region, 3, width=20)

    out_path = os.path.join(REPORTS_DIR, "sales_report.xlsx")
    wb.save(out_path)
    return out_path


def run():
    clean_path = os.path.join(_PROJECT_ROOT, "data", "cleaned_sales_data.csv")
    df = pd.read_csv(clean_path, parse_dates=["OrderDate"])

    import json
    log_path = os.path.join(_PROJECT_ROOT, "data", "cleaning_log.json")
    with open(log_path) as f:
        log = json.load(f)

    make_plots(df, log)
    excel_path = make_excel_report(df, log)
    print(f"Excel report saved -> {excel_path}")
    print(f"Plots saved -> {PLOTS_DIR}")
    return excel_path


if __name__ == "__main__":
    run()
