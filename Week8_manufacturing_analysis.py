"""
Sipho Madlanga - Week 8, Data Analyst track
Manufacturing Line Productivity, Downtime and Operational Efficiency Analysis

Run from inside your Week8_Manufacturing project folder:
    python3 Week8_manufacturing_analysis.py

Outputs:
    data-clean/Manufacturing_Line_Productivity_CLEAN.xlsx  (feeds Power BI)
    outputs/downtime_by_factor.png
    outputs/actual_vs_minimum_by_product.png
"""
import os
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")   # saves charts to files without popping windows
import matplotlib.pyplot as plt

# ============================================================
# STEP 0 - PROJECT PATHS (raw data is never written to)
# ============================================================
BASE  = os.path.expanduser("~/Desktop/Week8_Manufacturing")   # <- ADJUST if needed
RAW   = BASE
CLEAN = os.path.join(BASE, "data-clean")
OUT   = os.path.join(BASE, "outputs")
os.makedirs(CLEAN, exist_ok=True)
os.makedirs(OUT, exist_ok=True)
FILE_PATH = os.path.join(RAW, "Manufacturing_Line_Productivity.xlsx")
assert os.path.exists(FILE_PATH), f"Workbook not found at {FILE_PATH} - check BASE"

# ============================================================
# TASK 1 - DATA UNDERSTANDING AND PREPARATION
# ============================================================
print("=" * 70)
print("TASK 1 - load, inspect, reshape, join")
print("=" * 70)

line_productivity = pd.read_excel(FILE_PATH, sheet_name="Line productivity")
products          = pd.read_excel(FILE_PATH, sheet_name="Products")
downtime_factors  = pd.read_excel(FILE_PATH, sheet_name="Downtime factors")

# The Line downtime sheet hides its real header (Batch + factor numbers 1-12)
# on its SECOND row, so it is loaded with header=None and rebuilt.
line_downtime_raw = pd.read_excel(FILE_PATH, sheet_name="Line downtime", header=None)
line_downtime_wide = line_downtime_raw.iloc[2:].reset_index(drop=True)
factor_ids = [int(v) for v in line_downtime_raw.iloc[1].tolist()[1:]]
line_downtime_wide.columns = ["Batch"] + factor_ids
line_downtime_wide["Batch"] = line_downtime_wide["Batch"].astype(int)
print("Shapes:", line_productivity.shape, products.shape,
      downtime_factors.shape, line_downtime_wide.shape)

for name, table in [("Line productivity", line_productivity), ("Products", products),
                    ("Downtime factors", downtime_factors), ("Line downtime", line_downtime_wide)]:
    print(f"{name}: missing={int(table.isna().sum().sum())}, duplicates={int(table.duplicated().sum())}")
print("Rows in Line productivity:", len(line_productivity),
      "| unique Batch IDs:", line_productivity["Batch"].nunique())

# ID relationship checks
products_used, products_known = set(line_productivity["Product"]), set(products["Product"])
print("Products used but not in Products table:", products_used - products_known)
batch_col   = "Batch"
factor_cols = [c for c in line_downtime_wide.columns if c != batch_col]
factors_used, factors_known = set(factor_cols), set(downtime_factors["Factor"])
print("Factor columns not in Downtime factors:", factors_used - factors_known)
print("Operators:", sorted(line_productivity["Operator"].unique()))
print("Batches present in Line downtime:", line_downtime_wide[batch_col].nunique())

# Reshape wide -> long, then keep one row per real delay event.
# Assumption (documented): a blank cell means no downtime was recorded
# for that factor on that batch; zero-minute entries are excluded.
line_downtime_long = line_downtime_wide.melt(
    id_vars=[batch_col], value_vars=factor_cols,
    var_name="Factor", value_name="Downtime_Minutes")
downtime_recorded = line_downtime_long.dropna(subset=["Downtime_Minutes"])
downtime_recorded = downtime_recorded[downtime_recorded["Downtime_Minutes"] > 0].copy()
print("Events kept:", len(downtime_recorded),
      "| batches with events:", downtime_recorded["Batch"].nunique())
print("Factors that never occurred:",
      sorted(factors_known - set(downtime_recorded["Factor"])))

# Joins
batches = line_productivity.merge(products, on="Product", how="left")
batches = batches.rename(columns={"Min batch time": "Min_Batch_Time_Min"})
downtime_full = downtime_recorded.merge(downtime_factors, on="Factor", how="left")
downtime_full = downtime_full.merge(
    line_productivity[["Batch", "Product", "Operator"]], on="Batch", how="left")
print("Batches after join:", batches.shape,
      "| events missing description:", int(downtime_full["Description"].isna().sum()))

# ============================================================
# TASK 2 - PRODUCTION EFFICIENCY ANALYSIS
# ============================================================
print()
print("=" * 70)
print("TASK 2 - production efficiency")
print("=" * 70)

batches["Date"] = pd.to_datetime(batches["Date"])

def time_to_minutes(value):
    """Convert any Excel time-of-day to minutes past midnight.
    Immune to Excel's date-serial quirk (the midnight batch's end time
    arrives as a datetime stamped 1900-01-01)."""
    if pd.isna(value):
        return np.nan
    return value.hour * 60 + value.minute + value.second / 60

batches["start_min"] = batches["Start Time"].map(time_to_minutes)
batches["end_min"]   = batches["End Time"].map(time_to_minutes)
raw_minutes = batches["end_min"] - batches["start_min"]
midnight_crossed = raw_minutes < 0
print("Batches crossing midnight:", int(midnight_crossed.sum()))
batches["Actual_Duration_Min"] = raw_minutes.where(~midnight_crossed, raw_minutes + 24 * 60)

batches["Excess_Time_Min"] = batches["Actual_Duration_Min"] - batches["Min_Batch_Time_Min"]

total_standard = batches["Min_Batch_Time_Min"].sum()
total_actual   = batches["Actual_Duration_Min"].sum()
overall_efficiency = total_standard / total_actual * 100
print(f"Total standard: {total_standard:,.0f} min | total actual: {total_actual:,.0f} min")
print(f"Overall production efficiency: {overall_efficiency:.1f}%")

def efficiency_table(df, group_col):
    t = df.groupby(group_col).agg(
        batches_produced=("Batch", "count"),
        total_actual_min=("Actual_Duration_Min", "sum"),
        total_standard_min=("Min_Batch_Time_Min", "sum"))
    t["efficiency_pct"] = t["total_standard_min"] / t["total_actual_min"] * 100
    return t.sort_values("efficiency_pct")

print()
print("Efficiency by product:")
print(efficiency_table(batches, "Product").round(1).to_string())
print()
print("Efficiency by operator:")
print(efficiency_table(batches, "Operator").round(1).to_string())

# Significantly-longer rule (documented): at least 50% over standard
batches["excess_pct_of_standard"] = (
    batches["Excess_Time_Min"] / batches["Min_Batch_Time_Min"] * 100)
significantly_longer = batches[batches["excess_pct_of_standard"] >= 50]
cols2 = ["Batch", "Date", "Product", "Operator", "Actual_Duration_Min",
         "Min_Batch_Time_Min", "Excess_Time_Min"]
print()
print("Batches at least 50% over standard:", len(significantly_longer))
print(significantly_longer[cols2].sort_values("Excess_Time_Min", ascending=False).to_string())

# ============================================================
# TASK 3 - DOWNTIME ANALYSIS
# ============================================================
print()
print("=" * 70)
print("TASK 3 - downtime analysis")
print("=" * 70)

downtime_by_factor = downtime_full.groupby("Description").agg(
    total_minutes=("Downtime_Minutes", "sum"),
    batches_affected=("Batch", "nunique")).sort_values("total_minutes", ascending=False)
downtime_by_factor["pct_of_total"] = (
    downtime_by_factor["total_minutes"] / downtime_by_factor["total_minutes"].sum() * 100)
print(downtime_by_factor.round(1).to_string())

downtime_by_product = downtime_full.groupby("Product").agg(
    total_minutes=("Downtime_Minutes", "sum"),
    batches_affected=("Batch", "nunique")).sort_values("total_minutes", ascending=False)
downtime_by_operator = downtime_full.groupby("Operator").agg(
    total_minutes=("Downtime_Minutes", "sum"),
    batches_affected=("Batch", "nunique")).sort_values("total_minutes", ascending=False)
print()
print("Downtime by product:")
print(downtime_by_product.round(1).to_string())
print()
print("Downtime by operator:")
print(downtime_by_operator.round(1).to_string())

factor_by_product = downtime_full.pivot_table(
    index="Description", columns="Product", values="Downtime_Minutes",
    aggfunc="sum", fill_value=0)
print()
print("Factor x product matrix (minutes):")
print(factor_by_product.round(0).to_string())

top_factors = downtime_by_factor.head(10)
fig, ax = plt.subplots(figsize=(8, 5))
ax.barh(top_factors.index, top_factors["total_minutes"], color="#0072B2")
ax.invert_yaxis()
ax.set_xlabel("Downtime minutes")
ax.set_title("Total downtime minutes by factor")
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "downtime_by_factor.png"), dpi=150)
plt.close(fig)

# Reconciliation: does recorded downtime explain excess time?
downtime_per_batch = downtime_full.groupby("Batch")["Downtime_Minutes"].sum()
batches["Recorded_Downtime_Min"] = batches["Batch"].map(downtime_per_batch)
batches["Recorded_Downtime_Min"] = batches["Recorded_Downtime_Min"].fillna(0)
batches["Unexplained_Gap_Min"] = batches["Excess_Time_Min"] - batches["Recorded_Downtime_Min"]
print()
print("Gap>0 (unlogged excess):", int((batches["Unexplained_Gap_Min"] > 0).sum()),
      "| Gap==0:", int((batches["Unexplained_Gap_Min"] == 0).sum()),
      "| Gap<0 (beat minimum):", int((batches["Unexplained_Gap_Min"] < 0).sum()))

# ============================================================
# TASK 4 - OPERATOR PERFORMANCE ANALYSIS
# ============================================================
print()
print("=" * 70)
print("TASK 4 - operator performance")
print("=" * 70)

operator_summary = batches.groupby("Operator").agg(
    batches_handled=("Batch", "count"),
    avg_actual_min=("Actual_Duration_Min", "mean"),
    avg_excess_min=("Excess_Time_Min", "mean"),
    total_actual_min=("Actual_Duration_Min", "sum"),
    total_standard_min=("Min_Batch_Time_Min", "sum")).reset_index()
operator_summary["efficiency_pct"] = (
    operator_summary["total_standard_min"] / operator_summary["total_actual_min"] * 100)
downtime_by_op = (downtime_full.groupby("Operator")["Downtime_Minutes"].sum()
                  .reset_index().rename(columns={"Downtime_Minutes": "total_downtime_min"}))
operator_summary = operator_summary.merge(downtime_by_op, on="Operator", how="left")
operator_summary["total_downtime_min"] = operator_summary["total_downtime_min"].fillna(0)

def is_operator_error(series):
    return series.astype(str).str.lower().isin(["yes", "y", "true", "1"])

operator_error_downtime = downtime_full[is_operator_error(downtime_full["Operator Error"])]
operator_error_minutes = operator_error_downtime.groupby("Operator").agg(
    operator_error_minutes=("Downtime_Minutes", "sum"),
    operator_error_events=("Batch", "count")).reset_index()
operator_summary = operator_summary.merge(operator_error_minutes, on="Operator", how="left")
operator_summary[["operator_error_minutes", "operator_error_events"]] = (
    operator_summary[["operator_error_minutes", "operator_error_events"]].fillna(0))

operator_summary["downtime_per_batch"] = (
    operator_summary["total_downtime_min"] / operator_summary["batches_handled"])
operator_summary["op_error_min_per_batch"] = (
    operator_summary["operator_error_minutes"] / operator_summary["batches_handled"])
print(operator_summary.round(1).to_string(index=False))

print()
print("Operator-error minutes by category:")
print(pd.crosstab(operator_error_downtime["Operator"],
                 operator_error_downtime["Description"],
                 values=operator_error_downtime["Downtime_Minutes"],
                 aggfunc="sum").fillna(0).round(0).to_string())

# ============================================================
# TASK 5 - PRODUCT PERFORMANCE ANALYSIS + EXPORT
# ============================================================
print()
print("=" * 70)
print("TASK 5 - product performance + export")
print("=" * 70)

product_summary = batches.groupby("Product").agg(
    batches_produced=("Batch", "count"),
    total_actual_min=("Actual_Duration_Min", "sum"),
    avg_actual_min=("Actual_Duration_Min", "mean"),
    total_standard_min=("Min_Batch_Time_Min", "sum")).reset_index()
product_summary["efficiency_pct"] = (
    product_summary["total_standard_min"] / product_summary["total_actual_min"] * 100)
product_summary = product_summary.merge(products, on="Product", how="left")
product_summary = product_summary.rename(columns={"Min batch time": "Min_Batch_Time_Min"})
product_downtime = downtime_full.groupby("Product")["Downtime_Minutes"].sum().reset_index()
product_summary = product_summary.merge(product_downtime, on="Product", how="left")
product_summary["Downtime_Minutes"] = product_summary["Downtime_Minutes"].fillna(0)
product_summary["avg_excess_min"] = (
    product_summary["avg_actual_min"] - product_summary["Min_Batch_Time_Min"])
cols5 = ["Product", "Flavor", "Size", "batches_produced", "Min_Batch_Time_Min",
         "avg_actual_min", "avg_excess_min", "efficiency_pct", "Downtime_Minutes"]
print(product_summary[cols5].sort_values("efficiency_pct").round(1).to_string(index=False))

factors_per_product = factor_by_product.T
print()
print("Worst factor per product:")
for product in factors_per_product.index:
    row = factors_per_product.loc[product]
    print(f"  {product}: {row.idxmax()} ({row.max():.0f} min)")

plot_data = product_summary.sort_values("Product")
fig, ax = plt.subplots(figsize=(8, 5))
x = np.arange(len(plot_data))
width = 0.4
ax.bar(x - width / 2, plot_data["Min_Batch_Time_Min"], width,
       label="Minimum (standard) time", color="#009E73")
ax.bar(x + width / 2, plot_data["avg_actual_min"], width,
       label="Average actual time", color="#0072B2")
ax.set_xticks(x)
ax.set_xticklabels(plot_data["Product"])
ax.set_ylabel("Minutes per batch")
ax.set_title("Average actual vs minimum production time, by product")
ax.legend(frameon=False)
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(OUT, "actual_vs_minimum_by_product.png"), dpi=150)
plt.close(fig)

export_batches = batches.drop(columns=["start_min", "end_min"])
CLEAN_FILE = os.path.join(CLEAN, "Manufacturing_Line_Productivity_CLEAN.xlsx")
with pd.ExcelWriter(CLEAN_FILE) as writer:
    export_batches.to_excel(writer, sheet_name="Batches", index=False)
    downtime_full.to_excel(writer, sheet_name="Downtime_Long", index=False)
    downtime_factors.to_excel(writer, sheet_name="Downtime_Factors", index=False)
    products.to_excel(writer, sheet_name="Products", index=False)

print()
print("Saved:", CLEAN_FILE)
print("Saved:", os.path.join(OUT, "downtime_by_factor.png"))
print("Saved:", os.path.join(OUT, "actual_vs_minimum_by_product.png"))
print()
print("PIPELINE COMPLETE - all Tasks 1-5 executed without errors.")

