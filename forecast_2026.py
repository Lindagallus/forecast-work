import pandas as pd
import numpy as np
import re
from statsmodels.tsa.seasonal import STL
from statsmodels.tsa.api import ExponentialSmoothing

# -----------------------------
# CONFIGURATION
# -----------------------------
file_path = "Resource Plan 2025.xlsx"

# Bucket mapping rules
def map_bucket(category):
    c = category.lower()

    # Explicit Grow
    if "grow" in c:
        return "Grow"

    # Run/Grow → Run (your corrected rule)
    if "run/grow" in c:
        return "Run"

    # Run
    if "run" in c:
        return "Run"

    # CreditLens (must come before generic Transform)
    if "creditlens" in c:
        return "CreditLens"

    # Transform
    if "transform" in c:
        return "Transform"

    # Everything else - keep original category name instead of grouping as "Other"
    return category


# -----------------------------
# LOAD ALL WORK DESCRIPTION SHEETS
# -----------------------------
xls = pd.ExcelFile(file_path, engine="openpyxl")
sheets = [s for s in xls.sheet_names if "Work Description & Hours" in s]

monthly_data = []

for sheet in sheets:
    df = pd.read_excel(xls, sheet_name=sheet, engine="openpyxl")

    # Identify month name
    month_name = sheet.replace("Work Description & Hours", "").strip()

    # Strip whitespace from column names
    df.columns = df.columns.str.strip()
    
    # Filter out summary rows and Report Total
    # Keep only rows where Resource Name (first column) is not NaN (actual data rows)
    resource_col = df.columns[0]  # First column is Resource Name
    df = df[df[resource_col].notna()]
    
    # Remove "Report Total" row if it exists
    df = df[~df[resource_col].astype(str).str.lower().str.contains("report total", na=False)]

    # Get the Work Description column (column 1)
    work_desc_col = df.columns[1]  # Second column is Work Description
    
    # Get all daily hour columns (everything after Work Description)
    # These are columns with dates/days (like "Jan 1", "Jan 2", etc.)
    daily_cols = [col for col in df.columns[2:]]  # All columns from index 2 onwards
    
    # Convert daily columns to numeric and sum them to get total hours per row
    for col in daily_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    
    # Sum all daily columns to get total hours per work description
    df["total_hours"] = df[daily_cols].sum(axis=1)

    # Group by Work Description to aggregate hours (in case same description appears multiple times)
    grouped = df.groupby(work_desc_col)["total_hours"].sum().reset_index()

    # Extract category totals
    for _, row in grouped.iterrows():
        cat = row[work_desc_col]
        total = row["total_hours"]
        
        # Skip if category is NaN or empty
        if pd.isna(cat) or str(cat).strip() == "":
            continue

        monthly_data.append({
            "month": month_name,
            "category": str(cat).strip(),
            "hours": total
        })

# Assemble into DataFrame
data = pd.DataFrame(monthly_data)

# Convert hours to numeric (handles strings, NaN, etc.)
data["hours"] = pd.to_numeric(data["hours"], errors="coerce").fillna(0)

# -----------------------------
# MAP TO BUCKETS
# -----------------------------
data["bucket"] = data["category"].apply(map_bucket)

# -----------------------------
# AGGREGATE PERCENTAGES BY MONTH + BUCKET
# -----------------------------
# Total hours per month
month_totals = data.groupby("month")["hours"].sum().rename("month_total")

df = data.merge(month_totals, on="month")
df["pct"] = df["hours"] / df["month_total"]

# Aggregate into buckets
bucket_ts = df.groupby(["month","bucket"])["pct"].sum().reset_index()

# Pivot → Wide format month × bucket
pivot = bucket_ts.pivot(index="month", columns="bucket", values="pct").fillna(0)

# Ensure consistent month ordering
month_order = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sept","Oct","Nov","Dec"]
pivot = pivot.reindex(month_order)

# Fill NaN values with 0
pivot = pivot.fillna(0)

# Define main buckets (these will appear first in output)
main_buckets = ["Run","Grow","Transform","CreditLens"]

# Get all categories (buckets) that exist in the data
all_buckets = list(pivot.columns)

# Separate main buckets from other categories
other_categories = [b for b in all_buckets if b not in main_buckets]

# Sort other categories alphabetically for consistent output
other_categories.sort()

# Create ordered list: main buckets first, then other categories
ordered_buckets = main_buckets + other_categories

# -----------------------------
# BUILD FORECAST FUNCTION
# -----------------------------
def forecast_series(series, bucket_name=None):
    """Fits a trend model to a 12-point monthly series and forecasts 12 months."""
    # Handle edge cases: all zeros or constant values
    if series.sum() == 0 or series.nunique() <= 1:
        # If all zeros or constant, return constant forecast
        return pd.Series([series.mean()] * 12)
    
    # Calculate recent average (excluding last month if it's an outlier like Dec with 0%)
    # Use last 6-9 months for more stable baseline
    recent_avg = series.iloc[-9:].mean()  # Last 9 months average
    min_floor = recent_avg * 0.5  # Set floor at 50% of recent average
    
    # For Run category specifically, use a more conservative approach
    # to prevent it from going to zero (Run work is typically ongoing)
    if bucket_name == "Run":
        # Use simple exponential smoothing without trend to avoid aggressive decline
        try:
            model = ExponentialSmoothing(
                series,
                trend=None,  # No trend for Run - use level only
                seasonal=None
            )
            fit = model.fit(optimized=True)
            forecast = fit.forecast(12)
            # Set minimum floor at 25% of recent average (but at least 20%)
            min_run = max(recent_avg * 0.25, 0.20)
            forecast[forecast < min_run] = min_run
            forecast[forecast < 0] = 0
            return forecast
        except Exception:
            # Fallback: use recent average with slight decline
            return pd.Series([max(recent_avg * 0.9, 0.20)] * 12)
    
    # For other categories, use trend-based forecasting
    try:
        model = ExponentialSmoothing(
            series,
            trend="add",
            seasonal=None
        )
        fit = model.fit(optimized=True)
        forecast = fit.forecast(12)
        # Apply minimum floor for other categories too (but less restrictive)
        forecast[forecast < min_floor] = min_floor
        forecast[forecast < 0] = 0
        return forecast
    except Exception:
        # If that fails, try simple exponential smoothing (no trend)
        try:
            model = ExponentialSmoothing(
                series,
                trend=None,
                seasonal=None
            )
            fit = model.fit(optimized=True)
            forecast = fit.forecast(12)
            forecast[forecast < min_floor] = min_floor
            forecast[forecast < 0] = 0
            return forecast
        except Exception:
            # Final fallback: use recent average
            return pd.Series([recent_avg] * 12)

# -----------------------------
# DEBUG: Show historical data
# -----------------------------
print("\nHistorical 2025 Data (Percentages by Bucket):")
print(pivot)
print("\n" + "="*60 + "\n")

# -----------------------------
# RUN FORECAST FOR EACH BUCKET/CATEGORY
# -----------------------------
forecast_results = {}

for b in ordered_buckets:
    if b in pivot.columns:
        series = pivot[b].astype(float)
        forecast = forecast_series(series, bucket_name=b if b in main_buckets else None)
        forecast_results[b] = forecast.values
    else:
        # If category doesn't exist, forecast zeros
        forecast_results[b] = [0.0] * 12

# -----------------------------
# BUILD FINAL FORECAST DATAFRAME
# -----------------------------
forecast_months = [
    "Jan-2026","Feb-2026","Mar-2026","Apr-2026","May-2026","Jun-2026",
    "Jul-2026","Aug-2026","Sept-2026","Oct-2026","Nov-2026","Dec-2026"
]

# Build DataFrame with all categories
forecast_dict = {"Month": forecast_months}
for bucket in ordered_buckets:
    # Add % suffix to main buckets, keep original name for other categories
    if bucket in main_buckets:
        col_name = f"{bucket}%"
    else:
        col_name = bucket  # Keep original category name
    forecast_dict[col_name] = forecast_results[bucket]

forecast_df = pd.DataFrame(forecast_dict)

# Get all percentage columns (all columns except "Month")
pct_columns = [col for col in forecast_df.columns if col != "Month"]

# Normalize each month so percentages sum to 1.0
forecast_df_total = forecast_df[pct_columns].sum(axis=1)
forecast_df[pct_columns] = forecast_df[pct_columns].div(forecast_df_total, axis=0)

print("2026 Forecast:")
print(forecast_df)

# Save to CSV file
csv_output = "forecast_2026.csv"
forecast_df.to_csv(csv_output, index=False)
print(f"\nForecast saved to: {csv_output}")

# Save to Excel file
excel_output = "forecast_2026.xlsx"
try:
    forecast_df.to_excel(excel_output, index=False, engine="openpyxl")
    print(f"Forecast saved to: {excel_output}")
except PermissionError:
    print(f"Warning: Could not save to {excel_output} - file may be open in Excel.")
    print("Please close the file and run the script again, or use the CSV file instead.")
except Exception as e:
    print(f"Warning: Could not save to {excel_output} - {e}")
    print("CSV file has been saved successfully.")
