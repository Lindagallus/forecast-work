# 2026 Resource Plan Forecast Tool

## Overview

This Python script analyzes historical resource allocation data from an Excel workbook and generates monthly forecasts for 2026. It processes work descriptions and hours from monthly sheets, categorizes them into buckets, and uses time series forecasting to predict future resource allocation percentages.

## Purpose

The tool helps organizations:
- Forecast resource allocation across different work categories for the upcoming year
- Identify trends in how resources are distributed (Run, Grow, Transform, CreditLens, and other categories)
- Plan resource allocation based on historical patterns
- Break down "Other" categories into individual work types for detailed analysis

## Input Requirements

### Excel File Format
- **File Name**: `Resource Plan 2025.xlsx` (must be in the same directory as the script)
- **Sheet Names**: Must contain sheets named "Work Description & Hours [Month]" for each month (Jan, Feb, Mar, etc.)
- **Required Columns**:
  - Column 1: `Resource Name` (person names)
  - Column 2: `Work Description` (work category names)
  - Columns 3+: Daily hour columns (e.g., "Jan 1", "Jan 2", etc.)

### Data Structure
Each monthly sheet should contain:
- Rows with resource names and their work descriptions
- Daily hour entries for each work description
- Summary rows (automatically filtered out by the script)

## How It Works

### 1. Data Extraction
- Reads all 12 monthly sheets from the Excel workbook
- Extracts work descriptions and calculates total hours per category per month
- Filters out summary rows and "Report Total" rows
- Sums daily hours to get monthly totals per work description

### 2. Category Mapping
Work descriptions are automatically mapped to predefined buckets:
- **Run**: Contains "run" (but not "run/grow" which maps to Run)
- **Grow**: Contains "grow"
- **Transform**: Contains "transform" (but not "creditlens")
- **CreditLens**: Contains "creditlens" (checked before generic Transform)
- **Individual Categories**: All other work descriptions are kept as separate categories (not grouped)

### 3. Percentage Calculation
- Calculates total hours per month
- Computes percentage of total hours for each category/bucket per month
- Creates a time series of percentages for each category across 12 months

### 4. Forecasting
Uses exponential smoothing time series models:
- **Run Category**: Uses level-only model (no trend) with a minimum floor of 20% to prevent unrealistic decline to zero
- **Other Categories**: Uses trend-based exponential smoothing with minimum floors
- Generates 12-month forecasts (Jan 2026 through Dec 2026)
- Normalizes forecasts so percentages sum to 100% per month

### 5. Output Generation
Creates two output files:
- **CSV File**: `forecast_2026.csv` - Comma-separated values format
- **Excel File**: `forecast_2026.xlsx` - Excel format with formatted columns

## Output Format

The forecast output includes:
- **Month**: Jan-2026 through Dec-2026
- **Main Buckets** (with % suffix):
  - Run%
  - Grow%
  - Transform%
  - CreditLens%
- **Individual Categories** (alphabetically sorted):
  - All work descriptions that don't match main buckets are shown separately
  - Examples: Leave, Training, Team Operations, RM - Time Tracking, etc.

All percentages are normalized to sum to 100% for each month.

## Dependencies

Required Python packages:
- `pandas` - Data manipulation and Excel file reading
- `numpy` - Numerical operations
- `statsmodels` - Time series forecasting (ExponentialSmoothing)
- `openpyxl` - Excel file reading/writing engine

Install dependencies:
```bash
pip install pandas numpy statsmodels openpyxl
```

## Usage

### Running the Script

1. Ensure `Resource Plan 2025.xlsx` is in the same directory as the script
2. Run from command line:
   ```bash
   python forecast_2026.py
   ```

### Output Location

Output files are saved in the same directory as the script:
- `forecast_2026.csv`
- `forecast_2026.xlsx`

**Note**: If the Excel file is open when running the script, it will show a warning but continue. Close the file and re-run to update it.

## Key Features

1. **Automatic Category Detection**: Identifies and maps work descriptions to appropriate buckets
2. **Individual Category Breakdown**: Shows all "Other" categories separately instead of grouping them
3. **Trend-Aware Forecasting**: Uses time series models that account for trends in historical data
4. **Realistic Constraints**: Prevents Run category from declining to zero (maintains minimum floor)
5. **Normalized Output**: Ensures all percentages sum to 100% per month
6. **Multiple Output Formats**: Provides both CSV and Excel formats for different use cases

## Technical Details

### Forecasting Method
- Uses `statsmodels.tsa.api.ExponentialSmoothing` for time series forecasting
- Handles edge cases (all zeros, constant values, insufficient data)
- Applies minimum floors to prevent unrealistic forecasts
- Special handling for Run category to maintain business continuity assumptions

### Data Processing
- Automatically handles missing data and converts to numeric
- Filters out summary and total rows
- Aggregates multiple entries of the same work description per month
- Handles month name variations (e.g., "Sept" vs "September")

## Limitations

1. Requires at least 12 months of historical data
2. Forecast accuracy depends on data quality and consistency
3. Seasonal patterns may not be detected with only 12 months of data
4. Assumes historical trends will continue (may not account for planned changes)

## Troubleshooting

**Error: "Resource Plan 2025.xlsx not found"**
- Ensure the Excel file is in the same directory as the script
- Check the file name matches exactly (case-sensitive)

**Error: "Permission denied" when saving Excel**
- Close the Excel file if it's open
- The CSV file will still be saved successfully

**Forecast shows unexpected values**
- Check that work descriptions in Excel match expected patterns
- Review historical data percentages in the debug output
- Verify data quality in source Excel file

## Version History

- Initial version: Basic forecasting with 5 main buckets
- Updated: Added individual category breakdown for "Other" category
- Updated: Added special handling for Run category to prevent zero forecasts
- Updated: Added error handling for file operations
