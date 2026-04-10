# CLAUDE.md — USAF_CENSUS_RunBook Context

## What This Project Is

An automated SIMBA pipeline that scrapes the **U.S. Census Bureau Annual Survey of Public Pensions (ASPP)** GS00PP02 dataset, extracts financial data for defined benefit pension systems, and outputs it in SIMBA-standard format (DATA CSV + META XLS + ZIP).

## Architecture (5 files + entry point)

```
main.py → orchestrator.py → scraper.py → extractor.py → file_generator.py
                                ↑
                            config.py (imported by all)
```

### config.py
- **All** constants, paths, URLs, browser settings
- **21 series definitions** — absolute order, each is a tuple: `(series_code, description, govt_type_filter, agg_desc_filter)`
- `FILTER_TO_COL_INDEX` dict: maps `(govt_type, agg_meaning)` → column index
- `get_fiscal_year_months(year)` — returns 12 month strings for the fiscal year (July prev_year to June year)
- `AMOUNT_DIVISOR = 1000` — raw census dollars divided by this
- `TARGET_YEAR = None` — auto-detect, or set to specific year
- `HEADLESS_MODE = True` — set False to see browser during dev

### scraper.py
- Selenium stealth Chrome driver with human-like delays
- **3-page navigation**: census.gov tables → table detail → data.census.gov dashboard
- Key function: `download()` → returns `(file_path, detected_year)`
- Dynamic year detection from tab elements
- Interacts with data.census.gov toolbar buttons by ID: `#toolbar-button-pivot`, `#toolbar-button-download`
- Handles download modal: selects Excel radio, clicks DOWNLOAD DATA
- Polls download dir for `.xlsx` file (no `.crdownload` partials)

### extractor.py
- Class: `CensusExcelParser`
- Key method: `parse_excel(file_path, target_year=None)`
- Dynamically finds "Data" sheet (skips "Information" sheet)
- Dynamically finds header row by looking for "Year" + "Amount" columns
- Parses amounts from strings with commas (e.g., "305,791,756,592")
- Filters: `year == latest`, `geo_name == "United States"`
- Maps each record to series column via `config.FILTER_TO_COL_INDEX[(govt_type, agg_meaning)]`
- Divides amounts by `config.AMOUNT_DIVISOR` (1000)
- Returns dict with `series_values`, `reporting_year`, `fiscal_months`

### file_generator.py
- Class: `FileGenerator`
- Key method: `generate_files(parsed_data, output_dir)`
- Reads master CSV from `Master_data/Master_USAF_CENSUS_DATA.csv` to preserve existing data
- Updates/adds rows for the fiscal year months (same value for all 12 months)
- Creates: DATA CSV (2 header rows + data), META XLS (xlwt), ZIP
- Copies to `output/latest/` folder (clears previous latest first)

### orchestrator.py
- Function: `main()` → returns 0 or 1
- Wires: `download()` → `parse_excel()` → `generate_files()`
- Sets up logging to stdout

### main.py
- One-liner: `sys.exit(main())`

## Data Flow Summary

```
Census GS00PP02 Excel (480 rows, 9 columns, years 2017-2024)
    ↓ filter: year=2024, geo="United States" → 60 records
    ↓ map: (govt_type, agg_meaning) → 21 series columns
    ↓ transform: amount / 1000
    ↓ expand: 1 value → 12 fiscal year months (2023-07..2024-06)
    ↓
Output CSV: 12 rows × 21 columns (same value repeated per month)
```

## Key Mapping: Downloaded Excel → Output Series

The downloaded Excel has these relevant columns:
- `Meaning of Type of Government`: "State and Local" | "State" | "Local"
- `Meaning of Aggregate Description`: "Total Contributions" | "Employee contributions" | "Government contributions" | "Earnings on Investments" | "Total Benefits Paid" | "Administrative Costs" | "Withdrawals"
- `Amount`: raw dollars with commas as string

Each unique `(govt_type, agg_meaning)` pair maps to exactly one of the 21 output columns.

## Important Conventions

- **No hardcoded years** — everything is dynamic
- **Column order is absolute** — defined in `SERIES_DEFINITIONS` in config.py, never reorder
- **Headers are absolute** — row 1 = series codes, row 2 = descriptions, exactly as in master CSV
- **Amount transformation** — always divide by 1000, output with 3 decimal places
- **Fiscal year** — reporting year N = months (N-1)-07 through N-06
- **Not cumulative** — always trust the source; rebuild from source each run
- **Master CSV** — used as template to preserve headers and existing data for other fiscal years
- **Timestamped output** — each run creates `output/<YYYYMMDD_HHMMSS>/` plus updates `output/latest/`
- **Downloads** — each run creates `downloads/<YYYYMMDD_HHMMSS>/`

## Reference Architecture

This pipeline follows the same architecture as `D:\Projects\SIMBA-RUNBOOKS\Runbook_RELPRCLVLINDX\` — same file structure, same patterns. The PIPELINE_PROMPT at `Runbook_RELPRCLVLINDX\Project_information\PIPELINE_PROMPT.md` defines the standard.

## Docker Runtime

- Runs in Linux Ubuntu Docker container
- All packages pre-installed (selenium, selenium-stealth, openpyxl, xlwt)
- Script folder mounted at `/app`, output at `/app/output`
- Entry: `python main.py`
- `HEADLESS_MODE` must be `True` in Docker (no display)
- Uses `os.path.join()` everywhere, no Windows-only paths

## Testing

To test locally with visible browser:
1. Set `HEADLESS_MODE = False` in config.py
2. Run `python main.py`
3. Set back to `True` when done

To test just the extractor against a sample file:
```python
from extractor import CensusExcelParser
parser = CensusExcelParser()
result = parser.parse_excel('path/to/downloaded.xlsx')
print(result['series_values'])  # {col_idx: value, ...}
```
