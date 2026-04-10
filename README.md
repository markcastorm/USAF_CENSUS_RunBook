# USAF_CENSUS_RunBook

Automated pipeline for downloading, extracting, and transforming data from the **U.S. Census Bureau Annual Survey of Public Pensions (ASPP)** — specifically the **GS00PP02** dataset (State and Locally-Administered Defined Benefit Pension Systems).

## Pipeline Overview

```
census.gov ASPP Tables Page
        │
        ▼
  [1] scraper.py ──► Navigate to latest year tab
        │              Click table link
        │              Click GS00PP02 dataset link → data.census.gov
        │              Open Pivot panel, verify columns
        │              Download → Excel → DOWNLOAD DATA
        │              Wait for .xlsx file
        ▼
  [2] extractor.py ──► Parse downloaded Excel ("Data" sheet)
        │               Filter: Year=latest, Geo="United States"
        │               Map 21 series by (govt_type, agg_meaning)
        │               Divide amounts by 1000
        │               Generate fiscal year month range
        ▼
  [3] file_generator.py ──► Read Master CSV (preserve existing data)
        │                     Update fiscal year rows with new values
        │                     Write DATA CSV, META XLS, ZIP
        │                     Copy to output/latest/
        ▼
  Output: output/<timestamp>/ + output/latest/
```

## File Structure

```
USAF_CENSUS_RunBook/
├── config.py            ← All constants, paths, 21 series mappings, fiscal year logic
├── scraper.py           ← Selenium stealth scraper (3-page navigation flow)
├── extractor.py         ← Parse GS00PP02 Excel, map to series, divide by 1000
├── file_generator.py    ← Generate DATA CSV, META XLS, ZIP outputs
├── orchestrator.py      ← Wires: download → extract → generate
├── main.py              ← Entry point: python main.py
├── Master_data/
│   └── Master_USAF_CENSUS_DATA.csv   ← Template with headers + existing data
├── Project_information/               ← Source docs, screenshots, sample HTML
├── downloads/                         ← (runtime) timestamped download folders
│   └── <YYYYMMDD_HHMMSS>/
└── output/                            ← (runtime) timestamped output folders
    ├── <YYYYMMDD_HHMMSS>/
    │   ├── USAF_CENSUS_DATA_<ts>.csv
    │   ├── USAF_CENSUS_META_<ts>.xls
    │   └── USAF_CENSUS_<ts>.zip
    └── latest/
        ├── USAF_CENSUS_DATA_latest.csv
        ├── USAF_CENSUS_META_latest.xls
        └── USAF_CENSUS_latest.zip
```

## Data Source

- **URL**: https://www.census.gov/programs-surveys/aspp/data/tables.All.List_19451930.html
- **Dataset**: `GOVSTIMESERIES.GS00PP02` — State and Locally-Administered Defined Benefit Pension Systems
- **Dashboard**: https://data.census.gov/table/GOVSTIMESERIES.GS00PP02

## 21 Series Definitions (Absolute Column Order)

3 government types × 7 metrics = 21 output columns.

### Government Types (from `Meaning of Type of Government`):
| Filter Value     | Code Prefix                    |
|------------------|--------------------------------|
| State and Local  | `USAPUBLICPENSIONFUNDS`        |
| State            | `USASTATEPUBLICPENSIONFUNDS`   |
| Local            | `USALOCALPUBLICPENSIONFUNDS`   |

### Metrics (from `Meaning of Aggregate Description`):
| Filter Value           | Agg Code | Metric Key               |
|------------------------|----------|--------------------------|
| Total Contributions    | PP0101   | TOTALCONTRIBUTIONS       |
| Employee contributions | PP0102   | PARTICIPANTCONTRIBUTIONS |
| Government contributions | PP0103 | EMPLOYERCONTRIBUTIONS    |
| Earnings on Investments | PP0104  | INVESTMENTEARNINGS       |
| Total Benefits Paid    | PP0105   | BENEFITSPAID             |
| Administrative Costs   | PP0106   | ADMINISTRATIVEEXPENSES   |
| Withdrawals            | PP0107   | OTHERWITHDRAWALS         |

### Series Code Pattern
```
{PREFIX}.{METRIC}.FLOW.BIGPIPE.FY.1@USCENSUS
```
Example: `USAPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS`

## Amount Transformation

```
Raw Census Amount (dollars):  305,791,756,592
÷ 1000
Output (thousands):           305,791,756.592
```

## Fiscal Year Logic

The reporting year runs July 1 of the previous year to June 30 of the reporting year.

| Reporting Year | Fiscal Months               |
|----------------|-----------------------------|
| 2024           | 2023-07 through 2024-06     |
| 2025           | 2024-07 through 2025-06     |

The same value is repeated for all 12 months in the fiscal year.

## Scraper Navigation Flow (3 Pages)

### Page 1: ASPP Tables Listing (`census.gov`)
- Year tabs at top (2024, 2023, 2022...) — auto-detect latest
- Click the year tab
- Click the table link: "20XX Annual Survey of Public Pensions: State & Local Tables"

### Page 2: Table Detail Page (`census.gov`)
- Find the GS00PP02 attachment link
- Click it → opens `data.census.gov` in new tab

### Page 3: Data Dashboard (`data.census.gov`)
- Wait for toolbar to load
- Click **Pivot** button (`#toolbar-button-pivot`) → opens column panel
- Verify 9 column checkboxes are checked in the ag-grid panel
- Click **Download** button (`#toolbar-button-download`) → opens modal
- Select **Excel** radio option
- Click **DOWNLOAD DATA** button
- Wait for `.xlsx` file in downloads directory

## Output Format

### DATA CSV
```
,SERIES_CODE_1,SERIES_CODE_2,...
,Description 1,Description 2,...
2023-07,305791756.592,73913854.547,...
2023-08,305791756.592,73913854.547,...
...
2024-06,305791756.592,73913854.547,...
```

### META XLS
One row per series with columns: CODE, CODE_MNEMONIC, DESCRIPTION, FREQUENCY, MULTIPLIER, AGGREGATION_TYPE, UNIT_TYPE, DATA_TYPE, DATA_UNIT, SEASONALLY_ADJUSTED, ANNUALIZED, PROVIDER_MEASURE_URL, PROVIDER, SOURCE, SOURCE_DESCRIPTION, COUNTRY, DATASET

## Configuration

Key settings in `config.py`:

| Setting          | Default    | Description                              |
|------------------|------------|------------------------------------------|
| `HEADLESS_MODE`  | `True`     | Set `False` to see the browser           |
| `TARGET_YEAR`    | `None`     | `None` = auto-detect latest year         |
| `AMOUNT_DIVISOR` | `1000`     | Divides raw amounts for output           |
| `WAIT_TIMEOUT`   | `60`       | Selenium wait timeout in seconds         |

## Running

```bash
python main.py
```

## Runtime Environment

- Developed on **Windows**, runs in **Docker (Linux Ubuntu)**
- Dependencies: selenium, selenium-stealth, openpyxl, xlwt (all pre-installed in Docker image)
- Entry point: `python main.py` → returns exit code 0 (success) or 1 (failure)
