# config.py
# USAF_CENSUS_RunBook — Annual Survey of Public Pensions (Census Bureau)
# All constants, paths, column mappings, and settings

import os
from datetime import datetime

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR  = os.path.join(BASE_DIR, 'downloads')
OUTPUT_DIR    = os.path.join(BASE_DIR, 'output')
MASTER_DIR    = os.path.join(BASE_DIR, 'Master_data')
MASTER_CSV    = os.path.join(MASTER_DIR, 'Master_USAF_CENSUS_DATA.csv')

# ── Timestamped folders ──────────────────────────────────────────────────────
RUN_TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')

DOWNLOAD_RUN_DIR = os.path.join(DOWNLOAD_DIR, RUN_TIMESTAMP)
OUTPUT_RUN_DIR   = os.path.join(OUTPUT_DIR, RUN_TIMESTAMP)
LATEST_OUTPUT_DIR = os.path.join(OUTPUT_DIR, 'latest')

# ── Source ────────────────────────────────────────────────────────────────────
BASE_URL = (
    'https://www.census.gov/programs-surveys/aspp/data/tables'
    '.All.List_19451930.html#list-tab-List_19451930'
)

PROVIDER_NAME   = 'US Census Bureau'
DATASET_NAME    = 'USAF_CENSUS'

# ── Browser ───────────────────────────────────────────────────────────────────
HEADLESS_MODE       = True
WAIT_TIMEOUT        = 60
PAGE_LOAD_DELAY     = 5
DOWNLOAD_WAIT_TIME  = 120

# ── Output filenames ─────────────────────────────────────────────────────────
DATA_FILE_PATTERN = 'USAF_CENSUS_DATA_{timestamp}.csv'
META_FILE_PATTERN = 'USAF_CENSUS_META_{timestamp}.xls'
ZIP_FILE_PATTERN  = 'USAF_CENSUS_{timestamp}.zip'

# ── Download settings ────────────────────────────────────────────────────────
MAX_DOWNLOAD_RETRIES = 3
RETRY_DELAY          = 3.0

# ── Amount divisor ───────────────────────────────────────────────────────────
# Raw census amounts are in dollars; we divide by 1000 for the output
AMOUNT_DIVISOR = 1000

# =============================================================================
# TARGET YEAR CONFIGURATION
# =============================================================================
# Set to None to auto-detect the latest year from the census website
# Set to a specific year (e.g. 2024) to target that year
TARGET_YEAR = None

# =============================================================================
# FISCAL YEAR LOGIC
# =============================================================================
# "The reporting year for which the data is displayed, lasts from
#  July 1, 20NN-1 to June 30, 20NN."
# e.g. reporting year 2024 → FY months: 2023-07 through 2024-06
FISCAL_YEAR_START_MONTH = 7   # July


def get_fiscal_year_months(reporting_year):
    """
    Given a reporting year (e.g. 2024), return the 12 fiscal year
    month strings: ['2023-07', '2023-08', ..., '2024-06']
    """
    months = []
    prev_year = reporting_year - 1
    for m in range(FISCAL_YEAR_START_MONTH, 13):
        months.append(f'{prev_year}-{m:02d}')
    for m in range(1, FISCAL_YEAR_START_MONTH):
        months.append(f'{reporting_year}-{m:02d}')
    return months


# =============================================================================
# CENSUS DATA COLUMN NAMES (from downloaded Excel)
# =============================================================================
COL_YEAR              = 'Year'
COL_GEO_NAME          = 'Geographic Area Name'
COL_SURVEY_COMPONENT  = 'Meaning of Survey Component'
COL_AGG_CODE          = 'Aggregate Description'
COL_AGG_MEANING       = 'Meaning of Aggregate Description'
COL_GOVT_TYPE_CODE    = 'Type of Government'
COL_GOVT_TYPE_MEANING = 'Meaning of Type of Government'
COL_AMOUNT            = 'Amount'
COL_CV                = 'Coefficent of Variation for Amount (percent)'

# Columns to ensure are checked in the Pivot panel
PIVOT_COLUMNS = [
    'Year',
    'Geographic Area Name',
    'Meaning of Survey Component',
    'Aggregate Description',
    'Meaning of Aggregate Description',
    'Type of Government',
    'Meaning of Type of Government',
    'Amount',
    'Coefficent of Variation for Amount (percent)',
]

# =============================================================================
# SERIES DEFINITIONS — absolute column order for output
# =============================================================================
# Each entry: (series_code, description, govt_type_filter, agg_desc_filter)
#
# govt_type_filter: matches COL_GOVT_TYPE_MEANING exactly
# agg_desc_filter:  matches COL_AGG_MEANING exactly
#
# Order matters — this is the exact column order in the output CSV.

SERIES_DEFINITIONS = [
    # ── State & Local (7 metrics) ────────────────────────────────────────
    (
        'USAPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Total Contributions',
        'State and Local',
        'Total Contributions',
    ),
    (
        'USAPUBLICPENSIONFUNDS.PARTICIPANTCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Employee contributions',
        'State and Local',
        'Employee contributions',
    ),
    (
        'USAPUBLICPENSIONFUNDS.EMPLOYERCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Government contributions',
        'State and Local',
        'Government contributions',
    ),
    (
        'USAPUBLICPENSIONFUNDS.INVESTMENTEARNINGS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Earnings on investments',
        'State and Local',
        'Earnings on Investments',
    ),
    (
        'USAPUBLICPENSIONFUNDS.BENEFITSPAID.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Total Benefits Paid',
        'State and Local',
        'Total Benefits Paid',
    ),
    (
        'USAPUBLICPENSIONFUNDS.ADMINISTRATIVEEXPENSES.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Administrative Costs',
        'State and Local',
        'Administrative Costs',
    ),
    (
        'USAPUBLICPENSIONFUNDS.OTHERWITHDRAWALS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State & Local, Withdrawals',
        'State and Local',
        'Withdrawals',
    ),

    # ── State (7 metrics) ────────────────────────────────────────────────
    (
        'USASTATEPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Total Contributions',
        'State',
        'Total Contributions',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.PARTICIPANTCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Employee contributions',
        'State',
        'Employee contributions',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.EMPLOYERCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Government contributions',
        'State',
        'Government contributions',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.INVESTMENTEARNINGS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Earnings on investments',
        'State',
        'Earnings on Investments',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.BENEFITSPAID.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Total Benefits Paid',
        'State',
        'Total Benefits Paid',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.ADMINISTRATIVEEXPENSES.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Administrative Costs',
        'State',
        'Administrative Costs',
    ),
    (
        'USASTATEPUBLICPENSIONFUNDS.OTHERWITHDRAWALS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, State, Withdrawals',
        'State',
        'Withdrawals',
    ),

    # ── Local (7 metrics) ────────────────────────────────────────────────
    (
        'USALOCALPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Total Contributions',
        'Local',
        'Total Contributions',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.PARTICIPANTCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Employee contributions',
        'Local',
        'Employee contributions',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.EMPLOYERCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Government contributions',
        'Local',
        'Government contributions',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.INVESTMENTEARNINGS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Earnings on investments',
        'Local',
        'Earnings on Investments',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.BENEFITSPAID.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Total Benefits Paid',
        'Local',
        'Total Benefits Paid',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.ADMINISTRATIVEEXPENSES.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Administrative Costs',
        'Local',
        'Administrative Costs',
    ),
    (
        'USALOCALPUBLICPENSIONFUNDS.OTHERWITHDRAWALS.FLOW.BIGPIPE.FY.1@USCENSUS',
        'Census Annual Survey of Public Pensions, Local, Withdrawals',
        'Local',
        'Withdrawals',
    ),
]

# Derived lists
SERIES_CODES = [s[0] for s in SERIES_DEFINITIONS]
SERIES_DESCRIPTIONS = [s[1] for s in SERIES_DEFINITIONS]

# Lookup: (govt_type, agg_meaning) → column index
FILTER_TO_COL_INDEX = {}
for idx, (_, _, govt_type, agg_meaning) in enumerate(SERIES_DEFINITIONS):
    FILTER_TO_COL_INDEX[(govt_type, agg_meaning)] = idx

# =============================================================================
# METADATA CONFIGURATION
# =============================================================================

METADATA_COLUMNS = [
    'CODE',
    'CODE_MNEMONIC',
    'DESCRIPTION',
    'FREQUENCY',
    'MULTIPLIER',
    'AGGREGATION_TYPE',
    'UNIT_TYPE',
    'DATA_TYPE',
    'DATA_UNIT',
    'SEASONALLY_ADJUSTED',
    'ANNUALIZED',
    'PROVIDER_MEASURE_URL',
    'PROVIDER',
    'SOURCE',
    'SOURCE_DESCRIPTION',
    'COUNTRY',
    'DATASET',
]

METADATA_DEFAULTS = {
    'FREQUENCY':            'FY',
    'MULTIPLIER':           3.0,
    'AGGREGATION_TYPE':     'FLOW',
    'UNIT_TYPE':            'LEVEL',
    'DATA_TYPE':            'BIGPIPE',
    'DATA_UNIT':            'USD_THOUSANDS',
    'SEASONALLY_ADJUSTED':  'NSA',
    'ANNUALIZED':           False,
    'PROVIDER_MEASURE_URL': BASE_URL,
    'PROVIDER':             'AfricaAI',
    'SOURCE':               'USCENSUS',
    'SOURCE_DESCRIPTION':   PROVIDER_NAME,
    'COUNTRY':              'USA',
    'DATASET':              DATASET_NAME,
}
