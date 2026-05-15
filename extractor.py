# extractor.py
# Parse the downloaded Census ASPP Excel file (GS00PP02) and extract
# the data mapped to SIMBA series definitions.

import logging
import openpyxl

import config

logger = logging.getLogger(__name__)


class CensusExcelParser:
    """
    Parses the downloaded Census GS00PP02 spreadsheet.

    The Excel file has two sheets: 'Information' and 'Data'.
    We read from the 'Data' sheet which has columns:
        Year, Geographic Area Name, Meaning of Survey Component,
        Aggregate Description, Meaning of Aggregate Description,
        Type of Government, Meaning of Type of Government,
        Amount, Coefficent of Variation for Amount (percent)

    The parser:
      - Dynamically finds the Data sheet (not hardcoded)
      - Finds the header row and maps column names to indices
      - Extracts the latest year's data for each (govt_type, agg_meaning) combo
      - Divides amounts by config.AMOUNT_DIVISOR (1000)
      - Returns a dict ready for file generation
    """

    def __init__(self):
        self.logger = logger

    def _find_data_sheet(self, wb):
        """Find the data sheet (not 'Information')."""
        for name in wb.sheetnames:
            if name.lower() not in ('information',):
                return name
        return wb.sheetnames[-1]

    def _find_header_row(self, ws):
        """
        Scan the first few rows to find the header row containing
        'Year' and 'Amount'. Returns (row_index, {col_name: col_index}).
        """
        for row_idx in range(1, min(ws.max_row + 1, 10)):
            headers = {}
            for col_idx in range(1, ws.max_column + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    headers[str(val).strip()] = col_idx

            if 'Year' in headers and 'Amount' in headers:
                self.logger.info(
                    f'Header row found at row {row_idx}: '
                    f'{len(headers)} columns'
                )
                return row_idx, headers

        raise RuntimeError('Could not find header row with Year and Amount')

    def _parse_amount(self, raw_value):
        """
        Parse an amount value from the Excel cell.
        Handles: string with commas ('305,791,756,592'), numbers, None.
        Returns float or None.
        """
        if raw_value is None:
            return None

        if isinstance(raw_value, (int, float)):
            return float(raw_value)

        # String: remove commas and parse
        cleaned = str(raw_value).strip().replace(',', '')
        if not cleaned or cleaned in (':', 'n/a', '-', ''):
            return None

        try:
            return float(cleaned)
        except ValueError:
            return None

    def parse_excel(self, file_path, target_year=None):
        """
        Parse the downloaded Census .xlsx file.

        Args:
            file_path: path to the downloaded .xlsx
            target_year: specific year to extract (None = latest)

        Returns:
            {
                'series_values': {col_index: amount_divided_by_1000, ...},
                'reporting_year': 2024,
                'fiscal_months': ['2023-07', ..., '2024-06'],
                'all_years': [2017, 2018, ...],
                'raw_records': [...],   # for debugging
            }
        """
        self.logger.info(f'Parsing Census Excel: {file_path}')

        wb = openpyxl.load_workbook(file_path, data_only=True)

        # Find the data sheet
        sheet_name = self._find_data_sheet(wb)
        self.logger.info(f'Using sheet: "{sheet_name}"')
        ws = wb[sheet_name]

        # Find header row
        header_row, col_map = self._find_header_row(ws)
        self.logger.info(f'Columns: {list(col_map.keys())}')

        # Read all data rows
        records = []
        all_years = set()

        for row_idx in range(header_row + 1, ws.max_row + 1):
            year_val = ws.cell(row_idx, col_map.get('Year', 1)).value
            if year_val is None:
                continue

            year_str = str(year_val).strip()
            if not year_str:
                continue

            try:
                year_int = int(year_str)
            except ValueError:
                continue

            all_years.add(year_int)

            geo_name = ws.cell(
                row_idx, col_map.get('Geographic Area Name', 2)
            ).value or ''
            agg_meaning = ws.cell(
                row_idx, col_map.get('Meaning of Aggregate Description', 5)
            ).value or ''
            govt_type = ws.cell(
                row_idx, col_map.get('Meaning of Type of Government', 7)
            ).value or ''
            amount_raw = ws.cell(
                row_idx, col_map.get('Amount', 8)
            ).value

            amount = self._parse_amount(amount_raw)

            records.append({
                'year': year_int,
                'geo_name': str(geo_name).strip(),
                'agg_meaning': str(agg_meaning).strip(),
                'govt_type': str(govt_type).strip(),
                'amount': amount,
            })

        wb.close()

        if not records:
            raise RuntimeError('No data rows found in the Excel file')

        sorted_years = sorted(all_years)
        self.logger.info(
            f'Read {len(records)} records, '
            f'years: {sorted_years[0]}–{sorted_years[-1]}'
        )

        # Determine reporting year
        if target_year is None:
            reporting_year = sorted_years[-1]
            self.logger.info(f'Auto-detected latest year: {reporting_year}')
        else:
            reporting_year = target_year
            if reporting_year not in all_years:
                self.logger.warning(
                    f'Target year {reporting_year} not in data. '
                    f'Available: {sorted_years}'
                )

        # Filter for the reporting year + United States
        year_records = [
            r for r in records
            if r['year'] == reporting_year
            and r['geo_name'] == 'United States'
        ]
        self.logger.info(
            f'Records for year {reporting_year}, United States: '
            f'{len(year_records)}'
        )

        # Map to series columns
        # Build case-insensitive lookup (Census may change casing between releases)
        filter_lookup = {
            (gt.lower(), am.lower()): idx
            for (gt, am), idx in config.FILTER_TO_COL_INDEX.items()
        }

        series_values = {}
        matched = 0
        unmatched = []

        for rec in year_records:
            key = (rec['govt_type'].lower(), rec['agg_meaning'].lower())
            col_idx = filter_lookup.get(key)

            if col_idx is not None and rec['amount'] is not None:
                # Divide by 1000 as per the runbook
                divided = rec['amount'] / config.AMOUNT_DIVISOR
                series_values[col_idx] = divided
                matched += 1
                self.logger.debug(
                    f'  [{col_idx}] {key} → {rec["amount"]:,.0f} '
                    f'/ {config.AMOUNT_DIVISOR} = {divided:,.3f}'
                )
            elif col_idx is None and rec['amount'] is not None:
                unmatched.append(key)

        self.logger.info(f'Matched series: {matched}/{len(config.SERIES_DEFINITIONS)}')
        if unmatched:
            unique_unmatched = set(unmatched)
            self.logger.debug(f'Unmatched filter combos: {unique_unmatched}')

        # Generate fiscal year months
        fiscal_months = config.get_fiscal_year_months(reporting_year)
        self.logger.info(
            f'Fiscal year months: {fiscal_months[0]} to {fiscal_months[-1]}'
        )

        # Warn about missing series
        missing = []
        for idx, (code, desc, govt, agg) in enumerate(config.SERIES_DEFINITIONS):
            if idx not in series_values:
                missing.append(f'{desc} ({govt} / {agg})')
        if missing:
            self.logger.warning(
                f'Missing {len(missing)} series values: {missing}'
            )

        return {
            'series_values': series_values,
            'reporting_year': reporting_year,
            'fiscal_months': fiscal_months,
            'all_years': sorted_years,
            'raw_records': year_records,
        }
