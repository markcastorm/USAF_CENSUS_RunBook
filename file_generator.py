# file_generator.py
# Generate DATA (CSV), META (.xls), and ZIP output files for USAF_CENSUS.
# Also updates the master CSV with fresh data.

import os
import csv
import shutil
import zipfile
import logging
import xlwt

import config

logger = logging.getLogger(__name__)


class FileGenerator:
    """
    Generates SIMBA-standard output files:
      - DATA CSV: 2 header rows (codes + descriptions) + monthly data rows
      - META XLS: one row per series with metadata columns
      - ZIP: contains DATA + META
    All files saved to timestamped output folder and copied to 'latest'.
    """

    def __init__(self):
        self.logger = logger

    # ─────────────────────────────────────────────────────────────────────
    # DATA CSV file
    # ─────────────────────────────────────────────────────────────────────

    def _read_master_csv(self):
        """
        Read the master CSV to preserve existing data.
        Returns (header_row_1, header_row_2, data_rows).
        """
        if not os.path.exists(config.MASTER_CSV):
            self.logger.info('No master CSV found — creating from scratch')
            return None, None, []

        self.logger.info(f'Reading master CSV: {config.MASTER_CSV}')

        with open(config.MASTER_CSV, 'r', newline='', encoding='utf-8') as f:
            reader = csv.reader(f)
            rows = list(reader)

        if len(rows) < 2:
            return None, None, []

        header1 = rows[0]
        header2 = rows[1]
        data_rows = rows[2:]

        self.logger.info(
            f'Master CSV: {len(header1)} columns, {len(data_rows)} data rows'
        )
        return header1, header2, data_rows

    def create_data_file(self, parsed_data, output_path):
        """
        Create the DATA CSV file.

        Layout:
            Row 0: [empty] | series_code_1 | series_code_2 | ...
            Row 1: [empty] | description_1 | description_2 | ...
            Row 2: 2023-07 | value_1       | value_2       | ...
            ...

        Updates the master with new fiscal year data and writes output.
        """
        self.logger.info('Creating DATA file...')

        series_values = parsed_data['series_values']
        fiscal_months = parsed_data['fiscal_months']
        reporting_year = parsed_data['reporting_year']

        num_series = len(config.SERIES_DEFINITIONS)

        # Read existing master
        header1, header2, existing_rows = self._read_master_csv()

        # Build headers if master doesn't exist
        if header1 is None:
            header1 = [''] + config.SERIES_CODES
            header2 = [''] + config.SERIES_DESCRIPTIONS

        # Build a dict of existing data keyed by date
        existing_data = {}
        for row in existing_rows:
            if row and row[0]:
                date_key = row[0].strip()
                if date_key:
                    existing_data[date_key] = row

        # Update/add fiscal year months with new values
        for month in fiscal_months:
            row = [''] * (num_series + 1)
            row[0] = month

            for col_idx, value in series_values.items():
                row[col_idx + 1] = f'{value:.3f}' if value is not None else ''

            existing_data[month] = row

        # Sort all dates and build output
        all_dates = sorted(existing_data.keys())

        # Write CSV
        with open(output_path, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(header1)
            writer.writerow(header2)
            for date in all_dates:
                writer.writerow(existing_data[date])

        total_rows = len(all_dates)
        self.logger.info(
            f'DATA file saved: {output_path}  |  '
            f'{total_rows} date rows × {num_series} series  |  '
            f'FY{reporting_year}: {fiscal_months[0]} to {fiscal_months[-1]}'
        )
        return output_path

    # ─────────────────────────────────────────────────────────────────────
    # META file
    # ─────────────────────────────────────────────────────────────────────

    def create_meta_file(self, output_path):
        """
        Create the META Excel file.
        One row per series with standard metadata columns.
        """
        self.logger.info('Creating META file...')

        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet('META')

        # Header row
        for col_idx, col_name in enumerate(config.METADATA_COLUMNS):
            sheet.write(0, col_idx, col_name)

        # Data rows
        for series_idx, (code, desc, govt_type, agg_meaning) in enumerate(
            config.SERIES_DEFINITIONS
        ):
            row_idx = series_idx + 1

            # Derive CODE_MNEMONIC from the series code
            # e.g. USAPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS.FLOW.BIGPIPE.FY.1@USCENSUS
            # → USAPUBLICPENSIONFUNDS.TOTALCONTRIBUTIONS
            parts = code.split('.')
            code_mnemonic = '.'.join(parts[:2]) if len(parts) >= 2 else code

            row_data = {
                'CODE':                 code,
                'CODE_MNEMONIC':        code_mnemonic,
                'DESCRIPTION':          desc,
                'FREQUENCY':            config.METADATA_DEFAULTS['FREQUENCY'],
                'MULTIPLIER':           config.METADATA_DEFAULTS['MULTIPLIER'],
                'AGGREGATION_TYPE':     config.METADATA_DEFAULTS['AGGREGATION_TYPE'],
                'UNIT_TYPE':            config.METADATA_DEFAULTS['UNIT_TYPE'],
                'DATA_TYPE':            config.METADATA_DEFAULTS['DATA_TYPE'],
                'DATA_UNIT':            config.METADATA_DEFAULTS['DATA_UNIT'],
                'SEASONALLY_ADJUSTED':  config.METADATA_DEFAULTS['SEASONALLY_ADJUSTED'],
                'ANNUALIZED':           config.METADATA_DEFAULTS['ANNUALIZED'],
                'PROVIDER_MEASURE_URL': config.METADATA_DEFAULTS['PROVIDER_MEASURE_URL'],
                'PROVIDER':             config.METADATA_DEFAULTS['PROVIDER'],
                'SOURCE':               config.METADATA_DEFAULTS['SOURCE'],
                'SOURCE_DESCRIPTION':   config.METADATA_DEFAULTS['SOURCE_DESCRIPTION'],
                'COUNTRY':              config.METADATA_DEFAULTS['COUNTRY'],
                'DATASET':              config.METADATA_DEFAULTS['DATASET'],
            }

            for col_idx, col_name in enumerate(config.METADATA_COLUMNS):
                value = row_data.get(col_name, '')
                sheet.write(row_idx, col_idx, value)

        workbook.save(output_path)

        self.logger.info(
            f'META file saved: {output_path}  |  '
            f'{len(config.SERIES_DEFINITIONS)} series'
        )
        return output_path

    # ─────────────────────────────────────────────────────────────────────
    # ZIP file
    # ─────────────────────────────────────────────────────────────────────

    def create_zip_file(self, data_file, meta_file, zip_path):
        """Bundle DATA and META files into a single ZIP."""
        self.logger.info(f'Creating ZIP: {zip_path}')

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.write(data_file, os.path.basename(data_file))
            zf.write(meta_file, os.path.basename(meta_file))

        self.logger.info('ZIP created')
        return zip_path

    # ─────────────────────────────────────────────────────────────────────
    # Generate all outputs
    # ─────────────────────────────────────────────────────────────────────

    def generate_files(self, parsed_data, output_dir):
        """
        Generate DATA, META, and ZIP files in output_dir and
        copy them to the 'latest' folder.
        """
        os.makedirs(output_dir, exist_ok=True)

        timestamp = config.RUN_TIMESTAMP

        data_filename = config.DATA_FILE_PATTERN.format(timestamp=timestamp)
        meta_filename = config.META_FILE_PATTERN.format(timestamp=timestamp)
        zip_filename  = config.ZIP_FILE_PATTERN.format(timestamp=timestamp)

        data_path = os.path.join(output_dir, data_filename)
        meta_path = os.path.join(output_dir, meta_filename)
        zip_path  = os.path.join(output_dir, zip_filename)

        # Create files
        self.create_data_file(parsed_data, data_path)
        self.create_meta_file(meta_path)
        self.create_zip_file(data_path, meta_path, zip_path)

        # Copy to 'latest' folder
        latest_dir = config.LATEST_OUTPUT_DIR
        os.makedirs(latest_dir, exist_ok=True)

        # Clear previous latest files
        for f in os.listdir(latest_dir):
            fp = os.path.join(latest_dir, f)
            if os.path.isfile(fp):
                os.remove(fp)

        latest_data = os.path.join(latest_dir, 'USAF_CENSUS_DATA_latest.csv')
        latest_meta = os.path.join(latest_dir, 'USAF_CENSUS_META_latest.xls')
        latest_zip  = os.path.join(latest_dir, 'USAF_CENSUS_latest.zip')

        shutil.copy2(data_path, latest_data)
        shutil.copy2(meta_path, latest_meta)
        shutil.copy2(zip_path, latest_zip)

        self.logger.info(f'Files copied to latest: {latest_dir}')

        return {
            'data_file':   data_path,
            'meta_file':   meta_path,
            'zip_file':    zip_path,
            'latest_data': latest_data,
            'latest_meta': latest_meta,
            'latest_zip':  latest_zip,
        }
