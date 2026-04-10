# orchestrator.py
# Wires the full USAF_CENSUS pipeline: download → extract → generate.

import sys
import logging

import config
from scraper import download
from extractor import CensusExcelParser
from file_generator import FileGenerator

logger = logging.getLogger(__name__)


def main():
    """Run the full pipeline. Returns 0 on success, 1 on failure."""
    logging.basicConfig(
        stream=sys.stdout,
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S',
    )

    # Silence noisy third-party loggers
    for noisy in ('selenium', 'selenium.webdriver', 'urllib3',
                   'urllib3.connectionpool', 'openpyxl'):
        logging.getLogger(noisy).setLevel(logging.WARNING)

    try:
        logger.info('=== USAF_CENSUS pipeline started ===')
        logger.info(f'Timestamp: {config.RUN_TIMESTAMP}')
        logger.info(f'Source:    {config.BASE_URL}')
        logger.info(f'Target year: {config.TARGET_YEAR or "auto-detect"}')

        # ── Step 1: Download ─────────────────────────────────────────────
        logger.info('Step 1: Downloading Census ASPP data...')
        file_path, detected_year = download()
        logger.info(f'Downloaded: {file_path}')
        logger.info(f'Detected year: {detected_year}')

        # ── Step 2: Extract ──────────────────────────────────────────────
        logger.info('Step 2: Extracting data from spreadsheet...')
        parser = CensusExcelParser()
        parsed_data = parser.parse_excel(file_path, target_year=detected_year)

        if not parsed_data or not parsed_data.get('series_values'):
            logger.error('No data extracted — aborting')
            return 1

        logger.info(
            f'Extracted: {len(parsed_data["series_values"])} series values '
            f'for FY{parsed_data["reporting_year"]} '
            f'({parsed_data["fiscal_months"][0]} to '
            f'{parsed_data["fiscal_months"][-1]})'
        )

        # ── Step 3: Generate output files ────────────────────────────────
        logger.info('Step 3: Generating output files...')
        generator = FileGenerator()
        output_files = generator.generate_files(
            parsed_data, config.OUTPUT_RUN_DIR
        )

        # ── Summary ──────────────────────────────────────────────────────
        logger.info('=== USAF_CENSUS pipeline completed successfully ===')
        logger.info(f'Output dir:  {config.OUTPUT_RUN_DIR}')
        logger.info(f'Latest dir:  {config.LATEST_OUTPUT_DIR}')
        logger.info(f'DATA: {output_files["data_file"]}')
        logger.info(f'META: {output_files["meta_file"]}')
        logger.info(f'ZIP:  {output_files["zip_file"]}')

        return 0

    except Exception as e:
        logger.exception(f'Pipeline failed: {e}')
        return 1
