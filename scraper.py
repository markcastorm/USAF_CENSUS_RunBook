# scraper.py
# Downloads the Census Bureau Annual Survey of Public Pensions (ASPP)
# GS00PP02 dataset as an Excel file using Selenium with stealth.
#
# Flow:
#   1. Navigate to census.gov ASPP tables page
#   2. Dynamically find the latest (or configured) year tab and click it
#   3. Click the table link for that year
#   4. On data.census.gov dashboard, click Pivot to open column panel
#   5. Ensure required column checkboxes are checked
#   6. Click Download → select Excel → DOWNLOAD DATA
#   7. Wait for the .xlsx file to appear in the download directory

import os
import sys
import time
import glob
import logging
import random
import subprocess

import config

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# Chrome version detection (Windows dev + Linux Docker)
# ─────────────────────────────────────────────────────────────────────────────

def get_chrome_version():
    """Detect Chrome major version — works on Windows (dev) and Linux (Docker)."""
    if sys.platform == 'win32':
        try:
            import winreg
            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r'Software\Google\Chrome\BLBeacon',
            )
            return winreg.QueryValueEx(key, 'version')[0].split('.')[0]
        except Exception:
            pass
    for cmd in ['google-chrome', 'google-chrome-stable',
                'chromium', 'chromium-browser']:
        try:
            out = subprocess.check_output(
                [cmd, '--version'], stderr=subprocess.DEVNULL
            ).decode()
            return out.strip().split()[-1].split('.')[0]
        except Exception:
            continue
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Helper: wait utilities
# ─────────────────────────────────────────────────────────────────────────────

def _human_delay(lo=0.4, hi=1.2):
    """Small random pause to mimic human speed."""
    time.sleep(random.uniform(lo, hi))


def _wait_and_click(driver, by, value, timeout=None, description='element'):
    """Wait for an element to be clickable, scroll into view, then click."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.element_to_be_clickable((by, value)))
    driver.execute_script('arguments[0].scrollIntoView({block:"center"});', el)
    _human_delay()
    el.click()
    logger.debug(f'Clicked: {description}')
    return el


def _wait_for(driver, by, value, timeout=None, description='element'):
    """Wait for element presence and return it."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    el = wait.until(EC.presence_of_element_located((by, value)))
    logger.debug(f'Found: {description}')
    return el


def _wait_for_all(driver, by, value, timeout=None, description='elements'):
    """Wait for multiple elements and return them."""
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    timeout = timeout or config.WAIT_TIMEOUT
    wait = WebDriverWait(driver, timeout)
    els = wait.until(EC.presence_of_all_elements_located((by, value)))
    logger.debug(f'Found {len(els)}: {description}')
    return els


# ─────────────────────────────────────────────────────────────────────────────
# Browser setup
# ─────────────────────────────────────────────────────────────────────────────

def _build_driver(download_dir):
    """Create a Selenium stealth Chrome driver."""
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    try:
        from selenium_stealth import stealth
    except ImportError:
        stealth = None

    abs_dl = os.path.abspath(download_dir)
    os.makedirs(abs_dl, exist_ok=True)

    opts = Options()
    if config.HEADLESS_MODE:
        opts.add_argument('--headless=new')
        opts.add_argument('--disable-gpu')

    opts.add_argument('--no-sandbox')
    opts.add_argument('--disable-dev-shm-usage')
    opts.add_argument('--window-size=1920,1080')
    opts.add_argument('--disable-blink-features=AutomationControlled')
    opts.add_argument(
        'user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/131.0.0.0 Safari/537.36'
    )

    prefs = {
        'download.default_directory': abs_dl,
        'download.prompt_for_download': False,
        'download.directory_upgrade': True,
        'safebrowsing.enabled': False,
    }
    opts.add_experimental_option('prefs', prefs)
    opts.add_experimental_option('excludeSwitches', ['enable-automation'])
    opts.add_experimental_option('useAutomationExtension', False)

    driver = webdriver.Chrome(options=opts)
    driver.set_page_load_timeout(config.WAIT_TIMEOUT * 2)

    if stealth is not None:
        stealth(
            driver,
            languages=['en-US', 'en'],
            vendor='Google Inc.',
            platform='Win32',
            webgl_vendor='Intel Inc.',
            renderer='Intel Iris OpenGL Engine',
            fix_hairline=True,
        )
        logger.info('Selenium stealth applied')

    # Suppress navigator.webdriver flag
    driver.execute_cdp_cmd(
        'Page.addScriptToEvaluateOnNewDocument',
        {'source': 'Object.defineProperty(navigator,"webdriver",'
                    '{get:()=>undefined})'},
    )

    logger.info(f'Chrome driver ready — download dir: {abs_dl}')
    return driver


# ─────────────────────────────────────────────────────────────────────────────
# Step 1: Navigate to ASPP tables and find the latest year
# ─────────────────────────────────────────────────────────────────────────────

def _find_and_click_year_tab(driver, target_year=None):
    """
    On the ASPP tables page, find year tabs dynamically.
    If target_year is None, detect the latest year tab.
    Click the appropriate year tab.
    Returns the detected/target year as int.
    """
    from selenium.webdriver.common.by import By

    logger.info('Finding year tabs...')
    _human_delay(2.0, 3.0)

    # Year tabs are in the tab bar — both visible tabs and the "More" dropdown
    # Look for tab elements containing year text (4-digit numbers)
    tab_elements = driver.find_elements(
        By.CSS_SELECTOR, '.uscb-result__tabs-tab'
    )

    available_years = {}
    for tab in tab_elements:
        try:
            text = tab.text.strip()
            if text.isdigit() and len(text) == 4:
                year = int(text)
                available_years[year] = tab
        except Exception:
            continue

    # Also check the "More" dropdown for additional years
    more_items = driver.find_elements(
        By.CSS_SELECTOR,
        '.uscb-result__tabs-dropdown .uscb-tabs__tabs-text'
    )
    for item in more_items:
        try:
            spans = item.find_elements(By.TAG_NAME, 'span')
            for span in spans:
                text = span.text.strip()
                if text.isdigit() and len(text) == 4:
                    year = int(text)
                    if year not in available_years:
                        available_years[year] = item
        except Exception:
            continue

    if not available_years:
        raise RuntimeError('No year tabs found on the page')

    sorted_years = sorted(available_years.keys(), reverse=True)
    logger.info(f'Available years: {sorted_years}')

    if target_year is None:
        target_year = sorted_years[0]
        logger.info(f'Auto-detected latest year: {target_year}')
    elif target_year not in available_years:
        raise RuntimeError(
            f'Target year {target_year} not found. '
            f'Available: {sorted_years}'
        )

    # Check if the target year tab is already selected
    tab_el = available_years[target_year]
    classes = tab_el.get_attribute('class') or ''
    if 'uscb-result__tabs-tab-selected' in classes:
        logger.info(f'Year {target_year} tab already selected')
        return target_year

    # If the year is in the "More" dropdown, open it first
    if target_year not in [y for y in sorted_years[:5]]:
        try:
            more_btn = driver.find_element(
                By.CSS_SELECTOR, '.uscb-result__tabs-tab-more'
            )
            driver.execute_script(
                'arguments[0].scrollIntoView({block:"center"});', more_btn
            )
            _human_delay()
            more_btn.click()
            _human_delay(0.5, 1.0)
            logger.info('Opened "More" dropdown')
        except Exception as e:
            logger.warning(f'Could not open More dropdown: {e}')

    # Click the year tab
    driver.execute_script(
        'arguments[0].scrollIntoView({block:"center"});', tab_el
    )
    _human_delay()
    tab_el.click()
    _human_delay(1.5, 2.5)
    logger.info(f'Clicked year tab: {target_year}')

    return target_year


def _click_table_link(driver, target_year):
    """
    After selecting a year tab, find and click the table link
    for that year's "Annual Survey of Public Pensions: State & Local Tables".
    """
    from selenium.webdriver.common.by import By

    logger.info(f'Looking for table link for year {target_year}...')
    _human_delay(1.0, 2.0)

    # Find links within the list items
    links = driver.find_elements(
        By.CSS_SELECTOR, '.uscb-list-text__item-container.cmp-list__item-link'
    )

    for link in links:
        try:
            title = link.get_attribute('title') or ''
            href = link.get_attribute('href') or ''
            # Match the year in the title
            if str(target_year) in title and 'State' in title and 'Local' in title:
                logger.info(f'Found table link: {title}')
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', link
                )
                _human_delay()
                link.click()
                _human_delay(3.0, 5.0)
                logger.info('Navigated to table page')
                return
        except Exception:
            continue

    # Fallback: find any link with the year in the href
    for link in links:
        try:
            href = link.get_attribute('href') or ''
            if str(target_year) in href and 'aspp' in href.lower():
                logger.info(f'Found table link (fallback): {href}')
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', link
                )
                _human_delay()
                link.click()
                _human_delay(3.0, 5.0)
                return
        except Exception:
            continue

    raise RuntimeError(f'Could not find table link for year {target_year}')


# ─────────────────────────────────────────────────────────────────────────────
# Step 2: On the table detail page, find and click the GS00PP02 link
# ─────────────────────────────────────────────────────────────────────────────

def _click_dataset_link(driver):
    """
    On the table detail page, find and click the GS00PP02 dataset link
    which leads to data.census.gov.
    """
    from selenium.webdriver.common.by import By

    logger.info('Looking for GS00PP02 dataset link...')
    _human_delay(2.0, 3.0)

    # The link is in an attachment list section
    links = driver.find_elements(
        By.CSS_SELECTOR, '.uscb-list-attachment__title'
    )

    for link in links:
        try:
            text = link.text.strip()
            href = link.get_attribute('href') or ''
            if 'GS00PP02' in text or 'GS00PP02' in href:
                logger.info(f'Found dataset link: {text}')
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', link
                )
                _human_delay()
                link.click()
                _human_delay(5.0, 8.0)
                logger.info('Navigated to data.census.gov dashboard')

                # Switch to new tab if opened
                if len(driver.window_handles) > 1:
                    driver.switch_to.window(driver.window_handles[-1])
                    logger.info('Switched to new tab')
                    _human_delay(3.0, 5.0)

                return
        except Exception:
            continue

    # Fallback: look for any link containing data.census.gov and GS00PP02
    all_links = driver.find_elements(By.TAG_NAME, 'a')
    for link in all_links:
        try:
            href = link.get_attribute('href') or ''
            if 'data.census.gov' in href and 'GS00PP02' in href:
                logger.info(f'Found dataset link (fallback): {href}')
                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', link
                )
                _human_delay()
                link.click()
                _human_delay(5.0, 8.0)

                if len(driver.window_handles) > 1:
                    driver.switch_to.window(driver.window_handles[-1])
                    _human_delay(3.0, 5.0)

                return
        except Exception:
            continue

    raise RuntimeError('Could not find GS00PP02 dataset link')


# ─────────────────────────────────────────────────────────────────────────────
# Step 3: On data.census.gov, interact with the Pivot panel
# ─────────────────────────────────────────────────────────────────────────────

def _wait_for_dashboard(driver):
    """Wait for the data.census.gov dashboard to fully load."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    logger.info('Waiting for data.census.gov dashboard...')

    wait = WebDriverWait(driver, config.WAIT_TIMEOUT)

    # Wait for the toolbar to appear
    wait.until(EC.presence_of_element_located(
        (By.ID, 'toolbar-button-pivot')
    ))
    _human_delay(2.0, 3.0)
    logger.info('Dashboard loaded')


def _click_pivot_button(driver):
    """Click the Pivot toolbar button to open the column panel."""
    from selenium.webdriver.common.by import By

    logger.info('Clicking Pivot button...')

    pivot_btn = driver.find_element(By.ID, 'toolbar-button-pivot')
    driver.execute_script(
        'arguments[0].scrollIntoView({block:"center"});', pivot_btn
    )
    _human_delay()
    pivot_btn.click()
    _human_delay(1.5, 2.5)
    logger.info('Pivot panel opened')


def _ensure_columns_checked(driver):
    """
    In the Pivot side panel, ensure all required column checkboxes
    are checked. Uses the ag-grid virtual list column items.
    """
    from selenium.webdriver.common.by import By

    logger.info('Ensuring required columns are checked...')
    _human_delay(1.0, 2.0)

    # Find all column items in the pivot panel
    column_items = driver.find_elements(
        By.CSS_SELECTOR, '.ag-column-select-virtual-list-item'
    )

    for item in column_items:
        try:
            label_el = item.find_element(
                By.CSS_SELECTOR, '.ag-column-select-column-label'
            )
            label = label_el.text.strip()

            if label not in config.PIVOT_COLUMNS:
                continue

            # Check if the checkbox is checked
            checkbox = item.find_element(
                By.CSS_SELECTOR, '.ag-checkbox-input'
            )
            wrapper = item.find_element(
                By.CSS_SELECTOR, '.ag-checkbox-input-wrapper'
            )
            is_checked = 'ag-checked' in (wrapper.get_attribute('class') or '')

            if not is_checked:
                logger.info(f'  Checking column: {label}')
                checkbox.click()
                _human_delay(0.3, 0.6)
            else:
                logger.debug(f'  Already checked: {label}')

        except Exception as e:
            logger.warning(f'Error processing column item: {e}')
            continue

    logger.info('All required columns verified')


# ─────────────────────────────────────────────────────────────────────────────
# Step 4: Download the data as Excel
# ─────────────────────────────────────────────────────────────────────────────

def _click_download_button(driver):
    """Click the Download toolbar button."""
    from selenium.webdriver.common.by import By

    logger.info('Clicking Download button...')

    download_btn = driver.find_element(By.ID, 'toolbar-button-download')
    driver.execute_script(
        'arguments[0].scrollIntoView({block:"center"});', download_btn
    )
    _human_delay()
    download_btn.click()
    _human_delay(1.5, 2.5)
    logger.info('Download modal opened')


def _select_excel_and_download(driver):
    """
    In the download modal, select the Excel radio button
    and click DOWNLOAD DATA.
    """
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    logger.info('Selecting Excel format...')

    wait = WebDriverWait(driver, config.WAIT_TIMEOUT)

    # Wait for the download dialog to appear
    wait.until(EC.presence_of_element_located(
        (By.CSS_SELECTOR, '.aqua-dialog')
    ))
    _human_delay(1.0, 1.5)

    # Find the Excel radio option — it contains text "Excel"
    radio_options = driver.find_elements(
        By.CSS_SELECTOR, '.aqua-radio'
    )

    for radio in radio_options:
        try:
            # Check if this is the Excel option by looking at sibling text
            parent = radio.find_element(By.XPATH, '..')
            parent_text = parent.text.strip()
            if 'Excel' in parent_text:
                radio.click()
                _human_delay(0.5, 1.0)
                logger.info('Excel format selected')
                break
        except Exception:
            continue

    _human_delay(0.5, 1.0)

    # Click DOWNLOAD DATA button
    download_buttons = driver.find_elements(
        By.CSS_SELECTOR, '.download-button'
    )

    for btn in download_buttons:
        try:
            text = btn.text.strip()
            if 'DOWNLOAD' in text.upper():
                # Wait until button is not disabled
                classes = btn.get_attribute('class') or ''
                if 'disabled' in classes:
                    logger.info('Download button still disabled, waiting...')
                    _human_delay(1.0, 2.0)
                    classes = btn.get_attribute('class') or ''

                driver.execute_script(
                    'arguments[0].scrollIntoView({block:"center"});', btn
                )
                _human_delay()
                btn.click()
                logger.info('DOWNLOAD DATA clicked')
                return
        except Exception:
            continue

    # Fallback: find button by aria-label
    btn = driver.find_element(
        By.CSS_SELECTOR, 'button[aria-label="Download Data"]'
    )
    _human_delay()
    btn.click()
    logger.info('DOWNLOAD DATA clicked (via aria-label)')


def _wait_for_downloaded_file(download_dir, timeout=None):
    """
    Poll the download directory until an .xlsx file appears
    (and no .crdownload / .tmp partial files remain).
    Returns the path to the downloaded file.
    """
    timeout = timeout or config.DOWNLOAD_WAIT_TIME
    abs_dir = os.path.abspath(download_dir)
    logger.info(f'Waiting for download in: {abs_dir} (timeout={timeout}s)')

    start = time.time()
    while time.time() - start < timeout:
        partials = (
            glob.glob(os.path.join(abs_dir, '*.crdownload'))
            + glob.glob(os.path.join(abs_dir, '*.tmp'))
        )
        xlsx_files = glob.glob(os.path.join(abs_dir, '*.xlsx'))

        if xlsx_files and not partials:
            xlsx_files.sort(key=os.path.getmtime, reverse=True)
            result = xlsx_files[0]
            file_size = os.path.getsize(result)
            logger.info(
                f'Download complete: {os.path.basename(result)} '
                f'({file_size:,} bytes)'
            )
            return result

        time.sleep(2)

    raise RuntimeError(
        f'Download timed out after {timeout}s — '
        f'no .xlsx file found in {abs_dir}'
    )


# ─────────────────────────────────────────────────────────────────────────────
# Public API
# ─────────────────────────────────────────────────────────────────────────────

def download():
    """
    Full Census ASPP scraping workflow.
    Returns (file_path, detected_year).
    """
    download_dir = config.DOWNLOAD_RUN_DIR
    os.makedirs(download_dir, exist_ok=True)

    target_year = config.TARGET_YEAR

    driver = None
    try:
        driver = _build_driver(download_dir)

        # ── Page 1: ASPP tables listing ──────────────────────────────────
        logger.info(f'Navigating to: {config.BASE_URL}')
        driver.get(config.BASE_URL)
        time.sleep(config.PAGE_LOAD_DELAY)
        logger.info('ASPP tables page loaded')

        # Find and click year tab
        detected_year = _find_and_click_year_tab(driver, target_year)

        # Click the table link for that year
        _click_table_link(driver, detected_year)

        # ── Page 2: Table detail page ────────────────────────────────────
        # Click the GS00PP02 dataset link
        _click_dataset_link(driver)

        # ── Page 3: data.census.gov dashboard ────────────────────────────
        _wait_for_dashboard(driver)

        # Open Pivot panel and ensure columns are checked
        _click_pivot_button(driver)
        _ensure_columns_checked(driver)

        # Download the data
        _click_download_button(driver)
        _select_excel_and_download(driver)

        # Wait for file
        file_path = _wait_for_downloaded_file(download_dir)

        return file_path, detected_year

    finally:
        if driver:
            driver.quit()
            logger.info('Browser closed')
