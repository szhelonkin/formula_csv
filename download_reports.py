#!/usr/bin/env python3
"""
Script to download RSBU financial reports from e-disclosure.ru
"""

import os
import time
import pandas as pd
from datetime import datetime
from pathlib import Path
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options

# Configuration
DEBUG_MODE = False  # Set to False to process all companies
DEBUG_LIMIT = 5    # Number of companies to process in debug mode
BASE_URL = "https://www.e-disclosure.ru/poisk-po-kompaniyam"
DOWNLOAD_DIR = "./raw"
LOG_FILE = "./data/download_log.csv"
STOCKS_FILE = "./data/stocks.csv"
TARGET_YEAR = "2025"

# Ensure download directory exists
os.makedirs(DOWNLOAD_DIR, exist_ok=True)


def setup_driver():
    """Setup Chrome driver with download preferences"""
    chrome_options = Options()

    # Set download directory
    prefs = {
        "download.default_directory": os.path.abspath(DOWNLOAD_DIR),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True
    }
    chrome_options.add_experimental_option("prefs", prefs)

    # Headless mode (runs without visible browser window)
    # NOTE: Disabled because e-disclosure.ru doesn't load properly in headless mode
    # chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--window-size=1920,1080")

    # Setup driver
    driver_path = ChromeDriverManager().install()
    # Fix webdriver-manager bug - it may return path to wrong file
    if driver_path.endswith('THIRD_PARTY_NOTICES.chromedriver'):
        driver_path = driver_path.replace('THIRD_PARTY_NOTICES.chromedriver', 'chromedriver')
    service = Service(driver_path)
    driver = webdriver.Chrome(service=service, options=chrome_options)
    driver.set_page_load_timeout(30)

    return driver


def read_stocks_data():
    """Read stocks.csv and extract SECID and INN columns"""
    # Read CSV, skip first 2 rows (header info), use row 3 as header
    # Use UTF-8 encoding for Russian text
    df = pd.read_csv(STOCKS_FILE, sep=';', skiprows=2, encoding='utf-8')

    # Select only needed columns
    stocks = df[['SECID', 'INN']].copy()

    # Remove rows with missing INN
    stocks = stocks.dropna(subset=['INN'])

    # Convert INN to string and remove decimals
    stocks['INN'] = stocks['INN'].astype(str).str.replace('.0', '', regex=False)

    if DEBUG_MODE:
        print(f"DEBUG MODE: Processing only first {DEBUG_LIMIT} companies")
        stocks = stocks.head(DEBUG_LIMIT)

    print(f"Loaded {len(stocks)} companies from {STOCKS_FILE}")
    return stocks


def init_log():
    """Initialize or load existing log file"""
    if os.path.exists(LOG_FILE):
        return pd.read_csv(LOG_FILE)
    else:
        return pd.DataFrame(columns=['SECID', 'INN', 'STATUS', 'FILE_PATH', 'TIMESTAMP', 'ERROR_MESSAGE'])


def save_log(log_df):
    """Save log to CSV"""
    log_df.to_csv(LOG_FILE, index=False)


def add_log_entry(log_df, secid, inn, status, file_path='', error_msg=''):
    """Add or update entry in log dataframe"""
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Check if entry already exists
    if secid in log_df['SECID'].values:
        # Update existing entry
        log_df.loc[log_df['SECID'] == secid, 'STATUS'] = status
        log_df.loc[log_df['SECID'] == secid, 'FILE_PATH'] = file_path
        log_df.loc[log_df['SECID'] == secid, 'TIMESTAMP'] = timestamp
        log_df.loc[log_df['SECID'] == secid, 'ERROR_MESSAGE'] = error_msg
        return log_df
    else:
        # Add new entry
        new_entry = pd.DataFrame([{
            'SECID': secid,
            'INN': inn,
            'STATUS': status,
            'FILE_PATH': file_path,
            'TIMESTAMP': timestamp,
            'ERROR_MESSAGE': error_msg
        }])
        return pd.concat([log_df, new_entry], ignore_index=True)


def close_extra_windows(driver, main_window):
    """Close all windows except main window and switch back to main"""
    try:
        for handle in driver.window_handles:
            if handle != main_window:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(main_window)
    except Exception:
        pass  # Ignore errors during cleanup


def download_report(driver, secid, inn):
    """
    Download financial report for a company
    Returns: (status, file_path, error_message)
    """
    main_window = None
    company_window = None

    try:
        print(f"\n{'='*60}")
        print(f"Processing: {secid} (INN: {inn})")
        print(f"{'='*60}")

        # Open search page
        driver.get(BASE_URL)
        wait = WebDriverWait(driver, 10)

        # Wait for page to load
        time.sleep(2)

        # Find search input field and enter INN
        print("Searching for search input field...")
        search_input = wait.until(EC.presence_of_element_located((By.ID, "textfield")))
        search_input.clear()
        search_input.send_keys(inn)

        # Click search button
        print(f"Searching for company with INN: {inn}")
        search_button = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(text(), 'Искать')]")))
        search_button.click()

        # Wait for results table
        time.sleep(3)

        # Check if company was found
        print("Looking for company in results...")
        try:
            company_link = wait.until(EC.element_to_be_clickable(
                (By.XPATH, "//table//a[@href[contains(., '/portal/company.aspx')]]")
            ))
        except TimeoutException:
            # Company not found by INN
            error_msg = f"Company not found by INN: {inn}"
            print(f"NOT FOUND: {error_msg}")
            return ('company_not_found', '', error_msg)

        # Store current window handle
        main_window = driver.current_window_handle

        company_link.click()
        time.sleep(2)

        # Switch to new tab (company link opens in new tab)
        print("Switching to company page...")
        company_window = None
        for handle in driver.window_handles:
            if handle != main_window:
                company_window = handle
                driver.switch_to.window(handle)
                break

        time.sleep(2)

        # Navigate directly to financial reports by URL
        print("Navigating to financial reports...")
        # Extract company ID from URL
        current_url = driver.current_url
        if 'id=' not in current_url:
            raise Exception(f"Cannot find company ID in URL: {current_url}")

        company_id = current_url.split('id=')[1].split('&')[0] if '&' in current_url.split('id=')[1] else current_url.split('id=')[1]
        financial_url = f"https://www.e-disclosure.ru/portal/files.aspx?id={company_id}&type=3"
        driver.get(financial_url)
        time.sleep(3)

        # Find report for TARGET_YEAR (exact match for annual report)
        print(f"Searching for annual {TARGET_YEAR} report...")
        # Look for row with exact "2025" in "Отчетный период" column (not "2025, 9 месяцев" etc)
        report_row = driver.find_element(By.XPATH, f"//tr[td[normalize-space(text())='{TARGET_YEAR}']]")
        report_link = report_row.find_element(By.XPATH, ".//a[@class='file-link' or contains(@href, 'FileLoad')]")

        # Get download link
        download_url = report_link.get_attribute('href')

        # Click to download
        print(f"Downloading report for {TARGET_YEAR}...")
        report_link.click()

        # Wait for download to complete
        print("Waiting for download...")
        time.sleep(10)

        # Find downloaded file and rename it
        print("Looking for downloaded file...")
        files = [f for f in os.listdir(DOWNLOAD_DIR) if os.path.isfile(os.path.join(DOWNLOAD_DIR, f))]
        if files:
            # Get most recent file
            files.sort(key=lambda x: os.path.getmtime(os.path.join(DOWNLOAD_DIR, x)), reverse=True)
            downloaded_file = files[0]
            old_path = os.path.join(DOWNLOAD_DIR, downloaded_file)

            # Determine extension
            ext = '.zip' if downloaded_file.endswith('.zip') else '.pdf' if downloaded_file.endswith('.pdf') else ''

            # Rename to SECID
            new_path = os.path.join(DOWNLOAD_DIR, f"{secid}{ext}")

            # Remove old file if exists
            if os.path.exists(new_path):
                os.remove(new_path)

            os.rename(old_path, new_path)
            print(f"SUCCESS: Downloaded and renamed to {secid}{ext}")

            # Close extra tabs
            if company_window:
                driver.close()
                driver.switch_to.window(main_window)

            return ('success', new_path, '')
        else:
            error_msg = "Downloaded file not found"
            print(f"ERROR: {error_msg}")
            return ('error', '', error_msg)

    except TimeoutException as e:
        error_msg = f"Timeout: {str(e)}"
        print(f"ERROR: {error_msg}")
        if main_window:
            close_extra_windows(driver, main_window)
        return ('error', '', error_msg)

    except NoSuchElementException as e:
        error_msg = f"Report for {TARGET_YEAR} not found"
        print(f"NOT FOUND: {error_msg}")
        if main_window:
            close_extra_windows(driver, main_window)
        return ('not_found', '', error_msg)

    except Exception as e:
        error_msg = f"Unexpected error: {str(e)}"
        print(f"ERROR: {error_msg}")
        if main_window:
            close_extra_windows(driver, main_window)
        return ('error', '', error_msg)


def main():
    """Main execution function"""
    print(f"\n{'#'*60}")
    print(f"# RSBU Reports Downloader")
    print(f"# Target Year: {TARGET_YEAR}")
    print(f"# Download Directory: {DOWNLOAD_DIR}")
    print(f"{'#'*60}\n")

    # Load stocks data
    stocks_df = read_stocks_data()

    # Initialize log
    log_df = init_log()

    # Setup browser
    print("Setting up Chrome driver...")
    driver = setup_driver()

    try:
        # Process each company
        for idx, row in stocks_df.iterrows():
            secid = row['SECID']
            inn = row['INN']

            # Check if already successfully downloaded
            # Only skip if status is 'success' - retry other cases (not_found, error, etc)
            if secid in log_df['SECID'].values:
                existing_status = log_df[log_df['SECID'] == secid]['STATUS'].iloc[0]
                if existing_status == 'success':
                    print(f"SKIP: {secid} already successfully downloaded")
                    continue
                else:
                    print(f"RETRY: {secid} (previous status: {existing_status})")

            # Download report
            status, file_path, error_msg = download_report(driver, secid, inn)

            # Add to log
            log_df = add_log_entry(log_df, secid, inn, status, file_path, error_msg)

            # Save log after each company
            save_log(log_df)

            # Small delay between companies
            time.sleep(2)

    finally:
        # Cleanup
        print("\nClosing browser...")
        driver.quit()

        # Print summary
        print(f"\n{'='*60}")
        print("SUMMARY")
        print(f"{'='*60}")
        print(f"Total processed: {len(log_df)}")
        print(f"Success: {len(log_df[log_df['STATUS'] == 'success'])}")
        print(f"Not found: {len(log_df[log_df['STATUS'] == 'not_found'])}")
        print(f"Errors: {len(log_df[log_df['STATUS'] == 'error'])}")
        print(f"\nLog saved to: {LOG_FILE}")
        print(f"{'='*60}\n")


if __name__ == "__main__":
    main()
