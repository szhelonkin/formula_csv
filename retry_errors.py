#!/usr/bin/env python3
"""
Retry downloading for companies with errors
"""

import pandas as pd
import os
import sys

# Add current directory to path to import from download_reports
sys.path.insert(0, os.path.dirname(__file__))

from download_reports import (
    setup_driver, download_report, init_log, save_log, add_log_entry,
    LOG_FILE, STOCKS_FILE
)

def retry_errors():
    """Retry downloading for companies that had errors"""

    print("\n" + "="*60)
    print("RETRY SCRIPT FOR ERROR COMPANIES")
    print("="*60 + "\n")

    # Read log to find errors
    if not os.path.exists(LOG_FILE):
        print("No log file found. Please run download_reports.py first.")
        return

    log_df = pd.read_csv(LOG_FILE)
    error_companies = log_df[log_df['STATUS'] == 'error']

    if len(error_companies) == 0:
        print("✅ No companies with errors to retry!")
        return

    print(f"Found {len(error_companies)} companies with errors to retry:")
    for idx, row in error_companies.iterrows():
        print(f"  - {row['SECID']} (INN: {row['INN']})")

    print("\nStarting retry process...\n")

    # Setup browser
    driver = setup_driver()

    try:
        retry_count = 0
        success_count = 0

        for idx, row in error_companies.iterrows():
            secid = row['SECID']
            inn = row['INN']

            # Try to download
            status, file_path, error_msg = download_report(driver, secid, inn)

            # Update log - remove old entry and add new one
            log_df = log_df[log_df['SECID'] != secid]  # Remove old entry
            log_df = add_log_entry(log_df, secid, inn, status, file_path, error_msg)

            # Save log after each attempt
            save_log(log_df)

            retry_count += 1
            if status == 'success':
                success_count += 1

        print(f"\n{'='*60}")
        print("RETRY SUMMARY")
        print(f"{'='*60}")
        print(f"Retried: {retry_count}")
        print(f"Success: {success_count}")
        print(f"Still errors: {retry_count - success_count}")
        print(f"{'='*60}\n")

    finally:
        driver.quit()
        print("Browser closed")

if __name__ == "__main__":
    retry_errors()
