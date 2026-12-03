#!/usr/bin/env python3
"""
Check download status and generate reports
"""

import pandas as pd
import os

LOG_FILE = "download_log.csv"
RAW_DIR = "./raw"

def check_status():
    """Generate status report"""

    # Read log
    if not os.path.exists(LOG_FILE):
        print("No log file found. Please run download_reports.py first.")
        return

    df = pd.read_csv(LOG_FILE)

    # Count by status
    total = len(df)
    success = len(df[df['STATUS'] == 'success'])
    not_found = len(df[df['STATUS'] == 'not_found'])
    company_not_found = len(df[df['STATUS'] == 'company_not_found'])
    errors = len(df[df['STATUS'] == 'error'])

    print("\n" + "="*60)
    print("DOWNLOAD STATUS REPORT")
    print("="*60)
    print(f"Total companies processed: {total}")
    print(f"✅ Successfully downloaded: {success}")
    print(f"❌ No annual report for 2025: {not_found}")
    print(f"🔍 Company not found by INN: {company_not_found}")
    print(f"⚠️  Errors (need retry): {errors}")
    print("="*60)

    # Show error companies
    if errors > 0:
        print("\nCompanies with errors (can be retried):")
        error_df = df[df['STATUS'] == 'error']
        for idx, row in error_df.iterrows():
            print(f"  - {row['SECID']} (INN: {row['INN']})")

    # Check for missing files
    print("\nChecking downloaded files...")
    success_df = df[df['STATUS'] == 'success']
    missing_files = []

    for idx, row in success_df.iterrows():
        secid = row['SECID']
        file_zip = os.path.join(RAW_DIR, f"{secid}.zip")
        file_pdf = os.path.join(RAW_DIR, f"{secid}.pdf")

        if not os.path.exists(file_zip) and not os.path.exists(file_pdf):
            missing_files.append(secid)

    if missing_files:
        print(f"\n⚠️  WARNING: {len(missing_files)} files marked as success but not found:")
        for secid in missing_files[:10]:
            print(f"  - {secid}")
        if len(missing_files) > 10:
            print(f"  ... and {len(missing_files) - 10} more")
    else:
        print("✅ All successful downloads have files present")

    # Generate summary file
    summary = {
        'Total': total,
        'Success': success,
        'No Report': not_found,
        'Company Not Found': company_not_found,
        'Errors': errors,
        'Success Rate': f"{(success/total*100):.1f}%" if total > 0 else "0%"
    }

    summary_df = pd.DataFrame([summary])
    summary_df.to_csv('download_summary.csv', index=False)
    print("\n✅ Summary saved to: download_summary.csv")

    # Export companies by status
    if errors > 0:
        error_companies = df[df['STATUS'] == 'error'][['SECID', 'INN', 'ERROR_MESSAGE']]
        error_companies.to_csv('companies_with_errors.csv', index=False)
        print(f"✅ Error companies list saved to: companies_with_errors.csv")

    if not_found > 0:
        not_found_companies = df[df['STATUS'] == 'not_found'][['SECID', 'INN']]
        not_found_companies.to_csv('companies_no_report.csv', index=False)
        print(f"✅ Companies without annual reports saved to: companies_no_report.csv")

    if company_not_found > 0:
        not_found_by_inn = df[df['STATUS'] == 'company_not_found'][['SECID', 'INN']]
        not_found_by_inn.to_csv('companies_not_found_by_inn.csv', index=False)
        print(f"✅ Companies not found by INN saved to: companies_not_found_by_inn.csv")

    print("\n" + "="*60)

if __name__ == "__main__":
    check_status()
