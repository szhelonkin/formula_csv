#!/usr/bin/env python3
"""
Extract PDF reports from ZIP archives
"""

import os
import zipfile
import pandas as pd
from pathlib import Path

RAW_DIR = "./raw"
REP_DIR = "./rep"
EXTRACT_LOG = "extract_log.csv"

def extract_reports():
    """Extract PDF files from ZIP archives"""

    # Create rep directory if needed
    os.makedirs(REP_DIR, exist_ok=True)

    # Initialize log
    log_entries = []

    # Get all ZIP files
    zip_files = [f for f in os.listdir(RAW_DIR) if f.endswith('.zip')]

    print(f"\n{'='*60}")
    print(f"EXTRACT REPORTS FROM ZIP ARCHIVES")
    print(f"{'='*60}")
    print(f"Found {len(zip_files)} ZIP files to process\n")

    for zip_filename in zip_files:
        secid = zip_filename.replace('.zip', '')
        zip_path = os.path.join(RAW_DIR, zip_filename)

        try:
            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                file_list = zip_ref.namelist()

                # Filter out system files and directories
                actual_files = [f for f in file_list if not f.startswith('__MACOSX') and not f.endswith('/')]

                if len(actual_files) == 0:
                    print(f"SKIP {secid}: Empty archive")
                    log_entries.append({
                        'SECID': secid,
                        'STATUS': 'empty',
                        'FILES_COUNT': 0,
                        'OUTPUT_PATH': '',
                        'FILES_LIST': ''
                    })

                elif len(actual_files) == 1:
                    # Extract single file
                    source_file = actual_files[0]

                    # Determine extension from source file
                    ext = os.path.splitext(source_file)[1]
                    if not ext:
                        ext = '.pdf'  # Default to PDF

                    output_filename = f"{secid}{ext}"
                    output_path = os.path.join(REP_DIR, output_filename)

                    # Extract file
                    with zip_ref.open(source_file) as source, open(output_path, 'wb') as target:
                        target.write(source.read())

                    print(f"✅ {secid}: Extracted {source_file} -> {output_filename}")
                    log_entries.append({
                        'SECID': secid,
                        'STATUS': 'success',
                        'FILES_COUNT': 1,
                        'OUTPUT_PATH': output_path,
                        'FILES_LIST': source_file
                    })

                else:
                    # Multiple files
                    print(f"⚠️  {secid}: Multiple files ({len(actual_files)}): {', '.join(actual_files)}")
                    log_entries.append({
                        'SECID': secid,
                        'STATUS': 'multiple_files',
                        'FILES_COUNT': len(actual_files),
                        'OUTPUT_PATH': '',
                        'FILES_LIST': '; '.join(actual_files)
                    })

        except zipfile.BadZipFile:
            print(f"❌ {secid}: Bad ZIP file")
            log_entries.append({
                'SECID': secid,
                'STATUS': 'bad_zip',
                'FILES_COUNT': 0,
                'OUTPUT_PATH': '',
                'FILES_LIST': ''
            })

        except Exception as e:
            print(f"❌ {secid}: Error - {str(e)}")
            log_entries.append({
                'SECID': secid,
                'STATUS': 'error',
                'FILES_COUNT': 0,
                'OUTPUT_PATH': '',
                'FILES_LIST': str(e)
            })

    # Save log
    log_df = pd.DataFrame(log_entries)
    log_df.to_csv(EXTRACT_LOG, index=False)

    # Print summary
    print(f"\n{'='*60}")
    print("SUMMARY")
    print(f"{'='*60}")
    print(f"Total ZIP files: {len(zip_files)}")
    print(f"✅ Successfully extracted: {len(log_df[log_df['STATUS'] == 'success'])}")
    print(f"⚠️  Multiple files: {len(log_df[log_df['STATUS'] == 'multiple_files'])}")
    print(f"📭 Empty archives: {len(log_df[log_df['STATUS'] == 'empty'])}")
    print(f"❌ Bad ZIP files: {len(log_df[log_df['STATUS'] == 'bad_zip'])}")
    print(f"❌ Errors: {len(log_df[log_df['STATUS'] == 'error'])}")
    print(f"\n✅ Log saved to: {EXTRACT_LOG}")
    print(f"{'='*60}\n")

    # Show multiple files cases
    multiple_files_df = log_df[log_df['STATUS'] == 'multiple_files']
    if len(multiple_files_df) > 0:
        print(f"\n⚠️  Archives with multiple files ({len(multiple_files_df)}):")
        for idx, row in multiple_files_df.iterrows():
            print(f"  {row['SECID']}: {row['FILES_COUNT']} files - {row['FILES_LIST']}")

        # Save to separate file
        multiple_files_df.to_csv('archives_multiple_files.csv', index=False)
        print(f"\n✅ Multiple files list saved to: archives_multiple_files.csv")

if __name__ == "__main__":
    extract_reports()
