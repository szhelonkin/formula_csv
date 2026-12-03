#!/usr/bin/env python3
"""
Extract PDF reports from ZIP/7z/RAR archives
Supports multiple file formats and merges multiple PDFs
"""

import os
import zipfile
import py7zr
import rarfile
import pandas as pd
from pathlib import Path
from pypdf import PdfWriter, PdfReader
import tempfile
import shutil

RAW_DIR = "./raw"
REP_DIR = "./rep"
EXTRACT_LOG = "./data/extract_log.csv"

# Set unrar tool path (will try system unrar if available)
rarfile.UNRAR_TOOL = shutil.which("unrar") or "unrar"

def merge_pdfs(pdf_files, output_path):
    """Merge multiple PDF files into one"""
    merger = PdfWriter()

    for pdf_file in sorted(pdf_files):
        try:
            reader = PdfReader(pdf_file)
            for page in reader.pages:
                merger.add_page(page)
        except Exception as e:
            print(f"    Warning: Could not read {os.path.basename(pdf_file)}: {e}")
            continue

    if len(merger.pages) > 0:
        merger.write(output_path)
        return True
    return False

def extract_archive(archive_path, secid, output_temp_dir):
    """Extract files from archive (ZIP/7z/RAR) to temp directory and return list of PDFs"""

    try:
        # Detect archive type
        if zipfile.is_zipfile(archive_path):
            # ZIP archive
            with zipfile.ZipFile(archive_path, 'r') as archive:
                archive.extractall(output_temp_dir)
        else:
            # Try 7z
            try:
                with py7zr.SevenZipFile(archive_path, 'r') as archive:
                    archive.extractall(output_temp_dir)
            except py7zr.Bad7zFile:
                # Try RAR
                try:
                    with rarfile.RarFile(archive_path, 'r') as archive:
                        archive.extractall(output_temp_dir)
                except (rarfile.NotRarFile, rarfile.RarCannotExec) as e:
                    return None, f"Unsupported format or unrar not installed: {e}"

        # Find all PDF files
        pdf_files = []
        for root, dirs, files in os.walk(output_temp_dir):
            for file in files:
                if file.lower().endswith('.pdf') and not file.startswith('._'):
                    pdf_files.append(os.path.join(root, file))

        return pdf_files, None

    except Exception as e:
        return None, str(e)

def extract_reports():
    """Extract PDF files from archives"""

    # Create rep directory if needed
    os.makedirs(REP_DIR, exist_ok=True)
    os.makedirs("./data", exist_ok=True)

    # Load existing log to skip already processed files
    processed_files = set()
    if os.path.exists(EXTRACT_LOG):
        try:
            existing_log = pd.read_csv(EXTRACT_LOG)
            # Skip files that were successfully extracted or are empty (no new data)
            processed_files = set(existing_log[existing_log['STATUS'].isin(['success', 'merged', 'empty'])]['SECID'].values)
            print(f"Found {len(processed_files)} already processed archives")
        except Exception as e:
            print(f"Warning: Could not load existing log: {e}")

    # Initialize log
    log_entries = []

    # Get all archive files
    archive_files = [f for f in os.listdir(RAW_DIR)
                     if f.endswith(('.zip', '.7z', '.rar'))]

    # Filter out already processed
    new_archives = [f for f in archive_files if f.rsplit('.', 1)[0] not in processed_files]

    print(f"\n{'='*60}")
    print(f"EXTRACT REPORTS FROM ARCHIVES (ZIP/7z/RAR)")
    print(f"{'='*60}")
    print(f"Found {len(archive_files)} archive files total")
    print(f"Already processed: {len(archive_files) - len(new_archives)}")
    print(f"New to process: {len(new_archives)}\n")

    if len(new_archives) == 0:
        print("✅ All archives already processed!")
        return

    for archive_filename in new_archives:
        secid = archive_filename.rsplit('.', 1)[0]  # Remove extension
        archive_path = os.path.join(RAW_DIR, archive_filename)

        # Create temp directory for this archive
        with tempfile.TemporaryDirectory() as temp_dir:
            # Extract archive
            pdf_files, error = extract_archive(archive_path, secid, temp_dir)

            if error:
                print(f"❌ {secid}: {error}")
                log_entries.append({
                    'SECID': secid,
                    'STATUS': 'error',
                    'FILES_COUNT': 0,
                    'OUTPUT_PATH': '',
                    'FILES_LIST': error
                })
                continue

            if not pdf_files:
                print(f"SKIP {secid}: No PDF files found")
                log_entries.append({
                    'SECID': secid,
                    'STATUS': 'empty',
                    'FILES_COUNT': 0,
                    'OUTPUT_PATH': '',
                    'FILES_LIST': ''
                })
                continue

            # Process based on number of PDFs
            if len(pdf_files) == 1:
                # Single PDF - just copy
                output_path = os.path.join(REP_DIR, f"{secid}.pdf")
                shutil.copy2(pdf_files[0], output_path)

                print(f"✅ {secid}: Extracted {os.path.basename(pdf_files[0])}")
                log_entries.append({
                    'SECID': secid,
                    'STATUS': 'success',
                    'FILES_COUNT': 1,
                    'OUTPUT_PATH': output_path,
                    'FILES_LIST': os.path.basename(pdf_files[0])
                })

            else:
                # Multiple PDFs - merge them
                output_path = os.path.join(REP_DIR, f"{secid}.pdf")

                try:
                    if merge_pdfs(pdf_files, output_path):
                        file_list = '; '.join([os.path.basename(f) for f in sorted(pdf_files)])
                        print(f"✅ {secid}: Merged {len(pdf_files)} PDFs into one")
                        log_entries.append({
                            'SECID': secid,
                            'STATUS': 'merged',
                            'FILES_COUNT': len(pdf_files),
                            'OUTPUT_PATH': output_path,
                            'FILES_LIST': file_list
                        })
                    else:
                        file_list = '; '.join([os.path.basename(f) for f in sorted(pdf_files)])
                        print(f"❌ {secid}: Failed to merge {len(pdf_files)} PDFs")
                        log_entries.append({
                            'SECID': secid,
                            'STATUS': 'merge_failed',
                            'FILES_COUNT': len(pdf_files),
                            'OUTPUT_PATH': '',
                            'FILES_LIST': file_list
                        })
                except Exception as e:
                    file_list = '; '.join([os.path.basename(f) for f in sorted(pdf_files)])
                    print(f"❌ {secid}: Error merging PDFs - {str(e)}")
                    log_entries.append({
                        'SECID': secid,
                        'STATUS': 'merge_error',
                        'FILES_COUNT': len(pdf_files),
                        'OUTPUT_PATH': '',
                        'FILES_LIST': file_list
                    })

    # Save log - append to existing if it exists
    new_log_df = pd.DataFrame(log_entries)

    if os.path.exists(EXTRACT_LOG) and len(new_log_df) > 0:
        try:
            existing_df = pd.read_csv(EXTRACT_LOG)
            # Remove old entries for the same SECIDs (in case of re-processing)
            existing_df = existing_df[~existing_df['SECID'].isin(new_log_df['SECID'])]
            # Append new entries
            combined_df = pd.concat([existing_df, new_log_df], ignore_index=True)
            combined_df.to_csv(EXTRACT_LOG, index=False)
            log_df = combined_df
        except Exception as e:
            print(f"Warning: Could not append to existing log: {e}")
            new_log_df.to_csv(EXTRACT_LOG, index=False)
            log_df = new_log_df
    else:
        new_log_df.to_csv(EXTRACT_LOG, index=False)
        log_df = new_log_df

    # Print summary
    print(f"\n{'='*60}")
    print("SUMMARY")
    print(f"{'='*60}")
    print(f"Total archives: {len(archive_files)}")
    print(f"✅ Successfully extracted (single): {len(log_df[log_df['STATUS'] == 'success'])}")
    print(f"✅ Successfully merged (multiple): {len(log_df[log_df['STATUS'] == 'merged'])}")
    print(f"📭 Empty archives: {len(log_df[log_df['STATUS'] == 'empty'])}")
    print(f"❌ Merge failed: {len(log_df[log_df['STATUS'] == 'merge_failed'])}")
    print(f"❌ Merge errors: {len(log_df[log_df['STATUS'] == 'merge_error'])}")
    print(f"❌ Extract errors: {len(log_df[log_df['STATUS'] == 'error'])}")

    total_success = len(log_df[log_df['STATUS'].isin(['success', 'merged'])])
    print(f"\n📊 Total PDFs in /rep: {total_success}")
    print(f"\n✅ Log saved to: {EXTRACT_LOG}")
    print(f"{'='*60}\n")

    # Show errors if any
    error_df = log_df[log_df['STATUS'].isin(['error', 'merge_failed', 'merge_error'])]
    if len(error_df) > 0:
        print(f"\n⚠️  Files with issues ({len(error_df)}):")
        for idx, row in error_df.iterrows():
            print(f"  {row['SECID']}: {row['STATUS']} - {row['FILES_LIST'][:100]}")

        error_df.to_csv('extract_errors.csv', index=False)
        print(f"\n✅ Errors saved to: extract_errors.csv")

if __name__ == "__main__":
    extract_reports()
