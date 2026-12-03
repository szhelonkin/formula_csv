#!/usr/bin/env python3
"""
Financial data extraction with OCR support for scanned PDFs
"""

import fitz  # PyMuPDF
import pytesseract
from pdf2image import convert_from_path
import re
import os
import pandas as pd
from PIL import Image
import tempfile

REP_DIR = "./rep"
OUTPUT_FILE = "./data/financial_data_ocr.csv"

# OCR settings
USE_OCR = True  # Set to False to disable OCR
OCR_PAGES_LIMIT = 15  # Only OCR first N pages (balance/profit usually in first pages)

def extract_text_from_pdf(pdf_path):
    """Extract text using PyMuPDF"""
    try:
        doc = fitz.open(pdf_path)
        full_text = ""
        for page_num in range(min(50, len(doc))):
            full_text += doc[page_num].get_text()
        doc.close()
        return full_text
    except:
        return None

def extract_text_with_ocr(pdf_path):
    """Extract text using OCR (tesseract) for scanned PDFs"""
    print("    🔍 Running OCR (this may take a while)...")

    try:
        # Convert PDF to images (only first N pages to save time)
        images = convert_from_path(
            pdf_path,
            first_page=1,
            last_page=OCR_PAGES_LIMIT,
            dpi=200  # Lower DPI for faster processing
        )

        full_text = ""
        for i, image in enumerate(images):
            print(f"    📄 OCR page {i+1}/{len(images)}...")

            # Use tesseract with Russian language
            text = pytesseract.image_to_string(image, lang='rus+eng')
            full_text += text + "\n"

        print(f"    ✅ OCR completed: {len(full_text)} characters extracted")
        return full_text

    except Exception as e:
        print(f"    ❌ OCR failed: {str(e)}")
        return None

def clean_number(text):
    """Extract first valid number"""
    if not text:
        return None

    cleaned = text.replace(' ', '').replace('\n', '').replace('\xa0', '').replace('\r', '')
    cleaned = cleaned.replace('(', '-').replace(')', '')

    match = re.search(r'-?\d+', cleaned)
    if match:
        num = match.group(0)
        if len(num) >= 1:
            return num
    return None

def validate_number(value, field_name):
    """Validate that extracted number is reasonable"""
    if not value:
        return None

    try:
        num = int(value)

        # Validate ranges (in thousands of rubles)
        # Assets and liabilities should be positive (or reasonable negative for losses)
        if field_name in ['fixed_assets', 'current_assets', 'long_term_liabilities', 'short_term_liabilities']:
            if num < 0:  # These should not be negative
                return None
            if num > 100000000000000:  # Too large (100 trillion)
                return None

        if field_name == 'profit_from_sales':
            # Profit can be negative (loss), but not too extreme
            if abs(num) > 10000000000000:  # > 10 trillion
                return None

        return value

    except:
        return None

def extract_value_by_code(text, code, field_name):
    """Extract value by code with validation"""

    if not text:
        return None

    # Pattern: Find code on separate line, then capture next lines with numbers
    pattern = rf'{code}\s*\n\s*([^\n]+)'
    match = re.search(pattern, text)

    if match:
        # Get the line after code
        number_line = match.group(1)
        value = clean_number(number_line)
        if value:
            validated = validate_number(value, field_name)
            if validated:
                return validated

    # Alternative pattern: code and numbers on same line or next few lines
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if code in line:
            # Check current line and next 3 lines for numbers
            for j in range(i, min(len(lines), i + 4)):
                # Look for line with numbers (at least 3 digits, not just the code)
                if re.search(r'\d{3,}', lines[j]):
                    value = clean_number(lines[j])
                    # Make sure we didn't just extract the code itself
                    if value and len(value) >= 3 and value != code:
                        validated = validate_number(value, field_name)
                        if validated:
                            return validated

    return None

def extract_financial_data(pdf_path, use_ocr=True):
    """Extract financial data with OCR fallback"""

    secid = os.path.basename(pdf_path).replace('.pdf', '').replace('.PDF', '')

    print(f"\n{'='*80}")
    print(f"Processing: {secid}")
    print(f"{'='*80}")

    # Try normal text extraction first
    text = extract_text_from_pdf(pdf_path)

    if text is None:
        return {
            'SECID': secid,
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None,
            'status': 'error_reading_pdf'
        }

    # Check if scanned (very little text)
    is_scanned = len(text.strip()) < 500

    if is_scanned and use_ocr and USE_OCR:
        print(f"  📄 Scanned PDF detected - using OCR")
        ocr_text = extract_text_with_ocr(pdf_path)

        if ocr_text and len(ocr_text) > 500:
            text = ocr_text  # Use OCR text
            is_scanned = False  # Mark as processed
        else:
            print(f"  ⚠️  OCR failed or returned insufficient text")

    if is_scanned:
        return {
            'SECID': secid,
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None,
            'status': 'scanned_pdf_ocr_failed'
        }

    results = {
        'SECID': secid,
        'fixed_assets': None,
        'current_assets': None,
        'long_term_liabilities': None,
        'short_term_liabilities': None,
        'profit_from_sales': None,
        'status': 'processed'
    }

    # Extract values
    value = extract_value_by_code(text, '1150', 'fixed_assets')
    if value:
        results['fixed_assets'] = value
        print(f"  ✅ Основные средства (1150): {value}")
    else:
        print(f"  ❌ Основные средства (1150): NOT FOUND")

    value = extract_value_by_code(text, '1200', 'current_assets')
    if value:
        results['current_assets'] = value
        print(f"  ✅ Оборотные активы (1200): {value}")
    else:
        print(f"  ❌ Оборотные активы (1200): NOT FOUND")

    value = extract_value_by_code(text, '1400', 'long_term_liabilities')
    if value:
        results['long_term_liabilities'] = value
        print(f"  ✅ Долгосрочные обязательства (1400): {value}")
    else:
        print(f"  ❌ Долгосрочные обязательства (1400): NOT FOUND")

    value = extract_value_by_code(text, '1500', 'short_term_liabilities')
    if value:
        results['short_term_liabilities'] = value
        print(f"  ✅ Краткосрочные обязательства (1500): {value}")
    else:
        print(f"  ❌ Краткосрочные обязательства (1500): NOT FOUND")

    value = extract_value_by_code(text, '2200', 'profit_from_sales')
    if value:
        results['profit_from_sales'] = value
        print(f"  ✅ Прибыль от продаж (2200): {value}")
    else:
        print(f"  ❌ Прибыль от продаж (2200): NOT FOUND")

    # Update status
    fields_found = sum(1 for k, v in results.items() if k not in ['SECID', 'status'] and v is not None)
    if fields_found == 0:
        results['status'] = 'no_data_found'
    elif fields_found < 5:
        results['status'] = 'partial_data'
    else:
        results['status'] = 'complete'

    print(f"  Status: {results['status']} ({fields_found}/5 fields)")

    return results

def main():
    """Process all PDFs with OCR support"""

    print(f"\n{'#'*80}")
    print(f"# FINANCIAL DATA EXTRACTION WITH OCR")
    print(f"# Source: {REP_DIR}")
    print(f"# Output: {OUTPUT_FILE}")
    print(f"# OCR: {'ENABLED' if USE_OCR else 'DISABLED'}")
    print(f"{'#'*80}\n")

    # Create data directory if needed
    os.makedirs("./data", exist_ok=True)

    # Load existing results to skip already processed files
    processed_files = set()
    if os.path.exists(OUTPUT_FILE):
        try:
            existing_df = pd.read_csv(OUTPUT_FILE)
            # Skip files that have been processed (even if partial data)
            processed_files = set(existing_df['SECID'].values)
            print(f"Found {len(processed_files)} already processed PDFs")
        except Exception as e:
            print(f"Warning: Could not load existing results: {e}")

    pdf_files = sorted([f for f in os.listdir(REP_DIR) if f.endswith('.pdf') or f.endswith('.PDF')])

    # Filter out already processed files
    new_pdf_files = [f for f in pdf_files if f.replace('.pdf', '').replace('.PDF', '') not in processed_files]

    print(f"Found {len(pdf_files)} PDF files total")
    print(f"Already processed: {len(pdf_files) - len(new_pdf_files)}")
    print(f"New to process: {len(new_pdf_files)}\n")

    if len(new_pdf_files) == 0:
        print("✅ All PDFs already processed!")
        return

    all_results = []

    for pdf_file in new_pdf_files:
        pdf_path = os.path.join(REP_DIR, pdf_file)

        try:
            result = extract_financial_data(pdf_path, use_ocr=USE_OCR)
            all_results.append(result)
        except Exception as e:
            print(f"\n❌ FATAL ERROR processing {pdf_file}: {str(e)}")
            all_results.append({
                'SECID': pdf_file.replace('.pdf', '').replace('.PDF', ''),
                'fixed_assets': None,
                'current_assets': None,
                'long_term_liabilities': None,
                'short_term_liabilities': None,
                'profit_from_sales': None,
                'status': 'fatal_error'
            })

    # Save results - append to existing if it exists
    new_df = pd.DataFrame(all_results)

    if os.path.exists(OUTPUT_FILE) and len(new_df) > 0:
        try:
            existing_df = pd.read_csv(OUTPUT_FILE)
            # Remove old entries for the same SECIDs (in case of re-processing)
            existing_df = existing_df[~existing_df['SECID'].isin(new_df['SECID'])]
            # Append new entries
            combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            combined_df.to_csv(OUTPUT_FILE, index=False)
            df = combined_df
        except Exception as e:
            print(f"Warning: Could not append to existing file: {e}")
            new_df.to_csv(OUTPUT_FILE, index=False)
            df = new_df
    else:
        new_df.to_csv(OUTPUT_FILE, index=False)
        df = new_df

    # Summary
    print(f"\n\n{'#'*80}")
    print(f"# SUMMARY")
    print(f"{'#'*80}\n")

    total = len(new_df)  # Show stats for newly processed files only
    complete = len(new_df[new_df['status'] == 'complete'])
    partial = len(new_df[new_df['status'] == 'partial_data'])
    no_data = len(new_df[new_df['status'] == 'no_data_found'])
    scanned_failed = len(new_df[new_df['status'] == 'scanned_pdf_ocr_failed'])
    errors = len(new_df[new_df['status'].isin(['error_reading_pdf', 'fatal_error'])])

    print(f"Total PDFs: {total}")
    print(f"  ✅ Complete (5/5): {complete} ({complete/total*100:.1f}%)")
    print(f"  ⚠️  Partial: {partial} ({partial/total*100:.1f}%)")
    print(f"  ❌ No data: {no_data} ({no_data/total*100:.1f}%)")
    print(f"  📄 OCR failed: {scanned_failed} ({scanned_failed/total*100:.1f}%)")
    print(f"  💥 Errors: {errors} ({errors/total*100:.1f}%)")

    success_total = complete + partial
    print(f"\n📊 Total with data: {success_total} ({success_total/total*100:.1f}%)")

    print(f"\n✅ Results saved to: {OUTPUT_FILE}")
    print(f"{'#'*80}\n")

    # Show complete records
    complete_df = df[df['status'] == 'complete']
    if len(complete_df) > 0:
        print(f"Complete records ({len(complete_df)}):")
        print(", ".join(complete_df['SECID'].tolist()))

if __name__ == "__main__":
    main()
