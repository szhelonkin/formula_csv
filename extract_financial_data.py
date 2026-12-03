#!/usr/bin/env python3
"""
Extract financial data from PDF reports
Extracts: Fixed Assets, Current Assets, Long-term Liabilities,
          Short-term Liabilities, Profit from Sales
"""

import fitz  # PyMuPDF
import re
import os
import pandas as pd
from pathlib import Path

REP_DIR = "./rep"
OUTPUT_FILE = "financial_data.csv"

def extract_text_from_pdf(pdf_path):
    """Extract all text from PDF"""
    try:
        doc = fitz.open(pdf_path)
        full_text = ""

        # Limit to first 50 pages (financial statements are usually in first pages)
        for page_num in range(min(50, len(doc))):
            page = doc[page_num]
            full_text += page.get_text()

        doc.close()
        return full_text
    except Exception as e:
        print(f"  ❌ Error reading PDF: {str(e)}")
        return None

def clean_number(text):
    """Clean number - remove spaces, keep only first number (current year)"""
    if not text:
        return None

    # Remove all spaces and non-breaking spaces
    cleaned = text.strip().replace(' ', '').replace('\xa0', '').replace('\n', '')

    # Remove parentheses for negative numbers
    cleaned = cleaned.replace('(', '-').replace(')', '')

    # Extract first number (digits only)
    match = re.match(r'(-?\d+)', cleaned)
    if match:
        return match.group(1)

    return None

def extract_value_by_code(text, code, field_name):
    """
    Extract value by code (e.g., 1150, 1200, etc.)
    Returns first number after the code (current year value)
    """

    # Pattern: Find code on separate line, then capture next lines with numbers
    # The structure is usually:
    # Line 1: Description
    # Line 2: Code (e.g., 1150)
    # Line 3-5: Numbers for different years (2025, 2024, 2023)

    pattern = rf'{code}\s*\n\s*([^\n]+)'
    match = re.search(pattern, text)

    if match:
        # Get the line after code
        number_line = match.group(1)
        value = clean_number(number_line)
        if value:
            return value

    # Alternative pattern: code and numbers on same line or next few lines
    # Look for code followed by whitespace and numbers
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if code in line:
            # Check current line and next 3 lines for numbers
            for j in range(i, min(len(lines), i + 4)):
                # Look for line with numbers
                if re.search(r'\d{3,}', lines[j]):
                    value = clean_number(lines[j])
                    if value and len(value) >= 3:  # At least 3 digits
                        return value

    return None

def extract_financial_data(pdf_path):
    """Extract all financial indicators from PDF"""

    secid = os.path.basename(pdf_path).replace('.pdf', '').replace('.PDF', '')

    print(f"\n{'='*80}")
    print(f"Processing: {secid}")
    print(f"{'='*80}")

    text = extract_text_from_pdf(pdf_path)

    if not text:
        return {
            'SECID': secid,
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None,
            'status': 'error_reading_pdf'
        }

    # Check if this is a scanned PDF (very little text extracted)
    if len(text.strip()) < 500:
        print("  ⚠️  Possibly scanned PDF (OCR required)")
        return {
            'SECID': secid,
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None,
            'status': 'scanned_pdf'
        }

    # Extract values
    results = {
        'SECID': secid,
        'fixed_assets': None,
        'current_assets': None,
        'long_term_liabilities': None,
        'short_term_liabilities': None,
        'profit_from_sales': None,
        'status': 'processed'
    }

    # Fixed Assets (Основные средства) - code 1150
    value = extract_value_by_code(text, '1150', 'Fixed Assets')
    if value:
        results['fixed_assets'] = value
        print(f"  ✅ Основные средства (1150): {value} тыс. руб.")
    else:
        print(f"  ❌ Основные средства (1150): NOT FOUND")

    # Current Assets (Оборотные активы) - code 1200 (ИТОГО по разделу II)
    value = extract_value_by_code(text, '1200', 'Current Assets')
    if value:
        results['current_assets'] = value
        print(f"  ✅ Оборотные активы (1200): {value} тыс. руб.")
    else:
        print(f"  ❌ Оборотные активы (1200): NOT FOUND")

    # Long-term Liabilities (Долгосрочные обязательства) - code 1400
    value = extract_value_by_code(text, '1400', 'Long-term Liabilities')
    if value:
        results['long_term_liabilities'] = value
        print(f"  ✅ Долгосрочные обязательства (1400): {value} тыс. руб.")
    else:
        print(f"  ❌ Долгосрочные обязательства (1400): NOT FOUND")

    # Short-term Liabilities (Краткосрочные обязательства) - code 1500
    value = extract_value_by_code(text, '1500', 'Short-term Liabilities')
    if value:
        results['short_term_liabilities'] = value
        print(f"  ✅ Краткосрочные обязательства (1500): {value} тыс. руб.")
    else:
        print(f"  ❌ Краткосрочные обязательства (1500): NOT FOUND")

    # Profit from Sales (Прибыль от продаж) - code 2200
    value = extract_value_by_code(text, '2200', 'Profit from Sales')
    if value:
        results['profit_from_sales'] = value
        print(f"  ✅ Прибыль от продаж (2200): {value} тыс. руб.")
    else:
        print(f"  ❌ Прибыль от продаж (2200): NOT FOUND")

    # Update status
    fields_found = sum(1 for k, v in results.items() if k != 'SECID' and k != 'status' and v is not None)
    if fields_found == 0:
        results['status'] = 'no_data_found'
    elif fields_found < 5:
        results['status'] = 'partial_data'
    else:
        results['status'] = 'complete'

    print(f"  Status: {results['status']} ({fields_found}/5 fields)")

    return results

def main():
    """Process all PDF files"""

    print(f"\n{'#'*80}")
    print(f"# FINANCIAL DATA EXTRACTION")
    print(f"# Source: {REP_DIR}")
    print(f"# Output: {OUTPUT_FILE}")
    print(f"{'#'*80}\n")

    # Get all PDF files
    pdf_files = sorted([f for f in os.listdir(REP_DIR) if f.endswith('.pdf') or f.endswith('.PDF')])

    print(f"Found {len(pdf_files)} PDF files\n")

    all_results = []

    for pdf_file in pdf_files:
        pdf_path = os.path.join(REP_DIR, pdf_file)

        try:
            result = extract_financial_data(pdf_path)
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

    # Save results
    df = pd.DataFrame(all_results)
    df.to_csv(OUTPUT_FILE, index=False)

    # Print summary
    print(f"\n\n{'#'*80}")
    print(f"# SUMMARY")
    print(f"{'#'*80}\n")

    total = len(df)
    complete = len(df[df['status'] == 'complete'])
    partial = len(df[df['status'] == 'partial_data'])
    no_data = len(df[df['status'] == 'no_data_found'])
    scanned = len(df[df['status'] == 'scanned_pdf'])
    errors = len(df[df['status'].isin(['error_reading_pdf', 'fatal_error'])])

    print(f"Total PDFs processed: {total}")
    print(f"  ✅ Complete (5/5 fields): {complete}")
    print(f"  ⚠️  Partial data: {partial}")
    print(f"  ❌ No data found: {no_data}")
    print(f"  📄 Scanned PDFs (OCR needed): {scanned}")
    print(f"  💥 Errors: {errors}")

    success_rate = (complete / total * 100) if total > 0 else 0
    print(f"\nSuccess rate: {success_rate:.1f}%")

    print(f"\n✅ Results saved to: {OUTPUT_FILE}")
    print(f"{'#'*80}\n")

    # Show sample of complete records
    complete_df = df[df['status'] == 'complete'].head(5)
    if len(complete_df) > 0:
        print("\nSample of complete records:")
        print(complete_df[['SECID', 'fixed_assets', 'current_assets', 'profit_from_sales']].to_string(index=False))

    # Show scanned PDFs
    scanned_df = df[df['status'] == 'scanned_pdf']
    if len(scanned_df) > 0:
        print(f"\n⚠️  Scanned PDFs ({len(scanned_df)}):")
        print(", ".join(scanned_df['SECID'].tolist()))

if __name__ == "__main__":
    main()
