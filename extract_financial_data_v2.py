#!/usr/bin/env python3
"""
Improved version of financial data extraction
Uses better patterns and validation
"""

import fitz
import re
import os
import pandas as pd

REP_DIR = "./rep"
OUTPUT_FILE = "financial_data_v2.csv"

def extract_text_from_pdf(pdf_path):
    """Extract text from PDF"""
    try:
        doc = fitz.open(pdf_path)
        full_text = ""
        for page_num in range(min(50, len(doc))):
            full_text += doc[page_num].get_text()
        doc.close()
        return full_text
    except:
        return None

def clean_number(text):
    """Extract first valid number from text"""
    if not text:
        return None

    # Remove spaces, newlines, non-breaking spaces
    cleaned = text.replace(' ', '').replace('\n', '').replace('\xa0', '').replace('\r', '')

    # Handle negative numbers in parentheses
    cleaned = cleaned.replace('(', '-').replace(')', '')

    # Extract first sequence of digits (possibly with minus)
    match = re.search(r'-?\d+', cleaned)
    if match:
        num = match.group(0)
        # Validate: must be at least 1 digit, not just a code
        if len(num) >= 1:
            return num

    return None

def find_balance_sheet_section(text):
    """Find balance sheet section in text"""
    # Look for balance sheet markers
    patterns = [
        r'БУХГАЛТЕРСКИЙ БАЛАНС.*?(?=ОТЧЕТ О ФИНАНСОВЫХ|ОТЧЕТ ОБ ИЗМЕНЕНИЯХ|$)',
        r'Бухгалтерский баланс.*?(?=Отчет о финансовых|Отчет об изменениях|$)',
        r'АКТИВ.*?ПАССИВ.*?БАЛАНС',
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            return match.group(0)

    return None

def find_profit_loss_section(text):
    """Find profit/loss statement section"""
    patterns = [
        r'ОТЧЕТ О ФИНАНСОВЫХ РЕЗУЛЬТАТАХ.*?(?=ОТЧЕТ ОБ ИЗМЕНЕНИЯХ|ОТЧЕТ О ДВИЖЕНИИ|ПОЯСНЕНИЯ|$)',
        r'Отчет о финансовых результатах.*?(?=Отчет об изменениях|Отчет о движении|Пояснения|$)',
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            return match.group(0)[:5000]  # Limit size

    return None

def extract_value_by_code_improved(text, code, field_name, context_keywords=None):
    """
    Improved extraction - looks for code with proper context validation
    """

    if not text:
        return None

    lines = text.split('\n')

    for i, line in enumerate(lines):
        # Check if code is in this line
        if code not in line:
            continue

        # Validate context if keywords provided
        if context_keywords:
            # Check previous 3 lines for context keywords
            context = '\n'.join(lines[max(0, i-3):i+1])
            if not any(keyword.lower() in context.lower() for keyword in context_keywords):
                continue

        # Found code with valid context - extract number from next lines
        for j in range(i, min(len(lines), i + 5)):
            # Look for lines with substantial numbers (at least 3 digits)
            if re.search(r'\d{3,}', lines[j]):
                # Get all numbers from this line
                numbers = re.findall(r'[\d\s\xa0]+', lines[j])
                if numbers:
                    # Take first substantial number
                    for num_str in numbers:
                        cleaned = clean_number(num_str)
                        if cleaned and len(cleaned) >= 3:
                            return cleaned

    return None

def extract_financial_data(pdf_path):
    """Extract financial data with improved algorithm"""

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

    if len(text.strip()) < 500:
        print("  📄 Scanned PDF (OCR required)")
        return {
            'SECID': secid,
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None,
            'status': 'scanned_pdf'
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

    # Try to find balance sheet section first
    balance_section = find_balance_sheet_section(text)
    profit_section = find_profit_loss_section(text)

    # Use full text if sections not found
    if not balance_section:
        balance_section = text
    if not profit_section:
        profit_section = text

    # Extract Fixed Assets (1150)
    value = extract_value_by_code_improved(
        balance_section, '1150', 'Fixed Assets',
        context_keywords=['Основные средства', 'основные средства']
    )
    if value:
        results['fixed_assets'] = value
        print(f"  ✅ Основные средства (1150): {value}")
    else:
        print(f"  ❌ Основные средства (1150): NOT FOUND")

    # Extract Current Assets (1200) - ИТОГО по разделу II
    value = extract_value_by_code_improved(
        balance_section, '1200', 'Current Assets',
        context_keywords=['ИТОГО по разделу II', 'Итого по разделу II', 'ОБОРОТНЫЕ АКТИВЫ', 'II. ОБОРОТНЫЕ АКТИВЫ']
    )
    if value:
        results['current_assets'] = value
        print(f"  ✅ Оборотные активы (1200): {value}")
    else:
        print(f"  ❌ Оборотные активы (1200): NOT FOUND")

    # Extract Long-term Liabilities (1400) - ИТОГО по разделу IV
    value = extract_value_by_code_improved(
        balance_section, '1400', 'Long-term Liabilities',
        context_keywords=['ИТОГО по разделу IV', 'Итого по разделу IV', 'ДОЛГОСРОЧНЫЕ ОБЯЗАТЕЛЬСТВА']
    )
    if value:
        results['long_term_liabilities'] = value
        print(f"  ✅ Долгосрочные обязательства (1400): {value}")
    else:
        print(f"  ❌ Долгосрочные обязательства (1400): NOT FOUND")

    # Extract Short-term Liabilities (1500) - ИТОГО по разделу V
    value = extract_value_by_code_improved(
        balance_section, '1500', 'Short-term Liabilities',
        context_keywords=['ИТОГО по разделу V', 'Итого по разделу V', 'КРАТКОСРОЧНЫЕ ОБЯЗАТЕЛЬСТВА']
    )
    if value:
        results['short_term_liabilities'] = value
        print(f"  ✅ Краткосрочные обязательства (1500): {value}")
    else:
        print(f"  ❌ Краткосрочные обязательства (1500): NOT FOUND")

    # Extract Profit from Sales (2200)
    value = extract_value_by_code_improved(
        profit_section, '2200', 'Profit from Sales',
        context_keywords=['Прибыль', 'от продаж', 'убыток']
    )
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
    """Process all PDFs"""

    print(f"\n{'#'*80}")
    print(f"# IMPROVED FINANCIAL DATA EXTRACTION v2")
    print(f"# Source: {REP_DIR}")
    print(f"# Output: {OUTPUT_FILE}")
    print(f"{'#'*80}\n")

    pdf_files = sorted([f for f in os.listdir(REP_DIR) if f.endswith('.pdf') or f.endswith('.PDF')])
    print(f"Found {len(pdf_files)} PDF files\n")

    all_results = []

    for pdf_file in pdf_files:
        pdf_path = os.path.join(REP_DIR, pdf_file)
        try:
            result = extract_financial_data(pdf_path)
            all_results.append(result)
        except Exception as e:
            print(f"\n❌ ERROR processing {pdf_file}: {str(e)}")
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

    # Summary
    print(f"\n\n{'#'*80}")
    print(f"# SUMMARY")
    print(f"{'#'*80}\n")

    total = len(df)
    complete = len(df[df['status'] == 'complete'])
    partial = len(df[df['status'] == 'partial_data'])
    no_data = len(df[df['status'] == 'no_data_found'])
    scanned = len(df[df['status'] == 'scanned_pdf'])
    errors = len(df[df['status'].isin(['error_reading_pdf', 'fatal_error'])])

    print(f"Total PDFs: {total}")
    print(f"  ✅ Complete (5/5): {complete} ({complete/total*100:.1f}%)")
    print(f"  ⚠️  Partial: {partial} ({partial/total*100:.1f}%)")
    print(f"  ❌ No data: {no_data} ({no_data/total*100:.1f}%)")
    print(f"  📄 Scanned: {scanned} ({scanned/total*100:.1f}%)")
    print(f"  💥 Errors: {errors} ({errors/total*100:.1f}%)")

    print(f"\n✅ Results saved to: {OUTPUT_FILE}")
    print(f"{'#'*80}\n")

    # Show improvements
    complete_df = df[df['status'] == 'complete']
    if len(complete_df) > 0:
        print(f"Complete records: {', '.join(complete_df['SECID'].tolist()[:20])}")
        if len(complete_df) > 20:
            print(f"... and {len(complete_df) - 20} more")

if __name__ == "__main__":
    main()
