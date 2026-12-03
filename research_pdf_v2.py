#!/usr/bin/env python3
"""
Improved research script for PDF data extraction
"""

import fitz  # PyMuPDF
import re
import os

REP_DIR = "./rep"

def extract_text_from_pdf(pdf_path):
    """Extract all text from PDF"""
    doc = fitz.open(pdf_path)
    full_text = ""

    for page_num in range(len(doc)):
        page = doc[page_num]
        full_text += page.get_text()

    doc.close()
    return full_text

def clean_number(text):
    """Clean and normalize number from text"""
    # Remove spaces, non-breaking spaces, newlines
    cleaned = re.sub(r'[\s\xa0\n\r]+', '', text)
    # Remove parentheses (negative numbers)
    cleaned = cleaned.replace('(', '-').replace(')', '')
    return cleaned

def extract_balance_sheet_data(text):
    """Extract balance sheet data with improved patterns"""

    results = {}

    # Try to find balance sheet section
    bs_patterns = [
        r'БУХГАЛТЕРСКИЙ БАЛАНС.*?(?=ОТЧЕТ|$)',
        r'Бухгалтерский баланс.*?(?=Отчет|$)',
    ]

    balance_section = None
    for pattern in bs_patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            balance_section = match.group(0)
            break

    if not balance_section:
        return results

    print("\n" + "="*80)
    print("BALANCE SHEET SECTION FOUND")
    print("="*80)

    # Основные средства (code 1150)
    patterns = [
        # Pattern 1: Line with name and number
        r'Основные средства.*?(\d[\d\s\xa0]{3,})',
        # Pattern 2: Code 1150 followed by number
        r'1150.*?(\d[\d\s\xa0]{3,})',
        # Pattern 3: More flexible
        r'(?:Основные\s+средства|1150)[\s\S]{0,100}?(\d+(?:[\s\xa0]\d+)*)',
    ]

    for pattern in patterns:
        match = re.search(pattern, balance_section, re.IGNORECASE)
        if match:
            results['fixed_assets'] = clean_number(match.group(1))
            print(f"✅ Основные средства (1150): {results['fixed_assets']}")
            break

    # Оборотные активы (code 1200)
    patterns = [
        r'(?:Оборотные\s+активы|ИТОГО по разделу II).*?(?:1200).*?(\d[\d\s\xa0]{3,})',
        r'1200.*?(\d[\d\s\xa0]{3,})',
        r'(?:Оборотные\s+активы)[\s\S]{0,100}?(\d+(?:[\s\xa0]\d+)*)',
    ]

    for pattern in patterns:
        match = re.search(pattern, balance_section, re.IGNORECASE)
        if match:
            results['current_assets'] = clean_number(match.group(1))
            print(f"✅ Оборотные активы (1200): {results['current_assets']}")
            break

    # Долгосрочные обязательства (code 1400)
    patterns = [
        r'(?:Долгосрочные\s+обязательства|ИТОГО по разделу IV).*?(?:1400).*?(\d[\d\s\xa0]{3,})',
        r'1400.*?(\d[\d\s\xa0]{3,})',
    ]

    for pattern in patterns:
        match = re.search(pattern, balance_section, re.IGNORECASE)
        if match:
            results['long_term_liabilities'] = clean_number(match.group(1))
            print(f"✅ Долгосрочные обязательства (1400): {results['long_term_liabilities']}")
            break

    # Краткосрочные обязательства (code 1500)
    patterns = [
        r'(?:Краткосрочные\s+обязательства|ИТОГО по разделу V).*?(?:1500).*?(\d[\d\s\xa0]{3,})',
        r'1500.*?(\d[\d\s\xa0]{3,})',
    ]

    for pattern in patterns:
        match = re.search(pattern, balance_section, re.IGNORECASE)
        if match:
            results['short_term_liabilities'] = clean_number(match.group(1))
            print(f"✅ Краткосрочные обязательства (1500): {results['short_term_liabilities']}")
            break

    return results

def extract_profit_loss_data(text):
    """Extract profit/loss statement data"""

    results = {}

    # Find profit/loss section
    pl_patterns = [
        r'ОТЧЕТ О ФИНАНСОВЫХ РЕЗУЛЬТАТАХ.*?(?=ОТЧЕТ|ПОЯСНЕНИЯ|$)',
        r'Отчет о финансовых результатах.*?(?=Отчет|Пояснения|$)',
    ]

    pl_section = None
    for pattern in pl_patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            pl_section = match.group(0)[:3000]  # Limit to first 3000 chars
            break

    if not pl_section:
        return results

    print("\n" + "="*80)
    print("PROFIT/LOSS STATEMENT FOUND")
    print("="*80)

    # Прибыль от продаж (code 2200)
    patterns = [
        r'Прибыль.*?от продаж.*?(?:2200).*?(\d[\d\s\xa0\-()]{3,})',
        r'2200.*?(\d[\d\s\xa0\-()]{3,})',
        r'(?:Прибыль.*?от продаж)[\s\S]{0,100}?([(\-]?\d+(?:[\s\xa0]\d+)*[)]?)',
    ]

    for pattern in patterns:
        match = re.search(pattern, pl_section, re.IGNORECASE)
        if match:
            results['profit_from_sales'] = clean_number(match.group(1))
            print(f"✅ Прибыль от продаж (2200): {results['profit_from_sales']}")
            break

    return results

def analyze_pdf(pdf_path):
    """Analyze single PDF"""

    print(f"\n{'#'*80}")
    print(f"# {os.path.basename(pdf_path)}")
    print(f"{'#'*80}")

    try:
        text = extract_text_from_pdf(pdf_path)

        results = {
            'file': os.path.basename(pdf_path),
            'fixed_assets': None,
            'current_assets': None,
            'long_term_liabilities': None,
            'short_term_liabilities': None,
            'profit_from_sales': None
        }

        # Extract balance sheet data
        bs_data = extract_balance_sheet_data(text)
        results.update(bs_data)

        # Extract profit/loss data
        pl_data = extract_profit_loss_data(text)
        results.update(pl_data)

        return results

    except Exception as e:
        print(f"❌ ERROR: {str(e)}")
        return None

def main():
    """Test on multiple PDFs"""

    # Test on more files, skip banks
    skip_patterns = ['SBER', 'VTB', 'AVAN', 'BSPB']

    pdf_files = []
    for f in os.listdir(REP_DIR):
        if f.endswith('.pdf'):
            # Skip bank reports
            if not any(pattern in f for pattern in skip_patterns):
                pdf_files.append(f)

    # Take first 10 non-bank PDFs
    pdf_files = pdf_files[:10]

    print(f"Testing on {len(pdf_files)} PDFs (excluding banks)\n")

    all_results = []

    for pdf_file in pdf_files:
        pdf_path = os.path.join(REP_DIR, pdf_file)
        result = analyze_pdf(pdf_path)
        if result:
            all_results.append(result)

    # Summary
    print(f"\n\n{'#'*80}")
    print("# SUMMARY")
    print(f"{'#'*80}\n")

    successful = 0
    for result in all_results:
        has_data = any(result[k] is not None for k in result if k != 'file')
        if has_data:
            successful += 1

        print(f"\n{result['file']}:")
        print(f"  Основные средства:            {result['fixed_assets'] or 'NOT FOUND'}")
        print(f"  Оборотные активы:             {result['current_assets'] or 'NOT FOUND'}")
        print(f"  Долгосрочные обязательства:   {result['long_term_liabilities'] or 'NOT FOUND'}")
        print(f"  Краткосрочные обязательства:  {result['short_term_liabilities'] or 'NOT FOUND'}")
        print(f"  Прибыль от продаж:            {result['profit_from_sales'] or 'NOT FOUND'}")

    print(f"\n{'='*80}")
    print(f"Successfully extracted data from {successful}/{len(all_results)} files")
    print(f"{'='*80}\n")

if __name__ == "__main__":
    main()
