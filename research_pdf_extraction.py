#!/usr/bin/env python3
"""
Research script to extract financial data from PDF reports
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
        full_text += f"\n\n=== PAGE {page_num + 1} ===\n\n"
        full_text += page.get_text()

    doc.close()
    return full_text

def find_balance_sheet(text):
    """Find and extract balance sheet section"""
    # Common patterns for balance sheet
    patterns = [
        r"БУХГАЛТЕРСКИЙ БАЛАНС",
        r"Бухгалтерский баланс",
        r"АКТИВ.*?ПАССИВ",
        r"Форма.*?0710001"
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            # Extract text around the match (next 5000 chars)
            start = match.start()
            return text[start:start+5000]

    return None

def find_profit_loss(text):
    """Find and extract profit/loss statement section"""
    patterns = [
        r"ОТЧЕТ О ФИНАНСОВЫХ РЕЗУЛЬТАТАХ",
        r"Отчет о финансовых результатах",
        r"Форма.*?0710002"
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
        if match:
            start = match.start()
            return text[start:start+3000]

    return None

def extract_financial_data(pdf_path):
    """Extract key financial indicators"""

    print(f"\n{'='*80}")
    print(f"Analyzing: {os.path.basename(pdf_path)}")
    print(f"{'='*80}")

    text = extract_text_from_pdf(pdf_path)

    results = {
        'file': os.path.basename(pdf_path),
        'fixed_assets': None,
        'current_assets': None,
        'long_term_liabilities': None,
        'short_term_liabilities': None,
        'profit_from_sales': None
    }

    # Find balance sheet
    balance_sheet = find_balance_sheet(text)
    if balance_sheet:
        print("\n✅ FOUND: Бухгалтерский баланс")
        print("\nBalance Sheet excerpt:")
        print(balance_sheet[:1000])
        print("\n...")

        # Try to extract values
        # Основные средства (Fixed Assets)
        patterns = {
            'fixed_assets': [
                r'Основные средства.*?(\d[\d\s]+)',
                r'1150.*?(\d[\d\s]+)',
            ],
            'current_assets': [
                r'Оборотные активы.*?(\d[\d\s]+)',
                r'1200.*?(\d[\d\s]+)',
            ],
            'long_term_liabilities': [
                r'Долгосрочные обязательства.*?(\d[\d\s]+)',
                r'1400.*?(\d[\d\s]+)',
            ],
            'short_term_liabilities': [
                r'Краткосрочные обязательства.*?(\d[\d\s]+)',
                r'1500.*?(\d[\d\s]+)',
            ]
        }

        for key, pattern_list in patterns.items():
            for pattern in pattern_list:
                match = re.search(pattern, balance_sheet, re.IGNORECASE)
                if match:
                    value = match.group(1).replace(' ', '').replace('\xa0', '')
                    results[key] = value
                    print(f"\n✅ {key}: {value}")
                    break
    else:
        print("\n❌ NOT FOUND: Бухгалтерский баланс")

    # Find profit/loss statement
    profit_loss = find_profit_loss(text)
    if profit_loss:
        print("\n✅ FOUND: Отчет о финансовых результатах")
        print("\nProfit/Loss excerpt:")
        print(profit_loss[:800])
        print("\n...")

        # Прибыль от продаж
        patterns = [
            r'Прибыль.*?от продаж.*?(\d[\d\s]+)',
            r'2200.*?(\d[\d\s]+)',
        ]

        for pattern in patterns:
            match = re.search(pattern, profit_loss, re.IGNORECASE)
            if match:
                value = match.group(1).replace(' ', '').replace('\xa0', '')
                results['profit_from_sales'] = value
                print(f"\n✅ profit_from_sales: {value}")
                break
    else:
        print("\n❌ NOT FOUND: Отчет о финансовых результатах")

    return results

def main():
    """Test extraction on several PDFs"""

    # Get first 5 PDFs
    pdf_files = [f for f in os.listdir(REP_DIR) if f.endswith('.pdf')][:5]

    print(f"Testing extraction on {len(pdf_files)} PDF files:\n")

    all_results = []

    for pdf_file in pdf_files:
        pdf_path = os.path.join(REP_DIR, pdf_file)
        try:
            results = extract_financial_data(pdf_path)
            all_results.append(results)
        except Exception as e:
            print(f"\n❌ ERROR processing {pdf_file}: {str(e)}")

    # Summary
    print(f"\n\n{'='*80}")
    print("SUMMARY")
    print(f"{'='*80}\n")

    for result in all_results:
        print(f"\n{result['file']}:")
        print(f"  Fixed Assets: {result['fixed_assets']}")
        print(f"  Current Assets: {result['current_assets']}")
        print(f"  Long-term Liabilities: {result['long_term_liabilities']}")
        print(f"  Short-term Liabilities: {result['short_term_liabilities']}")
        print(f"  Profit from Sales: {result['profit_from_sales']}")

if __name__ == "__main__":
    main()
