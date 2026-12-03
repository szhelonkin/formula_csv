#!/usr/bin/env python3
"""
Test OCR fix on a few scanned PDFs
"""

import sys
sys.path.insert(0, '.')

from extract_financial_data_ocr import extract_financial_data

# Test on one scanned PDF (was showing as error before)
print("Testing APRI (scanned PDF):")
result = extract_financial_data('./rep/APRI.pdf', use_ocr=True)
print(f"Result: {result}")
