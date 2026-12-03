#!/usr/bin/env python3
"""
Test extraction on GAZP to verify correct values
"""

import sys
sys.path.insert(0, '.')

from extract_financial_data_ocr import extract_financial_data

# Test on GAZP (should get correct large numbers, not codes)
print("Testing GAZP:")
result = extract_financial_data('./rep/GAZP.pdf', use_ocr=False)
print(f"\nResult:")
for key, value in result.items():
    print(f"  {key}: {value}")

print("\n\nExpected (from v1):")
print("  fixed_assets: 14718905656")
print("  current_assets: 2396341798")
print("  long_term_liabilities: 6386347532")
print("  short_term_liabilities: 2917757718")
print("  profit_from_sales: 127437867")
