#!/usr/bin/env python3
"""
Diagnose why some PDFs fail to open
"""

import fitz
import os

REP_DIR = "./rep"

# Test first few error PDFs
error_pdfs = ['APRI', 'ARPO', 'ARPOP', 'ASSB', 'BAZA']

for secid in error_pdfs:
    pdf_path = os.path.join(REP_DIR, f"{secid}.pdf")
    print(f"\n{'='*60}")
    print(f"Testing: {secid}")
    print(f"{'='*60}")

    if not os.path.exists(pdf_path):
        print(f"  ❌ File not found")
        continue

    print(f"  File size: {os.path.getsize(pdf_path) / 1024 / 1024:.1f} MB")

    try:
        doc = fitz.open(pdf_path)
        print(f"  ✅ Opened successfully")
        print(f"  Pages: {len(doc)}")

        # Try to extract text from first few pages
        text = ""
        for page_num in range(min(3, len(doc))):
            text += doc[page_num].get_text()

        print(f"  Text length (first 3 pages): {len(text)}")
        print(f"  Is scanned: {len(text) < 50}")

        doc.close()

    except Exception as e:
        print(f"  ❌ ERROR: {type(e).__name__}: {str(e)}")
