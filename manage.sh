#!/bin/bash
# Management script for RSBU reports downloader

VENV_PYTHON="./venv/bin/python"

case "$1" in
    status)
        echo "Checking download status..."
        $VENV_PYTHON check_status.py
        ;;

    retry)
        echo "Retrying companies with errors..."
        $VENV_PYTHON retry_errors.py
        ;;

    download)
        echo "Starting full download..."
        $VENV_PYTHON download_reports.py
        ;;

    extract)
        echo "Extracting reports from ZIP/7z/RAR archives..."
        $VENV_PYTHON extract_reports_v2.py
        ;;

    parse)
        echo "Parsing financial data from PDF reports..."
        $VENV_PYTHON extract_financial_data_ocr.py
        ;;

    update)
        echo "Smart update of final_table.xlsx with new data..."
        $VENV_PYTHON update_table_smart.py
        ;;

    create-table)
        echo "Creating final table from all data sources..."
        $VENV_PYTHON create_final_table.py
        ;;

    colorize)
        echo "Applying color formatting to final_table.xlsx..."
        $VENV_PYTHON colorize_table.py
        ;;

    stats)
        echo "Quick statistics:"
        echo "===================="
        total=$(wc -l < download_log.csv)
        total=$((total - 1))  # Exclude header
        success=$(grep -c ",success," download_log.csv)
        not_found=$(grep -c ",not_found," download_log.csv)
        company_not_found=$(grep -c ",company_not_found," download_log.csv 2>/dev/null || echo "0")
        errors=$(grep -c ",error," download_log.csv)
        files=$(ls raw/ 2>/dev/null | wc -l)

        echo "Total processed: $total"
        echo "✅ Downloaded: $success"
        echo "❌ No report: $not_found"
        echo "🔍 Company not found: $company_not_found"
        echo "⚠️  Errors: $errors"
        echo "📁 Files in raw/: $files"
        ;;

    help|*)
        echo "RSBU Reports Downloader - Management Script"
        echo ""
        echo "Usage: ./manage.sh [command]"
        echo ""
        echo "Commands:"
        echo "  status       - Show detailed download status and generate reports"
        echo "  retry        - Retry downloading companies with errors"
        echo "  download     - Run full download process"
        echo "  extract      - Extract PDF reports from ZIP/7z/RAR archives to /rep folder"
        echo "  parse        - Parse financial data from PDF reports (with OCR)"
        echo "  create-table - Create initial final_table.csv from all data"
        echo "  update       - Smart update of final_table.xlsx (preserves manual edits)"
        echo "  colorize     - Apply color formatting to final_table.xlsx"
        echo "  stats        - Show quick statistics"
        echo "  help         - Show this help message"
        echo ""
        echo "Examples:"
        echo "  ./manage.sh status         # Check current status"
        echo "  ./manage.sh stats          # Quick stats"
        echo "  ./manage.sh retry          # Retry failed downloads"
        echo "  ./manage.sh extract        # Extract PDFs from archives"
        echo "  ./manage.sh parse          # Parse financial data with OCR"
        echo "  ./manage.sh create-table   # Create initial table"
        echo "  ./manage.sh update         # Smart update Excel table"
        echo "  ./manage.sh colorize       # Color format Excel table"
        echo ""
        echo "Workflow for updates:"
        echo "  1. ./manage.sh download    # Download new reports"
        echo "  2. ./manage.sh extract     # Extract PDFs"
        echo "  3. ./manage.sh parse       # Parse financial data"
        echo "  4. ./manage.sh update      # Update your Excel table"
        echo "  5. ./manage.sh colorize    # Apply color formatting"
        ;;
esac
