#!/bin/bash
# Helper script to activate virtual environment
# Usage: source activate_env.sh

if [ -f "./venv/bin/activate" ]; then
    source ./venv/bin/activate
    echo "✅ Virtual environment activated!"
    echo ""
    echo "You can now run:"
    echo "  python download_reports.py"
    echo "  python check_status.py"
    echo "  python retry_errors.py"
    echo ""
    echo "Or use the management script without activation:"
    echo "  ./manage.sh stats"
    echo "  ./manage.sh status"
    echo "  ./manage.sh retry"
    echo ""
else
    echo "❌ Virtual environment not found!"
    echo "Please run: python3 -m venv venv"
fi
