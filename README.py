# Messy Expense Cleanup & Report Automation

A beginner-friendly Python automation that takes messy CSV expense files, cleans and standardizes the data, removes duplicates, separates broken rows for review, and builds a visual HTML summary report you can open in any web browser.

## What It Does (End-to-End)
1. **Finds Data:** Looks inside the `input_data/` folder for any `.csv` files. (If none exist, it creates a realistic messy sample file automatically so you can test it right away.)
2. **Cleans & Standardizes:**
   - Fixes messy capitalization and extra spaces (e.g., `"  coffee shop "` → `"Coffee Shop"`).
   - Converts mixed date formats (`11/02/2026`, `Nov 03, 2026`, `2026/11/04`) into one standard format (`YYYY-MM-DD`).
   - Cleans currency symbols and text (e.g., `"$1,250.50 USD"` → `1250.50`).
3. **Deduplicates & Protects Data:**
   - Removes exact duplicate entries.
   - Moves rows with missing or unreadable values into `output/needs_review.csv` instead of crashing or silently deleting them.
4. **Generates Final Outputs:**
   - `output/cleaned_expenses.csv` — Clean, sorted spreadsheet ready for Excel or Google Sheets.
   - `output/needs_review.csv` — Any problem rows that need a human look.
   - `output/summary_report.html` — A formatted dashboard report with totals, category charts, and cleanup stats.

## Requirements
- **Python 3.8 or newer** (Download from [python.org](https://www.python.org/downloads/) if you don't have it).
- **No APIs and no `pip install` needed!** Everything uses Python's built-in standard library.

## How to Run It
1. Open your **Terminal** (Mac/Linux) or **Command Prompt / PowerShell** (Windows).
2. Navigate to the folder containing this script:
   ```bash
   cd path/to/expense_automation
