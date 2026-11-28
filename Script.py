"""
Messy Expense Cleanup & Report Generator
----------------------------------------
An end-to-end automation using only Python's built-in standard library.
No APIs or external packages required.
"""

import csv
import html
import math
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

# ---------------------------------------------------------
# 1. SETUP FOLDERS & SAMPLE DATA
# ---------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input_data"
OUTPUT_DIR = BASE_DIR / "output"
DATE_FORMATS = [
    "%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%m-%d-%Y",
    "%d-%m-%Y", "%d/%m/%Y", "%b %d, %Y", "%B %d, %Y", "%b %d %Y",
]

def create_sample_data_if_empty(input_dir: Path) -> list[Path]:
    """Create a realistic messy CSV if the input folder has no CSV files yet."""
    input_dir.mkdir(parents=True, exist_ok=True)
    csv_files = sorted(input_dir.glob("*.csv"))
    if not csv_files:
        sample_file = input_dir / "sample_messy_expenses.csv"
        sample_rows = [
            ["Date ", " Merchant", "Category", " Amount ", "Notes"],
            ["2026-11-01", "  starbucks coffee ", "food & dining", "$6.75", "Morning latte"],
            ["11/02/2026", "AMAZON.COM", "OFFICE SUPPLIES", "45.99 USD", "Printer paper & pens"],
            ["Nov 03, 2026", "uber eats", "Food & Dining", "$28.40", "Team lunch"],
            ["2026/11/03", "  Uber Eats  ", "food & dining", "28.40", "Team lunch (duplicate)"],
            ["11-05-2026", "delta airlines", "travel", "$1,240.00", "Client conference flight"],
            ["2026-11-06", "city electric co", "UTILITIES", "132.15", "Monthly bill"],
            ["November 08, 2026", "Barnes & Noble", "office supplies", "$34.50", "Reference book"],
            ["2026-11-10", "adobe creative cloud", "software", "54.99", "Monthly subscription"],
            ["not-a-date", "Unknown Vendor", "misc", "$19.99", "Broken date example"],
            ["2026-11-12", "Local Hardware", "Maintenance", "TBD", "Missing amount example"],
            ["2026-11-14", "  BLUE BOTTLE COFFEE", "Food & Dining", "$5.50", ""],
            ["15/11/2026", "Zoom Video", "Software", "$15.99", "Video conferencing"],
        ]
        with sample_file.open("w", newline="", encoding="utf-8") as file:
            csv.writer(file).writerows(sample_rows)
        print(f"No CSVs found. Created sample messy file: {sample_file.name}")
        csv_files = [sample_file]
    return csv_files

# ---------------------------------------------------------
# 2. DATA CLEANING HELPER FUNCTIONS
# ---------------------------------------------------------
def clean_date(raw_value: str) -> str | None:
    """Try multiple date formats and return 'YYYY-MM-DD', or None if invalid."""
    text = raw_value.strip()
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None

def clean_amount(raw_value: str) -> float | None:
    """Turn strings like '$1,240.00 USD' or '(45.00)' into a clean float."""
    text = raw_value.strip()
    if not text:
        return None
    # Handle accounting-style negative numbers like "(45.00)"
    is_negative = text.startswith("(") and text.endswith(")")
    # Keep only digits, decimal points, and minus signs
    cleaned = re.sub(r"[^\d.-]", "", text)
    if not cleaned or cleaned in {"-", "."}:
        return None
    try:
        value = float(cleaned)
    except ValueError:
        return None
    if not math.isfinite(value):
        return None
    if is_negative and value > 0:
        value = -value
    return round(value, 2)

def clean_text(raw_value: str, fallback: str = "Uncategorized") -> str:
    """Remove extra spaces and convert text to clean Title Case."""
    collapsed = " ".join(raw_value.split())
    return collapsed.title() if collapsed else fallback

# ---------------------------------------------------------
# 3. MAIN PROCESSING PIPELINE
# ---------------------------------------------------------
def process_files(csv_files: list[Path]) -> tuple[list[dict], list[dict], dict]:
    """Read all CSVs, clean valid rows, remove duplicates, and quarantine errors."""
    cleaned_rows, review_rows = [], []
    seen_records = set()
    stats = {
        "files_processed": len(csv_files),
        "total_rows_read": 0,
        "valid_rows": 0,
        "duplicates_removed": 0,
        "flagged_for_review": 0,
    }
    for file_path in csv_files:
        # utf-8-sig automatically handles files saved with Excel's BOM header
        with file_path.open("r", newline="", encoding="utf-8-sig") as file:
            for row_number, raw_row in enumerate(csv.DictReader(file), start=2):
                stats["total_rows_read"] += 1
                # Normalize column names (strip whitespace and lowercase)
                row = {
                    k.strip().lower(): (v or "").strip()
                    for k, v in raw_row.items() if k is not None
                }
                # Skip completely blank lines
                if not any(row.values()):
                    continue
                parsed_date = clean_date(row.get("date", ""))
                parsed_amount = clean_amount(row.get("amount", ""))
                merchant = clean_text(row.get("merchant", ""), fallback="Unknown Merchant")
                category = clean_text(row.get("category", ""), fallback="Uncategorized")
                notes = " ".join(row.get("notes", "").split())
                # Check for problems that require human review
                issues = []
                if parsed_date is None:
                    issues.append("Invalid or missing date")
                if parsed_amount is None:
                    issues.append("Invalid or missing amount")
                if issues:
                    stats["flagged_for_review"] += 1
                    review_rows.append({
                        "source_file": file_path.name,
                        "original_row": row_number,
                        "issue": "; ".join(issues),
                        "raw_date": row.get("date", ""),
                        "raw_merchant": row.get("merchant", ""),
                        "raw_category": row.get("category", ""),
                        "raw_amount": row.get("amount", ""),
                        "raw_notes": row.get("notes", ""),
                    })
                    continue
                # Check for duplicates using core fields
                dedup_key = (parsed_date, merchant.lower(), category.lower(), parsed_amount)
                if dedup_key in seen_records:
                    stats["duplicates_removed"] += 1
                    continue
                seen_records.add(dedup_key)
                stats["valid_rows"] += 1
                cleaned_rows.append({
                    "date": parsed_date,
                    "merchant": merchant,
                    "category": category,
                    "amount": parsed_amount,
                    "notes": notes,
                    "source_file": file_path.name,
                })
    # Sort cleaned rows chronologically by date, then merchant
    cleaned_rows.sort(key=lambda item: (item["date"], item["merchant"]))
    return cleaned_rows, review_rows, stats

# ---------------------------------------------------------
# 4. SAVE CLEANED CSVs & BUILD HTML REPORT
# ---------------------------------------------------------
def save_csv(rows: list[dict], fieldnames: list[str], output_path: Path) -> None:
    """Write a list of dictionaries to a clean CSV file."""
    with output_path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

def generate_html_report(
    cleaned_rows: list[dict],
    review_rows: list[dict],
    stats: dict,
    output_path: Path,
) -> None:
    """Create a standalone, browser-ready HTML dashboard report."""
    total_spend = sum(r["amount"] for r in cleaned_rows)
    tx_count = len(cleaned_rows)
    avg_spend = (total_spend / tx_count) if tx_count > 0 else 0.0
    # Group spending by category
    category_totals = defaultdict(float)
    for r in cleaned_rows:
        category_totals[r["category"]] += r["amount"]
    sorted_categories = sorted(category_totals.items(), key=lambda item: item[1], reverse=True)
    top_category = sorted_categories[0][0] if sorted_categories else "N/A"
    max_category_val = max((val for _, val in sorted_categories), default=1.0) or 1.0
    # Build visual category bars
    category_bars_html = ""
    for cat, val in sorted_categories:
        pct_of_total = (val / total_spend * 100) if total_spend > 0 else 0
        bar_width = max(4, min(100, (val / max_category_val) * 100))
        category_bars_html += f"""
        <div class="bar-row">
            <div class="bar-label">{html.escape(cat)}</div>
            <div class="bar-track"><div class="bar-fill" style="width: {bar_width:.1f}%;"></div></div>
            <div class="bar-value">${val:,.2f} ({pct_of_total:.1f}%)</div>
        </div>"""
    if not category_bars_html:
        category_bars_html = "<p class='muted'>No valid expense data to chart.</p>"
    # Build cleaned transactions table rows
    tx_rows_html = ""
    for r in cleaned_rows:
        tx_rows_html += f"""
        <tr>
            <td>{html.escape(r['date'])}</td>
            <td>{html.escape(r['merchant'])}</td>
            <td><span class="badge">{html.escape(r['category'])}</span></td>
            <td class="num">${r['amount']:,.2f}</td>
            <td>{html.escape(r['notes'])}</td>
        </tr>"""
    # Build flagged rows section (if any issues were found)
    review_section_html = ""
    if review_rows:
        review_items = ""
        for r in review_rows:
            review_items += f"""
            <tr>
                <td>{html.escape(r['source_file'])} (Row {r['original_row']})</td>
                <td class="issue">{html.escape(r['issue'])}</td>
                <td>{html.escape(r['raw_date'])}</td>
                <td>{html.escape(r['raw_merchant'])}</td>
                <td>{html.escape(r['raw_amount'])}</td>
            </tr>"""
        review_section_html = f"""
        <div class="card">
            <h2>Rows Flagged for Human Review ({len(review_rows)})</h2>
            <p class="muted">These rows were saved to <code>output/needs_review.csv</code> so no data was lost.</p>
            <table>
                <thead><tr><th>Location</th><th>Problem Detected</th><th>Raw Date</th><th>Raw Merchant</th><th>Raw Amount</th></tr></thead>
                <tbody>{review_items}</tbody>
            </table>
        </div>"""
    generated_time = datetime.now().strftime("%B %d, %Y at %I:%M %p")
    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Automated Expense Summary Report</title>
    <style>
        body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #f4f6f9; color: #1f2937; margin: 0; padding: 32px 20px; line-height: 1.5; }}
        .container {{ max-width: 980px; margin: 0 auto; }}
        header {{ margin-bottom: 24px; }}
        h1 {{ margin: 0 0 6px 0; font-size: 28px; }}
        h2 {{ margin-top: 0; font-size: 18px; margin-bottom: 14px; }}
        .muted {{ color: #6b7280; font-size: 14px; margin-top: 0; }}
        .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 24px; }}
        .kpi-card {{ background: #fff; border-radius: 10px; padding: 18px 20px; box-shadow: 0 1px 4px rgba(0,0,0,0.06); }}
        .kpi-label {{ font-size: 13px; color: #6b7280; text-transform: uppercase; letter-spacing: 0.04em; }}
        .kpi-value {{ font-size: 24px; font-weight: 700; margin-top: 6px; color: #111827; }}
        .card {{ background: #fff; border-radius: 10px; padding: 22px; margin-bottom: 24px; box-shadow: 0 1px 4px rgba(0,0,0,0.06); }}
        .bar-row {{ display: grid; grid-template-columns: 160px 1fr 160px; align-items: center; gap: 12px; margin-bottom: 10px; font-size: 14px; }}
        .bar-track {{ background: #e5e7eb; border-radius: 999px; height: 12px; overflow: hidden; }}
        .bar-fill {{ background: #2563eb; height: 100%; border-radius: 999px; }}
        .bar-value {{ text-align: right; font-weight: 600; }}
        table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
        th, td {{ text-align: left; padding: 10px 12px; border-bottom: 1px solid #e5e7eb; }}
        th {{ background: #f9fafb; font-weight: 600; color: #374151; }}
        td.num, th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
        .badge {{ background: #eff6ff; color: #1d4ed8; padding: 3px 9px; border-radius: 999px; font-size: 12px; font-weight: 600; }}
        .issue {{ color: #b91c1c; font-weight: 600; }}
        .pill-row {{ display: flex; flex-wrap: wrap; gap: 12px; font-size: 14px; }}
        .stat-pill {{ background: #f3f4f6; padding: 8px 14px; border-radius: 8px; }}
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>Expense Cleanup & Summary Report</h1>
            <p class="muted">Generated automatically on {html.escape(generated_time)} (Offline / Local Python Script)</p>
        </header>
        <div class="kpi-grid">
            <div class="kpi-card"><div class="kpi-label">Total Cleaned Spend</div><div class="kpi-value">${total_spend:,.2f}</div></div>
            <div class="kpi-card"><div class="kpi-label">Valid Transactions</div><div class="kpi-value">{tx_count}</div></div>
            <div class="kpi-card"><div class="kpi-label">Average Expense</div><div class="kpi-value">${avg_spend:,.2f}</div></div>
            <div class="kpi-card"><div class="kpi-label">Top Category</div><div class="kpi-value">{html.escape(top_category)}</div></div>
        </div>
        <div class="card">
            <h2>Data Cleanup Summary</h2>
            <div class="pill-row">
                <div class="stat-pill">Files Processed: <strong>{stats['files_processed']}</strong></div>
                <div class="stat-pill">Total Rows Read: <strong>{stats['total_rows_read']}</strong></div>
                <div class="stat-pill">Clean Rows Saved: <strong>{stats['valid_rows']}</strong></div>
                <div class="stat-pill">Duplicates Removed: <strong>{stats['duplicates_removed']}</strong></div>
                <div class="stat-pill">Flagged for Review: <strong>{stats['flagged_for_review']}</strong></div>
            </div>
        </div>
        <div class="card"><h2>Spending by Category</h2>{category_bars_html}</div>
        {review_section_html}
        <div class="card">
            <h2>Cleaned Transactions ({tx_count})</h2>
            <table>
                <thead><tr><th>Date</th><th>Merchant</th><th>Category</th><th class="num">Amount</th><th>Notes</th></tr></thead>
                <tbody>{tx_rows_html if tx_rows_html else '<tr><td colspan="5" class="muted">No valid transactions found.</td></tr>'}</tbody>
            </table>
        </div>
    </div>
</body>
</html>"""
    output_path.write_text(html_content, encoding="utf-8")

# ---------------------------------------------------------
# 5. RUN THE AUTOMATION
# ---------------------------------------------------------
def main() -> None:
    print("Starting Expense Cleanup & Report Automation...")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    # Step 1: Gather input CSV files (or create sample data on first run)
    csv_files = create_sample_data_if_empty(INPUT_DIR)
    # Step 2: Clean, deduplicate, and validate all rows
    cleaned_rows, review_rows, stats = process_files(csv_files)
    # Step 3: Save cleaned CSV
    cleaned_csv_path = OUTPUT_DIR / "cleaned_expenses.csv"
    save_csv(cleaned_rows, ["date", "merchant", "category", "amount", "notes", "source_file"], cleaned_csv_path)
    # Step 4: Save problem rows (if any exist)
    review_csv_path = OUTPUT_DIR / "needs_review.csv"
    if review_rows:
        save_csv(
            review_rows,
            ["source_file", "original_row", "issue", "raw_date", "raw_merchant", "raw_category", "raw_amount", "raw_notes"],
            review_csv_path,
        )
    # Step 5: Generate HTML report
    report_path = OUTPUT_DIR / "summary_report.html"
    generate_html_report(cleaned_rows, review_rows, stats, report_path)
    # Step 6: Print friendly summary in the terminal
    print("\n--- Done! Summary ---")
    print(f"Files processed   : {stats['files_processed']}")
    print(f"Clean rows saved  : {stats['valid_rows']} -> {cleaned_csv_path}")
    print(f"Duplicates removed: {stats['duplicates_removed']}")
    print(f"Flagged for review: {stats['flagged_for_review']}" + (f" -> {review_csv_path}" if review_rows else ""))
    print(f"Visual report     : {report_path}")
    print("\nTip: Double-click 'output/summary_report.html' to view your report in a browser!")

if __name__ == "__main__":
    main()
