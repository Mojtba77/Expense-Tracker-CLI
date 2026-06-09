#!/usr/bin/env python3
"""
Expense Tracker CLI - Syntecxhub Internship Project 2
Track income and expenses with monthly summaries and exports.
"""

import csv
import sqlite3
import argparse
import os
from datetime import datetime, date
from typing import Optional


DB_FILE = "expenses.db"
CSV_FILE = "expenses.csv"


# ──────────────────────────────────────────────
# Database Setup
# ──────────────────────────────────────────────

def init_db():
    """Initialize SQLite database and create table if not exists."""
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS entries (
            id        INTEGER PRIMARY KEY AUTOINCREMENT,
            date      TEXT    NOT NULL,
            type      TEXT    NOT NULL CHECK(type IN ('income', 'expense')),
            category  TEXT    NOT NULL,
            amount    REAL    NOT NULL,
            note      TEXT
        )
    """)
    conn.commit()
    conn.close()


def get_connection():
    return sqlite3.connect(DB_FILE)


# ──────────────────────────────────────────────
# CRUD Operations
# ──────────────────────────────────────────────

def add_entry(entry_type: str, category: str, amount: float,
              note: str = "", entry_date: Optional[str] = None):
    """Add an income or expense entry."""
    if entry_date is None:
        entry_date = date.today().isoformat()

    # Validate date format
    try:
        datetime.strptime(entry_date, "%Y-%m-%d")
    except ValueError:
        print("❌ Invalid date format. Use YYYY-MM-DD.")
        return

    if amount <= 0:
        print("❌ Amount must be positive.")
        return

    conn = get_connection()
    conn.execute(
        "INSERT INTO entries (date, type, category, amount, note) VALUES (?, ?, ?, ?, ?)",
        (entry_date, entry_type, category, amount, note)
    )
    conn.commit()
    conn.close()
    print(f"✅ Added {entry_type}: {category} | ₹{amount:.2f} on {entry_date}")


def list_entries(month: Optional[str] = None, entry_type: Optional[str] = None):
    """List all entries, optionally filtered by month (YYYY-MM) or type."""
    conn = get_connection()
    query = "SELECT id, date, type, category, amount, note FROM entries WHERE 1=1"
    params = []

    if month:
        query += " AND strftime('%Y-%m', date) = ?"
        params.append(month)
    if entry_type:
        query += " AND type = ?"
        params.append(entry_type)

    query += " ORDER BY date DESC"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    if not rows:
        print("No entries found.")
        return

    print(f"\n{'ID':<5} {'Date':<12} {'Type':<10} {'Category':<15} {'Amount':>10}  Note")
    print("─" * 65)
    for row in rows:
        id_, d, t, cat, amt, note = row
        type_icon = "💰" if t == "income" else "💸"
        print(f"{id_:<5} {d:<12} {type_icon} {t:<8} {cat:<15} ₹{amt:>9.2f}  {note or ''}")
    print()


def delete_entry(entry_id: int):
    """Delete an entry by ID."""
    conn = get_connection()
    cursor = conn.execute("DELETE FROM entries WHERE id = ?", (entry_id,))
    conn.commit()
    conn.close()
    if cursor.rowcount:
        print(f"✅ Deleted entry ID {entry_id}.")
    else:
        print(f"❌ No entry found with ID {entry_id}.")


# ──────────────────────────────────────────────
# Summary
# ──────────────────────────────────────────────

def monthly_summary(month: Optional[str] = None):
    """Print monthly income/expense summary."""
    if month is None:
        month = date.today().strftime("%Y-%m")

    conn = get_connection()
    rows = conn.execute(
        """
        SELECT type, category, SUM(amount) as total
        FROM entries
        WHERE strftime('%Y-%m', date) = ?
        GROUP BY type, category
        ORDER BY type, total DESC
        """,
        (month,)
    ).fetchall()

    totals = conn.execute(
        """
        SELECT type, SUM(amount)
        FROM entries
        WHERE strftime('%Y-%m', date) = ?
        GROUP BY type
        """,
        (month,)
    ).fetchall()
    conn.close()

    total_map = {t: a for t, a in totals}
    income = total_map.get("income", 0)
    expense = total_map.get("expense", 0)
    balance = income - expense

    print(f"\n📅 Monthly Summary for {month}")
    print("═" * 45)

    current_type = None
    for row in rows:
        t, cat, total = row
        if t != current_type:
            label = "💰 INCOME" if t == "income" else "💸 EXPENSES"
            print(f"\n  {label}")
            print("  " + "─" * 35)
            current_type = t
        print(f"  {cat:<20} ₹{total:>10.2f}")

    print("\n" + "═" * 45)
    print(f"  {'Total Income':<20} ₹{income:>10.2f}")
    print(f"  {'Total Expenses':<20} ₹{expense:>10.2f}")
    print("  " + "─" * 35)
    balance_icon = "✅" if balance >= 0 else "⚠️ "
    print(f"  {balance_icon} {'Net Balance':<19} ₹{balance:>10.2f}")
    print()


# ──────────────────────────────────────────────
# Export
# ──────────────────────────────────────────────

def export_csv(output_file: str = CSV_FILE, month: Optional[str] = None):
    """Export entries to CSV file."""
    conn = get_connection()
    query = "SELECT id, date, type, category, amount, note FROM entries"
    params = []
    if month:
        query += " WHERE strftime('%Y-%m', date) = ?"
        params.append(month)
    query += " ORDER BY date"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    with open(output_file, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["ID", "Date", "Type", "Category", "Amount", "Note"])
        writer.writerows(rows)

    print(f"✅ Exported {len(rows)} entries to '{output_file}'")


def export_excel(output_file: str = "expenses.xlsx", month: Optional[str] = None):
    """Export entries to Excel file using openpyxl."""
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        print("❌ openpyxl not installed. Run: pip install openpyxl")
        return

    conn = get_connection()
    query = "SELECT id, date, type, category, amount, note FROM entries"
    params = []
    if month:
        query += " WHERE strftime('%Y-%m', date) = ?"
        params.append(month)
    query += " ORDER BY date"
    rows = conn.execute(query, params).fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Expenses"

    headers = ["ID", "Date", "Type", "Category", "Amount (₹)", "Note"]
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    income_fill = PatternFill("solid", fgColor="E2EFDA")
    expense_fill = PatternFill("solid", fgColor="FCE4D6")

    for row_idx, row in enumerate(rows, 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            fill = income_fill if row[2] == "income" else expense_fill
            cell.fill = fill

    # Auto column widths
    col_widths = [5, 12, 10, 18, 14, 25]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=col).column_letter].width = width

    wb.save(output_file)
    print(f"✅ Exported {len(rows)} entries to '{output_file}'")


# ──────────────────────────────────────────────
# Chart (optional)
# ──────────────────────────────────────────────

def export_chart(month: Optional[str] = None):
    """Export a bar chart of expenses by category using matplotlib."""
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        print("❌ matplotlib not installed. Run: pip install matplotlib")
        return

    if month is None:
        month = date.today().strftime("%Y-%m")

    conn = get_connection()
    rows = conn.execute(
        """
        SELECT category, SUM(amount)
        FROM entries
        WHERE strftime('%Y-%m', date) = ? AND type = 'expense'
        GROUP BY category
        ORDER BY SUM(amount) DESC
        """,
        (month,)
    ).fetchall()
    conn.close()

    if not rows:
        print(f"No expense data for {month}.")
        return

    categories = [r[0] for r in rows]
    amounts = [r[1] for r in rows]

    fig, ax = plt.subplots(figsize=(10, 6))
    bars = ax.bar(categories, amounts, color="#E74C3C", edgecolor="white", linewidth=0.8)
    ax.set_title(f"Expenses by Category — {month}", fontsize=16, fontweight="bold")
    ax.set_xlabel("Category", fontsize=12)
    ax.set_ylabel("Amount (₹)", fontsize=12)

    for bar, amt in zip(bars, amounts):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.5,
                f"₹{amt:.0f}", ha="center", va="bottom", fontsize=10)

    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()

    filename = f"chart_{month}.png"
    plt.savefig(filename, dpi=150)
    plt.close()
    print(f"✅ Chart saved to '{filename}'")


# ──────────────────────────────────────────────
# CLI Argument Parser
# ──────────────────────────────────────────────

def build_parser():
    parser = argparse.ArgumentParser(
        prog="expense_tracker",
        description="💼 Expense Tracker CLI — Syntecxhub Internship Task 4 / Project 2"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    # ── add ──
    add_p = subparsers.add_parser("add", help="Add an income or expense entry")
    add_p.add_argument("type", choices=["income", "expense"], help="Entry type")
    add_p.add_argument("category", help="Category (e.g. Food, Salary, Rent)")
    add_p.add_argument("amount", type=float, help="Amount (positive number)")
    add_p.add_argument("--note", default="", help="Optional note")
    add_p.add_argument("--date", dest="entry_date", default=None,
                       help="Date in YYYY-MM-DD format (default: today)")

    # ── list ──
    list_p = subparsers.add_parser("list", help="List entries")
    list_p.add_argument("--month", default=None, help="Filter by month YYYY-MM")
    list_p.add_argument("--type", dest="entry_type", choices=["income", "expense"],
                        default=None, help="Filter by type")

    # ── delete ──
    del_p = subparsers.add_parser("delete", help="Delete an entry by ID")
    del_p.add_argument("id", type=int, help="Entry ID to delete")

    # ── summary ──
    sum_p = subparsers.add_parser("summary", help="Monthly summary")
    sum_p.add_argument("--month", default=None, help="Month YYYY-MM (default: current month)")

    # ── export ──
    exp_p = subparsers.add_parser("export", help="Export entries")
    exp_p.add_argument("format", choices=["csv", "excel", "chart"], help="Export format")
    exp_p.add_argument("--month", default=None, help="Filter by month YYYY-MM")
    exp_p.add_argument("--output", default=None, help="Output filename")

    return parser


def main():
    init_db()
    parser = build_parser()
    args = parser.parse_args()

    if args.command == "add":
        add_entry(args.type, args.category, args.amount,
                  note=args.note, entry_date=args.entry_date)

    elif args.command == "list":
        list_entries(month=args.month, entry_type=args.entry_type)

    elif args.command == "delete":
        delete_entry(args.id)

    elif args.command == "summary":
        monthly_summary(month=args.month)

    elif args.command == "export":
        if args.format == "csv":
            out = args.output or "expenses.csv"
            export_csv(output_file=out, month=args.month)
        elif args.format == "excel":
            out = args.output or "expenses.xlsx"
            export_excel(output_file=out, month=args.month)
        elif args.format == "chart":
            export_chart(month=args.month)


if __name__ == "__main__":
    main()
