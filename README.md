# 💼 Expense Tracker CLI
**Syntecxhub Internship — Task 4, Project 2**

A command-line app to track income and expenses, with monthly summaries
and export to CSV, Excel, and charts.

---

## 🛠️ Setup

```bash
# Install dependencies
pip install -r requirements.txt

# Run the app
python expense_tracker.py --help
```

---

## 📋 Commands

### ➕ Add an entry
```bash
# Add an expense
python expense_tracker.py add expense Food 250 --note "Lunch"

# Add income
python expense_tracker.py add income Salary 50000 --note "June salary"

# Add with a specific date
python expense_tracker.py add expense Rent 12000 --date 2025-06-01
```

### 📄 List entries
```bash
# List all entries
python expense_tracker.py list

# Filter by month
python expense_tracker.py list --month 2025-06

# Filter by type
python expense_tracker.py list --type expense
```

### 📊 Monthly Summary
```bash
# Summary for current month
python expense_tracker.py summary

# Summary for a specific month
python expense_tracker.py summary --month 2025-06
```

### 🗑️ Delete an entry
```bash
python expense_tracker.py delete 3
```

### 📤 Export
```bash
# Export to CSV
python expense_tracker.py export csv

# Export to Excel (color-coded)
python expense_tracker.py export excel

# Export bar chart as PNG (requires matplotlib)
python expense_tracker.py export chart --month 2025-06

# Custom output filename
python expense_tracker.py export csv --output june_expenses.csv --month 2025-06
```

---

## 📁 Files
| File | Description |
|------|-------------|
| `expense_tracker.py` | Main CLI application |
| `expenses.db` | SQLite database (auto-created) |
| `expenses.csv` | CSV export output |
| `expenses.xlsx` | Excel export output |
| `chart_YYYY-MM.png` | Chart export output |

---

## 💡 Categories (examples)
- **Income:** Salary, Freelance, Investment, Gift
- **Expense:** Food, Rent, Transport, Shopping, Utilities, Health, Entertainment
