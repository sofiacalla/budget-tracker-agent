#!/usr/bin/env python3
"""
Budget Tracker Updater — called by Claude Code agent.
Reads categories from config.json.

Actions:
  add_expense <month> <date> <category> <amount> <description>
  add_income <month> <source> <amount> <date> <notes>
  list_categories <month>
  get_summary <month>
"""

import sys, json
from openpyxl import load_workbook

with open("config.json") as f:
    config = json.load(f)

YEAR = config.get("year", 2025)
EXCEL_FILE = f"budget_tracker_{YEAR}.xlsx"
MONTHLY_CATEGORIES = [c["name"] for c in config["monthly_categories"]]
ONE_TIME = config.get("one_time_categories", {})
INCOME_SOURCES = config.get("income_sources", ["Salary", "Other Income"])

MONTH_MAP = {
    "january": "Jan", "february": "Feb", "march": "Mar",
    "april": "Apr", "may": "May", "june": "Jun",
    "july": "Jul", "august": "Aug", "september": "Sep",
    "october": "Oct", "november": "Nov", "december": "Dec"
}

MONTH_FULL = {v: k.title() for k, v in MONTH_MAP.items()}

def get_sheet(wb, month):
    abbr = MONTH_MAP.get(month.lower())
    return wb[abbr] if abbr and abbr in wb.sheetnames else None

def get_valid_categories(month):
    cats = list(MONTHLY_CATEGORIES)
    full_name = month.title()
    if full_name in ONE_TIME:
        cats += [c["name"] for c in ONE_TIME[full_name]]
    return cats

def get_income_row_map():
    """Map income source names to row numbers (starting at row 6)."""
    row_map = {}
    for i, src in enumerate(INCOME_SOURCES[:3]):
        row_map[src.lower()] = 6 + i
    return row_map

def find_data_start(ws):
    """Find the first data row in the expense log by looking for 'Date' header."""
    for row in range(1, 30):
        if ws.cell(row=row, column=2).value == 'Date':
            return row + 1
    return 13  # fallback

def find_next_empty_row(ws, data_start):
    """Find next empty expense row."""
    for row in range(data_start, data_start + 70):
        if ws.cell(row=row, column=2).value is None and ws.cell(row=row, column=4).value is None:
            return row
    return None

def find_total_exp_row(ws, data_start):
    """Find the TOTAL EXPENSES row."""
    for row in range(data_start, data_start + 80):
        val = ws.cell(row=row, column=2).value
        if val and 'TOTAL EXPENSES' in str(val):
            return row
    return data_start + 70

def find_total_inc_row(ws):
    """Find the TOTAL INCOME row."""
    for row in range(1, 20):
        val = ws.cell(row=row, column=2).value
        if val and 'TOTAL INCOME' in str(val):
            return row
    return 9

def add_expense(month, date_str, category, amount, description):
    wb = load_workbook(EXCEL_FILE)
    ws = get_sheet(wb, month)
    if not ws:
        print(json.dumps({"error": f"Month '{month}' not found"})); return

    valid = get_valid_categories(month)
    if category not in valid:
        print(json.dumps({
            "error": f"Unknown category: '{category}'",
            "valid_categories": valid,
            "hint": "Category names are case-sensitive and must match EXACTLY for SUMIF"
        })); return

    data_start = find_data_start(ws)
    row = find_next_empty_row(ws, data_start)
    if not row:
        print(json.dumps({"error": "No empty rows left in expense log"})); return

    ws.cell(row=row, column=2, value=date_str)
    ws.cell(row=row, column=3, value=category)
    ws.cell(row=row, column=4, value=float(amount))
    ws.cell(row=row, column=5, value=description)
    wb.save(EXCEL_FILE)
    print(json.dumps({"success": True, "message": f"Added ${amount} for '{category}' on {date_str}", "row": row}))

def add_income(month, source, amount, date_str, notes):
    wb = load_workbook(EXCEL_FILE)
    ws = get_sheet(wb, month)
    if not ws:
        print(json.dumps({"error": f"Month '{month}' not found"})); return

    row_map = get_income_row_map()
    row = row_map.get(source.lower())
    if not row:
        print(json.dumps({
            "error": f"Unknown source: '{source}'",
            "valid_sources": INCOME_SOURCES
        })); return

    ws.cell(row=row, column=3, value=float(amount))
    ws.cell(row=row, column=4, value=date_str)
    ws.cell(row=row, column=5, value=notes)
    wb.save(EXCEL_FILE)
    print(json.dumps({"success": True, "message": f"Added ${amount} from '{source}' for {month}"}))

def list_categories(month):
    print(json.dumps({"categories": get_valid_categories(month)}))

def get_summary(month):
    wb = load_workbook(EXCEL_FILE, data_only=True)
    ws = get_sheet(wb, month)
    if not ws:
        print(json.dumps({"error": f"Month '{month}' not found"})); return

    total_inc_row = find_total_inc_row(ws)
    total_exp_row = find_total_exp_row(ws, find_data_start(ws))
    total_income = ws.cell(row=total_inc_row, column=3).value or 0
    total_expenses = ws.cell(row=total_exp_row, column=4).value or 0

    by_cat = {}
    for i, cat in enumerate(MONTHLY_CATEGORIES):
        val = ws.cell(row=6+i, column=9).value or 0
        budget = ws.cell(row=6+i, column=8).value or 0
        if val > 0 or budget > 0:
            by_cat[cat] = {"budget": budget, "spent": val, "remaining": budget - val}

    full_name = month.title()
    if full_name in ONE_TIME:
        ot_start = 6 + len(MONTHLY_CATEGORIES) + 3
        for i, c in enumerate(ONE_TIME[full_name]):
            val = ws.cell(row=ot_start+i, column=9).value or 0
            budget = ws.cell(row=ot_start+i, column=8).value or 0
            if val > 0 or budget > 0:
                by_cat[c["name"]] = {"budget": budget, "spent": val, "remaining": budget - val}

    print(json.dumps({
        "month": month,
        "total_income": total_income,
        "total_expenses": total_expenses,
        "net": total_income - total_expenses,
        "by_category": by_cat
    }))

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python update_budget.py <action> <args...>"); sys.exit(1)

    action = sys.argv[1]
    if action == "add_expense" and len(sys.argv) >= 7:
        add_expense(sys.argv[2], sys.argv[3], sys.argv[4], sys.argv[5], " ".join(sys.argv[6:]))
    elif action == "add_income" and len(sys.argv) >= 7:
        add_income(sys.argv[2], sys.argv[3], sys.argv[4], sys.argv[5], " ".join(sys.argv[6:]))
    elif action == "list_categories" and len(sys.argv) >= 3:
        list_categories(sys.argv[2])
    elif action == "get_summary" and len(sys.argv) >= 3:
        get_summary(sys.argv[2])
    else:
        print(json.dumps({"error": f"Unknown action or missing args: {action}"}))
