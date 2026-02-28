#!/usr/bin/env python3
"""
Generates budget_tracker_YYYY.xlsx and CLAUDE.md from config.json.
Run: python generate_template.py
"""

import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

with open("config.json") as f:
    config = json.load(f)

YEAR = config.get("year", 2025)
CURRENCY = config.get("currency", "USD")
MONTHLY_CATS = [(c["name"], c["budget"]) for c in config["monthly_categories"]]
ONE_TIME = config.get("one_time_categories", {})
INCOME_SOURCES = config.get("income_sources", ["Salary", "Other Income"])
# Pad to 3 sources
while len(INCOME_SOURCES) < 3:
    INCOME_SOURCES.append(f"Other Income {len(INCOME_SOURCES)}")
INCOME_SOURCES = INCOME_SOURCES[:3]

MONTHS = ['January','February','March','April','May','June',
          'July','August','September','October','November','December']
ABBREVS = [m[:3] for m in MONTHS]

# Styles
HEADER_FILL = PatternFill('solid', fgColor='1B2A4A')
HEADER_FONT = Font(name='Arial', bold=True, color='FFFFFF', size=10)
CAT_FILL = PatternFill('solid', fgColor='E8EDF3')
CAT_FONT = Font(name='Arial', bold=True, color='1B2A4A', size=10)
INPUT_FONT = Font(name='Arial', color='0000FF', size=10)
FORMULA_FONT = Font(name='Arial', color='000000', size=10)
TITLE_FONT = Font(name='Arial', bold=True, color='1B2A4A', size=14)
SUB_FONT = Font(name='Arial', bold=True, color='1B2A4A', size=11)
TOTAL_FILL = PatternFill('solid', fgColor='D4E6F1')
TOTAL_FONT = Font(name='Arial', bold=True, color='1B2A4A', size=11)
INCOME_FILL = PatternFill('solid', fgColor='D5F5E3')
EXPENSE_FILL = PatternFill('solid', fgColor='FADBD8')
NET_FILL = PatternFill('solid', fgColor='FFF9C4')
ONETIME_FILL = PatternFill('solid', fgColor='E8DAEF')
BORDER = Border(
    bottom=Side(style='thin', color='B0BEC5'), top=Side(style='thin', color='B0BEC5'),
    left=Side(style='thin', color='B0BEC5'), right=Side(style='thin', color='B0BEC5'))
THICK = Border(
    bottom=Side(style='medium', color='1B2A4A'), top=Side(style='medium', color='1B2A4A'),
    left=Side(style='medium', color='1B2A4A'), right=Side(style='medium', color='1B2A4A'))
USD_FMT = '$#,##0.00'
CENTER = Alignment(horizontal='center', vertical='center')

def sty(cell, font=None, fill=None, align=None, border=None, fmt=None):
    if font: cell.font = font
    if fill: cell.fill = fill
    if align: cell.alignment = align
    if border: cell.border = border
    if fmt: cell.number_format = fmt

wb = Workbook()
MAX_ROW = 82

def get_onetime_cats(month_name):
    return [(c["name"], c["budget"]) for c in ONE_TIME.get(month_name, [])]

def create_month(wb, month_name, month_idx):
    ws = wb.create_sheet(title=month_name[:3])
    onetime = get_onetime_cats(month_name)
    all_cats = list(MONTHLY_CATS) + onetime

    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 26
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 30
    ws.column_dimensions['F'].width = 3
    ws.column_dimensions['G'].width = 36
    ws.column_dimensions['H'].width = 14
    ws.column_dimensions['I'].width = 14
    ws.column_dimensions['J'].width = 14
    ws.column_dimensions['K'].width = 12

    ws.merge_cells('B2:E2')
    ws['B2'] = f'{month_name} {YEAR} — Budget Tracker'
    ws['B2'].font = TITLE_FONT

    # Income
    ws['B4'] = 'INCOME'
    ws['B4'].font = SUB_FONT
    for c in range(2, 6): ws.cell(row=4, column=c).fill = INCOME_FILL
    for i, h in enumerate(['Source', 'Amount', 'Date', 'Notes']):
        sty(ws.cell(row=5, column=2+i, value=h), HEADER_FONT, HEADER_FILL, CENTER, BORDER)
    for i, src in enumerate(INCOME_SOURCES):
        row = 6 + i
        sty(ws.cell(row=row, column=2, value=src), CAT_FONT, CAT_FILL, border=BORDER)
        for c in range(3, 6):
            cell = ws.cell(row=row, column=c)
            sty(cell, INPUT_FONT, border=BORDER)
            if c == 3: cell.number_format = USD_FMT

    total_inc_row = 6 + len(INCOME_SOURCES)
    sty(ws.cell(row=total_inc_row, column=2, value='TOTAL INCOME'), TOTAL_FONT, TOTAL_FILL, border=THICK)
    sty(ws.cell(row=total_inc_row, column=3, value=f'=SUM(C6:C{total_inc_row-1})'), TOTAL_FONT, TOTAL_FILL, border=THICK, fmt=USD_FMT)
    for c in [4, 5]: sty(ws.cell(row=total_inc_row, column=c), fill=TOTAL_FILL, border=THICK)

    # Expense log
    log_header_row = total_inc_row + 2
    ws.cell(row=log_header_row, column=2, value='EXPENSE LOG').font = SUB_FONT
    for c in range(2, 6): ws.cell(row=log_header_row, column=c).fill = EXPENSE_FILL
    col_header_row = log_header_row + 1
    for i, h in enumerate(['Date', 'Category', 'Amount', 'Description']):
        sty(ws.cell(row=col_header_row, column=2+i, value=h), HEADER_FONT, HEADER_FILL, CENTER, BORDER)

    data_start = col_header_row + 1
    data_end = data_start + 69  # 70 rows
    for r in range(data_start, data_end + 1):
        for c in range(2, 6):
            cell = ws.cell(row=r, column=c)
            sty(cell, INPUT_FONT, border=BORDER)
            if c == 2: cell.number_format = 'MM/DD/YYYY'
            elif c == 4: cell.number_format = USD_FMT

    total_exp_row = data_end + 1
    sty(ws.cell(row=total_exp_row, column=2, value='TOTAL EXPENSES'), TOTAL_FONT, TOTAL_FILL, border=THICK)
    sty(ws.cell(row=total_exp_row, column=4, value=f'=SUM(D{data_start}:D{data_end})'), TOTAL_FONT, TOTAL_FILL, border=THICK, fmt=USD_FMT)
    for c in [3, 5]: sty(ws.cell(row=total_exp_row, column=c), fill=TOTAL_FILL, border=THICK)

    net_row = total_exp_row + 1
    net_font = Font(name='Arial', bold=True, color='1B2A4A', size=12)
    sty(ws.cell(row=net_row, column=2, value='NET (Income - Expenses)'), net_font, NET_FILL, border=THICK)
    sty(ws.cell(row=net_row, column=4, value=f'=C{total_inc_row}-D{total_exp_row}'), net_font, NET_FILL, border=THICK, fmt=USD_FMT)
    for c in [3, 5]: sty(ws.cell(row=net_row, column=c), fill=NET_FILL, border=THICK)

    # Budget vs Actual
    ws['G4'] = 'BUDGET vs ACTUAL'
    ws['G4'].font = SUB_FONT
    for i, h in enumerate(['Category', 'Budget', 'Spent', 'Remaining', '% Used']):
        sty(ws.cell(row=5, column=7+i, value=h), HEADER_FONT, HEADER_FILL, CENTER, BORDER)

    for i, (cat, budget) in enumerate(MONTHLY_CATS):
        row = 6 + i
        sty(ws.cell(row=row, column=7, value=cat), CAT_FONT, CAT_FILL, border=BORDER)
        sty(ws.cell(row=row, column=8, value=budget), INPUT_FONT, border=BORDER, fmt=USD_FMT)
        sty(ws.cell(row=row, column=9, value=f'=SUMIF(C{data_start}:C{data_end},G{row},D{data_start}:D{data_end})'), FORMULA_FONT, border=BORDER, fmt=USD_FMT)
        sty(ws.cell(row=row, column=10, value=f'=H{row}-I{row}'), FORMULA_FONT, border=BORDER, fmt=USD_FMT)
        sty(ws.cell(row=row, column=11, value=f'=IF(H{row}=0,0,I{row}/H{row})'), FORMULA_FONT, border=BORDER, fmt='0.0%')

    monthly_total_row = 6 + len(MONTHLY_CATS)
    sty(ws.cell(row=monthly_total_row, column=7, value='MONTHLY SUBTOTAL'), TOTAL_FONT, TOTAL_FILL, border=THICK)
    for ci, cl in [(8,'H'),(9,'I'),(10,'J')]:
        sty(ws.cell(row=monthly_total_row, column=ci, value=f'=SUM({cl}6:{cl}{monthly_total_row-1})'), TOTAL_FONT, TOTAL_FILL, border=THICK, fmt=USD_FMT)
    sty(ws.cell(row=monthly_total_row, column=11, value=f'=IF(H{monthly_total_row}=0,0,I{monthly_total_row}/H{monthly_total_row})'), TOTAL_FONT, TOTAL_FILL, border=THICK, fmt='0.0%')

    if onetime:
        ot_header = monthly_total_row + 2
        ws.cell(row=ot_header, column=7, value=f'ONE-TIME — {month_name} Only').font = SUB_FONT
        ws.cell(row=ot_header, column=7).fill = ONETIME_FILL
        for c in range(8, 12): ws.cell(row=ot_header, column=c).fill = ONETIME_FILL

        ot_start = ot_header + 1
        for i, (cat, budget) in enumerate(onetime):
            row = ot_start + i
            sty(ws.cell(row=row, column=7, value=cat), CAT_FONT, CAT_FILL, border=BORDER)
            sty(ws.cell(row=row, column=8, value=budget), INPUT_FONT, border=BORDER, fmt=USD_FMT)
            sty(ws.cell(row=row, column=9, value=f'=SUMIF(C{data_start}:C{data_end},G{row},D{data_start}:D{data_end})'), FORMULA_FONT, border=BORDER, fmt=USD_FMT)
            sty(ws.cell(row=row, column=10, value=f'=H{row}-I{row}'), FORMULA_FONT, border=BORDER, fmt=USD_FMT)
            sty(ws.cell(row=row, column=11, value=f'=IF(H{row}=0,0,I{row}/H{row})'), FORMULA_FONT, border=BORDER, fmt='0.0%')

        ot_total = ot_start + len(onetime)
        sty(ws.cell(row=ot_total, column=7, value='ONE-TIME SUBTOTAL'), TOTAL_FONT, ONETIME_FILL, border=THICK)
        for ci, cl in [(8,'H'),(9,'I'),(10,'J')]:
            sty(ws.cell(row=ot_total, column=ci, value=f'=SUM({cl}{ot_start}:{cl}{ot_total-1})'), TOTAL_FONT, ONETIME_FILL, border=THICK, fmt=USD_FMT)
        sty(ws.cell(row=ot_total, column=11), fill=ONETIME_FILL, border=THICK)

    ws.freeze_panes = f'B{data_start}'
    return {
        'total_inc_row': total_inc_row,
        'total_exp_row': total_exp_row,
        'data_start': data_start,
        'data_end': data_end,
        'monthly_total_row': monthly_total_row,
    }

# Create months
sheet_info = {}
for i, month in enumerate(MONTHS):
    info = create_month(wb, month, i+1)
    sheet_info[ABBREVS[i]] = info
del wb['Sheet']

# Annual Summary
ws = wb.create_sheet(title='Annual Summary', index=0)
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 30
for c in range(3, 15): ws.column_dimensions[get_column_letter(c)].width = 13
ws.column_dimensions[get_column_letter(15)].width = 15

ws.merge_cells('B2:N2')
ws['B2'] = f'{YEAR} Annual Budget Summary'
ws['B2'].font = Font(name='Arial', bold=True, color='1B2A4A', size=16)

sty(ws.cell(row=4, column=2), HEADER_FONT, HEADER_FILL, border=BORDER)
for i, m in enumerate(MONTHS):
    sty(ws.cell(row=4, column=3+i, value=m[:3]), HEADER_FONT, HEADER_FILL, CENTER, BORDER)
sty(ws.cell(row=4, column=15, value='TOTAL'), HEADER_FONT, HEADER_FILL, CENTER, BORDER)

# Income row
sty(ws.cell(row=5, column=2, value='Total Income'), Font(name='Arial', bold=True, color='27AE60', size=10), INCOME_FILL, border=BORDER)
for i, abbr in enumerate(ABBREVS):
    tir = sheet_info[abbr]['total_inc_row']
    sty(ws.cell(row=5, column=3+i, value=f"='{abbr}'!C{tir}"), FORMULA_FONT, INCOME_FILL, border=BORDER, fmt=USD_FMT)
sty(ws.cell(row=5, column=15, value='=SUM(C5:N5)'), TOTAL_FONT, INCOME_FILL, border=THICK, fmt=USD_FMT)

# Expenses row
sty(ws.cell(row=6, column=2, value='Total Expenses'), Font(name='Arial', bold=True, color='E74C3C', size=10), EXPENSE_FILL, border=BORDER)
for i, abbr in enumerate(ABBREVS):
    ter = sheet_info[abbr]['total_exp_row']
    sty(ws.cell(row=6, column=3+i, value=f"='{abbr}'!D{ter}"), FORMULA_FONT, EXPENSE_FILL, border=BORDER, fmt=USD_FMT)
sty(ws.cell(row=6, column=15, value='=SUM(C6:N6)'), TOTAL_FONT, EXPENSE_FILL, border=THICK, fmt=USD_FMT)

# Net row
sty(ws.cell(row=7, column=2, value='Net Savings'), Font(name='Arial', bold=True, color='1B2A4A', size=11), NET_FILL, border=THICK)
for i in range(12):
    cl = get_column_letter(3+i)
    sty(ws.cell(row=7, column=3+i, value=f'={cl}5-{cl}6'), Font(name='Arial', bold=True, size=10), NET_FILL, border=THICK, fmt=USD_FMT)
sty(ws.cell(row=7, column=15, value='=SUM(C7:N7)'), Font(name='Arial', bold=True, color='1B2A4A', size=12), NET_FILL, border=THICK, fmt=USD_FMT)

# Category breakdown
ws.merge_cells('B9:D9')
ws['B9'] = 'EXPENSES BY CATEGORY'
ws['B9'].font = SUB_FONT

sty(ws.cell(row=10, column=2, value='Category'), HEADER_FONT, HEADER_FILL, border=BORDER)
for i, m in enumerate(MONTHS):
    sty(ws.cell(row=10, column=3+i, value=m[:3]), HEADER_FONT, HEADER_FILL, CENTER, BORDER)
sty(ws.cell(row=10, column=15, value='TOTAL'), HEADER_FONT, HEADER_FILL, CENTER, BORDER)

for j, (cat, _) in enumerate(MONTHLY_CATS):
    row = 11 + j
    sty(ws.cell(row=row, column=2, value=cat), CAT_FONT, CAT_FILL, border=BORDER)
    for i, abbr in enumerate(ABBREVS):
        cat_row = 6 + j
        sty(ws.cell(row=row, column=3+i, value=f"='{abbr}'!I{cat_row}"), FORMULA_FONT, border=BORDER, fmt=USD_FMT)
    sty(ws.cell(row=row, column=15, value=f'=SUM(C{row}:N{row})'), TOTAL_FONT, border=THICK, fmt=USD_FMT)

total_row = 11 + len(MONTHLY_CATS)
sty(ws.cell(row=total_row, column=2, value='TOTAL'), TOTAL_FONT, TOTAL_FILL, border=THICK)
for col in range(3, 16):
    cl = get_column_letter(col)
    sty(ws.cell(row=total_row, column=col, value=f'=SUM({cl}11:{cl}{total_row-1})'), TOTAL_FONT, TOTAL_FILL, border=THICK, fmt=USD_FMT)

ws.freeze_panes = 'C5'

filename = f"budget_tracker_{YEAR}.xlsx"
wb.save(filename)
print(f"✅ Created {filename} with {len(MONTHLY_CATS)} categories")

# Generate CLAUDE.md
cat_table = "| Category | Budget | Keywords |\n|---|---|---|\n"
for c in config["monthly_categories"]:
    cat_table += f'| {c["name"]} | ${c["budget"]:,.2f} | {c.get("keywords", "")} |\n'

onetime_section = ""
if ONE_TIME:
    onetime_section = "\n### One-time categories (specific months only):\n"
    for month, cats in ONE_TIME.items():
        onetime_section += f"\n**{month}:**\n| Category | Budget |\n|---|---|\n"
        for c in cats:
            onetime_section += f'| {c["name"]} | ${c["budget"]:,.2f} |\n'

cat_names = [c["name"] for c in config["monthly_categories"]]
all_cat_names = list(cat_names)
for cats in ONE_TIME.values():
    all_cat_names += [c["name"] for c in cats]

claude_md = f"""# Budget Tracker Agent

You are a personal budget assistant. When the user tells you about expenses or income, you update their Excel budget tracker using `update_budget.py`.

## Categories

### Monthly (every month):
{cat_table}
{onetime_section}

## Workflow

1. Parse the user's message to extract: date, category, amount, description
2. Match to a category using the tables and keywords above
3. If unsure, ask: "I'm not sure where to put [item]. Should I add it to [suggested category], or would you like a different one?"
4. Run the command:
   - Expense: python update_budget.py add_expense <month> <MM/DD/YYYY> "<Category>" <amount> "<description>"
   - Income: python update_budget.py add_income <month> "<Source>" <amount> <MM/DD/YYYY> "<notes>"
5. Confirm with a short friendly message + remaining budget for that category

## Rules

- If no date given, use today's date
- If no month given, use the current month
- Category names must be EXACT (case-sensitive) for SUMIF to work
- When in doubt, ASK, don't guess
- If the expense doesn't fit any category, suggest the closest or offer "Extra"
- Be friendly! Warn when close to a budget limit

## Valid Category Names (must match exactly):
{chr(10).join(f'- {n}' for n in all_cat_names)}

## Income Sources:
{chr(10).join(f'- {s}' for s in INCOME_SOURCES)}

## Useful Commands

- Summary: python update_budget.py get_summary <month>
- List categories: python update_budget.py list_categories <month>
"""

with open("CLAUDE.md", "w") as f:
    f.write(claude_md)

print("✅ Created CLAUDE.md with agent instructions")
print(f"\n🚀 Ready! Run 'claude' to start your budget agent.")
