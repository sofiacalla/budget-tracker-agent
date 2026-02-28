# 💰 Budget Tracker Agent

A conversational budget assistant powered by [Claude Code](https://docs.anthropic.com/en/docs/claude-code/overview). Chat naturally to track expenses and income — Claude updates your Excel spreadsheet automatically.

```
You: spent $45 at Trader Joe's and $8 on Uber
Claude: ✅ $45.00 → Groceries "Trader Joe's" — $155 left
        ✅ $8.00 → Transportation "Uber" — $192 left
```

## Features

- **Natural language input** — just type how you normally talk
- **Auto-categorization** — Claude matches expenses to your categories
- **Budget tracking** — see remaining budget per category in real time
- **Smart prompts** — if Claude isn't sure where to put something, it asks you
- **Monthly summaries** — ask "how am I doing this month?" anytime
- **12-month Excel template** — with annual summary dashboard, Budget vs Actual tracking, and SUMIF formulas

## Prerequisites

- [Claude Code](https://docs.anthropic.com/en/docs/claude-code/overview) installed (requires a Pro, Max, Teams, or Enterprise plan)
- [Python 3.8+](https://python.org) installed (check "Add to PATH" during install)
- [Git for Windows](https://git-scm.com/download/win) (Windows only)

## Quick Start

### 1. Clone this repo

```bash
git clone https://github.com/YOUR_USERNAME/budget-tracker-agent.git
cd budget-tracker-agent
```

### 2. Install dependencies

```bash
pip install openpyxl
```

### 3. Customize your categories

Open `config.json` and edit your categories and budgets:

```json
{
  "currency": "USD",
  "monthly_categories": [
    { "name": "Groceries", "budget": 400 },
    { "name": "Transportation", "budget": 200 },
    { "name": "Dining Out", "budget": 150 },
    { "name": "Subscriptions", "budget": 50 },
    { "name": "Health", "budget": 100 },
    { "name": "Entertainment", "budget": 100 },
    { "name": "Personal Care", "budget": 75 },
    { "name": "Extra", "budget": 200 }
  ],
  "income_sources": ["Salary", "Freelance", "Other Income"]
}
```

### 4. Generate your Excel template

```bash
python generate_template.py
```

This creates `budget_tracker_2025.xlsx` with your custom categories.

### 5. Launch the agent

```bash
claude
```

Start chatting!

## Usage

### Adding expenses
```
spent $45 on groceries at Whole Foods
$8.50 uber to work
paid $15 for Netflix subscription
$200 rent deposit
```

### Adding income
```
got paid $3000 salary today
received $500 freelance payment
```

### Checking your budget
```
how am I doing this month?
how much have I spent on groceries?
show me my February summary
what's my biggest expense this month?
```

### When Claude doesn't recognize a category
```
Claude: I'm not sure where to put "guitar strings."
        Should I add it to Entertainment ($100 budget)?
        Or would you like a different category?
You: yeah entertainment works
```

## Project Structure

```
budget-tracker-agent/
├── README.md                    ← You're here
├── CLAUDE.md                    ← Agent instructions (auto-generated)
├── config.json                  ← Your categories & budgets (edit this!)
├── generate_template.py         ← Generates Excel + CLAUDE.md from config
├── update_budget.py             ← Script that modifies the Excel file
└── budget_tracker_2025.xlsx     ← Your budget spreadsheet (generated)
```

## Customization

### Adding a new category

1. Add it to `config.json`
2. Run `python generate_template.py` to regenerate the Excel and CLAUDE.md
3. Your existing data will be preserved if the Excel already exists (new categories are appended)

### One-time expenses

For expenses that only happen in a specific month (like tuition, annual insurance, etc.), add them to the `one_time_categories` section in `config.json`:

```json
{
  "one_time_categories": {
    "January": [
      { "name": "Annual Insurance", "budget": 1200 }
    ],
    "September": [
      { "name": "Tuition", "budget": 5000 },
      { "name": "Textbooks", "budget": 300 }
    ]
  }
}
```

Then run `python generate_template.py` again.

### Changing the year

Update the `year` field in `config.json` and regenerate:

```json
{
  "year": 2026
}
```

## How It Works

1. You chat with Claude Code in your terminal
2. Claude reads `CLAUDE.md` to understand your categories and budget rules
3. When you mention an expense, Claude runs `update_budget.py` to write to the Excel
4. The Excel uses SUMIF formulas to auto-calculate totals per category
5. The Annual Summary sheet pulls data from all 12 monthly tabs

## Tips

- **Keep Excel closed** while using the agent — Python can't write to a file that's open in Excel
- **Log multiple expenses at once** — "spent $12 lunch, $3 coffee, and $8 uber"
- **OneDrive/Dropbox friendly** — put the folder in a synced location for automatic cloud backup
- **Monthly ritual** — at the start of each month, tell Claude your income

## Troubleshooting

| Problem | Solution |
|---|---|
| `python is not recognized` | Install Python from python.org — check "Add to PATH" |
| `No module named openpyxl` | Run `pip install openpyxl` |
| `Month not found` | Use full month names: "march" not "mar" |
| Excel doesn't update | Close the Excel file first, then try again |
| Category not recognized | Category names are case-sensitive — check `config.json` |

## Contributing

Contributions welcome! Some ideas:

- [ ] Google Sheets integration
- [ ] Charts/visualization generation
- [ ] Receipt photo scanning
- [ ] Multi-currency support
- [ ] Expense splitting

## License

MIT

---

Built with [Claude Code](https://docs.anthropic.com/en/docs/claude-code/overview) by Anthropic
