# Expense tracker

Website (one form) → Google Apps Script → row in your Google Sheet.

- Site: https://dimasena.github.io/expense-tracker/
- Each expense goes into columns C/D of the leftmost (current month) tab, named like `Lunch_12/07`.
- Type income into columns A/B by hand. Row 4 shows total Income, total Expenses and what's Left.
- New month: in the sheet, menu **Budget → Start new month**.
- If you change `Code.gs` in Apps Script: Deploy → Manage deployments → ✏️ → Version: New version → Deploy (URL stays the same).
