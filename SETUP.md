# Budget tracker setup (~10 min)

How it works: website (just a form) → Google Apps Script → row appears in your Google Sheet.
All data and totals live in the Sheet.

## 1. Google Sheet + Apps Script
1. Create a new blank Google Sheet (sheets.new).
2. Extensions → Apps Script. Delete what's there, paste all of `Code.gs`.
3. (Recommended) set `const SECRET = 'something-only-you-know';` at the top.
4. Save, pick `setup` in the function dropdown, click **Run**, allow access.
   → the sheet now has a month tab with the 50/20/30 layout and formulas.
5. **Deploy → New deployment** → type **Web app** → Execute as **Me**, Who has access **Anyone** → Deploy.
   Copy the Web app URL (ends in `/exec`).

Next month: in the sheet, menu **Budget → Start new month**. The leftmost tab is always where new entries go.
If you change the script later: Deploy → Manage deployments → ✏️ → Version: New version → Deploy (URL stays the same).

## 2. Website
1. Open `index.html`, fill in the 3 lines at the top of the `<script>`:
   `SCRIPT_URL` (the /exec link), `SECRET` (same as in Code.gs), `SHEET_URL` (optional).
2. github.com → New repository (e.g. `budget`), upload `index.html`.
3. Settings → Pages → Branch: `main` / root → Save. Site appears at `https://<you>.github.io/budget/`.
4. On iPhone: Share → Add to Home Screen.
