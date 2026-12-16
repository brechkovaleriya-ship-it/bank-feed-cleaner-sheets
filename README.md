# Bank Feed Cleaner, COA Categorizer & Duplicate Catcher (Google Sheets + Apps Script)

A self-contained Google Sheets + Google Apps Script workbook for cleaning, categorizing, and duplicate-checking raw bank and credit card CSV exports using plain, editable rules.

Everything runs inside your own Google Drive—no external servers or third-party APIs.

---

## Preview

### Cleaned Feed (Auto-Categorized, Ask My Accountant Queue & Duplicate Detection)
![Cleaned Bank Feed](./screenshots/cleaned_feed.png)

### Live Monthly COA Summary & KPIs
![Monthly COA Summary](./screenshots/monthly_summary.png)

---

## Try It in 10 Seconds (Free Template)

1. Open the view-only template: **[Bank Feed Cleaner & Auto-Categorizer (Google Sheet)](https://docs.google.com/spreadsheets/d/1WCov6FH6bCdDMiXJbaZcqsNd8po0Kqvw-1_fjhy1XD0/edit?usp=sharing)**
2. Click **File → Make a copy** (this copies both the spreadsheet and the attached Apps Script into your own Drive).
3. Reload the copied sheet once to see the **`Bank Cleaner`** custom menu at the top.

---

## Or Build It From Scratch Using `Code.gs` (30 Seconds)

1. Create a blank Google Sheet (`sheets.new`).
2. Go to **Extensions → Apps Script**.
3. Delete the starter code, paste [`Code.gs`](./Code.gs), and click **Save**.
4. Select **`setupWorkbook`** in the toolbar dropdown and click **Run**.
   * *Note on Google's "Unverified App" prompt:* Google displays its standard warning the first time you run a script in your own copy because you are the owner of that copy. Click **Advanced → Go to [Project] (unsafe) → Allow**.
5. Switch back to your Google Sheet tab and click **OK** on the confirmation popup—all 6 formatted tabs, sample messy bank CSV data, formulas, and custom menu are ready.

---

## What's Inside (6 Tabs)

* **`01_Start_Here`** — Plain-English workflow guide.
* **`02_Raw_Bank_CSV`** — Paste or import any raw bank/card CSV (`File → Import → Replace current sheet`). Includes a 1-click **`Bank Cleaner → Auto-Map / Normalize Imported Bank CSV`** button that automatically detects varied bank headers (Chase, Amex, Capital One, Bank of America, etc.), skips bank summary preambles, and combines split `Debit`/`Credit` columns into the standard 4-column format. Downstream formulas use an open-range `FILTER` so inserting or deleting duplicate rows never triggers `#REF!` errors.
* **`03_Rules_Table`** — Editable keyword/regex-to-COA mapping table (supports `|` OR terms like `AMZN|AMAZON` or `GOOGLE \*WORKSPACE|ADOBE|INTUIT`). Top-to-bottom priority.
* **`04_Cleaned_Feed`** — Live Google Sheets formulas strip noisy bank prefixes (`POS DEBIT`, `ACH DEBIT`, `CHECKCARD`, `SQ *`), assign Clean Payee + COA Code + Category, and highlight same-date + same-amount potential duplicates in red. Formatted cleanly so Excel `.xlsx` downloads stay spotless.
* **`05_Ask_My_Accountant`** — Auto-filtered queue of uncategorized transactions (~10–15%). Select any row and use **`Bank Cleaner → Add Rule from Selected Row`** to save a permanent rule and instantly re-categorize every matching row.
* **`06_Monthly_Summary`** — Executive KPIs (Total Inflows, Outflows, Net Cash Flow, Auto-Categorized %, Duplicate Alerts) + live `QUERY` breakdown grouped by COA code.

## 1-Click Custom Menu Actions (`Bank Cleaner`)

* **Auto-Map / Normalize Imported Bank CSV** — Auto-detects `Date`, `Description`/`Memo`, `Amount` (or split `Debit`/`Credit`), and `Account` columns from any raw bank CSV export, handles accounting parentheses `(1,250.00)`, skips bank header preambles, and expands downstream formulas automatically.
* **Add Rule from Selected Row** — Appends a new keyword/regex rule straight from an uncategorized row and immediately re-categorizes matching transactions.
* **Export Clean QBO/Xero CSV to Drive** — Exports populated rows only into your Drive folder `Bank_Cleaner_Exports`.
* **Export "Ask My Accountant" CSV to Drive** — Exports only uncategorized rows for quick review.
* **Export Monthly Summary PDF to Drive** — Generates a clean 1-page landscape PDF of `06_Monthly_Summary`.

---

## License

MIT License — free to use, copy, and adapt.

Built by [Valeriya Brechko](https://valeriya-brechko.pages.dev).
