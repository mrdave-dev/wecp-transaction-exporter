# WECP Google Sheets Ledger

A Google Sheets add-on for the WECP treasurer. Import bank statements, categorize transactions, and export expense allocation forms ready to print and submit to ECC.

---

## For Users

### Getting Started

The first time you open the spreadsheet, click **WECP → Setup Workbook Tabs** from the menu bar. This creates four tabs:

| Tab | Purpose |
|---|---|
| **Transactions** | Your running ledger — all income and expenses |
| **ChartCodes** | The list of expense codes and descriptions |
| **FormTemplate** | A blank reference copy of the ECC expense allocation form |
| **Settings** | Configuration (co-op name, export folder) |

---

### Importing Bank Statements

1. Export a CSV from your bank's website (the file must have columns: Account Number, Post Date, Check, Description, Debit, Credit, Status, Balance).
2. In the spreadsheet, click **WECP → Import Transactions**.
3. Click **Choose File**, select your CSV, then click **Import**.
4. A summary will appear showing how many rows were added, updated, or skipped.

**What happens automatically:**
- **Duplicates are skipped** — re-importing the same CSV is safe; no rows are added twice.
- **Pending transactions are updated** — if a transaction was previously imported as "Pending" and now appears as "Posted" in the bank CSV, its status is updated in place.
- **Manual entries are reconciled** — if you added a transaction by hand (Source = Manual) and it later appears in a bank CSV, the bank details are filled in automatically and the row is marked "Reconciled."

---

### Adding Transactions Manually

You can type a transaction directly into the Transactions sheet. Fill in the columns you know (Post Date, Description, Debit or Credit). Set the **Source** column to `Manual` so the system knows to reconcile this row when the bank CSV arrives later.

---

### Categorizing Transactions

1. Click any cell in the **Category Code** column and choose a code from the dropdown, **or**
2. Click in the **Category Description** column and choose a description.

Either way, both columns fill in automatically. The system prevents assigning expense codes to deposits and vice versa.

---

### Marking Transactions as Submitted

Check the **Submitted** checkbox on a row to mark it as sent to ECC. The **Submitted At** column will automatically fill in with the current date and time. Unchecking the box clears the timestamp.

---

### Exporting for ECC

1. Check the **Export?** checkbox on every transaction you want to include.
2. Click **WECP → Export Selected**.
3. A new folder called **WECP Export YYYY-MM-DD** will appear in your Google Drive (or inside the folder you configured in Settings).
4. Inside that folder:
   - One Google Sheets file per page pair (two expense forms per page, ready to print)
   - A **pdf/** subfolder with print-ready PDF versions (8.5×11 landscape)

To reset the Export? checkboxes after you're done, click **WECP → Clear Export Flags**.

> **Note:** Deposit export format is preliminary and will be updated in a future release.

---

### Settings

Open the **Settings** tab to configure:

| Key | Default | Description |
|---|---|---|
| `CoopName` | West Edmonds | Co-op name printed at the top of each form |
| `ExportParentFolderId` | *(blank)* | Google Drive folder ID to save exports into. Leave blank to save to My Drive root. To find a folder's ID, open it in Drive and copy the string after `/folders/` in the URL. |

---

### Tips & FAQ

**What does "Pending" mean?**
The bank reports a transaction as pending before it fully clears. Import the bank CSV again once it clears and the status will update automatically.

**What does "Reconciled" mean?**
A transaction you entered manually that has since been confirmed by a bank import. The bank data (account number, check number, balance) has been filled in.

**Can I edit the expense codes?**
Yes — open the **ChartCodes** tab and edit the list. The dropdowns in the Transactions sheet update automatically.

**The form has a "Reserve" or "Other" line — how do I use it?**
These are free-text lines on the printed form. There is no matching category code; add a note in the **Notes** column of the transaction row to describe the purpose.

---

## For Developers

### Setup

```bash
npm install
```

### Build & Deploy

```bash
npm run build    # Compile TypeScript → dist/
npm run deploy   # Build + push to Apps Script
```

### clasp Configuration

1. Authenticate once: `npm run clasp login -- --no-localhost`
2. Open your Spreadsheet → Extensions → Apps Script → Project Settings → copy the Script ID.
3. Update `.clasp.json`: replace `REPLACE_WITH_YOUR_SCRIPT_ID` with your Script ID.
4. Use `npm run clasp -- push --watch` for iterative development.

`dist/` is the clasp root. Always run `npm run build` before pushing.

### Architecture

All logic lives in `src/main.ts` (compiled to a single `dist/main.js`). Key design notes:

- **Column indices** are derived from `TRANSACTION_HEADERS` via `TRANSACTION_COLUMNS`, so adding/reordering headers automatically updates all references.
- **Source column values**: `Import` (added by CSV import) | `Manual` (user-entered) | `Reconciled` (manual row matched by a later import).
- **Dedup key**: `accountNumber|date|checkNumber|description|debit|credit` — deterministic and normalized, so re-importing is always safe.
- **Reconciliation key**: `date|description|debit|credit` — used to match manual rows (which have no account number) against imported data.
- **Expense form layout** is defined by `EXPENSE_FORM_ROWS` (ordered list of codes matching the physical form, with `null` entries for blank spacer rows). `writeExpenseFormPair()` renders two half-forms side-by-side onto any sheet.
- **PDF export** uses the Google Sheets export URL with `UrlFetchApp` and the user's OAuth token.
