# LPMA Budget Tracker

A budget tracker for the Laurier Product Management Association (LPMA), a new student club. It logs transactions through a validated form, compares budget to actuals, and projects end-of-term cash, with a warning if the club is heading for a shortfall.

**Stack:** Excel VBA · Microsoft Access · SQL over ADO · Custom Ribbon (RibbonX)

![Dashboard showing a shortfall warning](assets/dashboard-shortfall.png)

<!-- TODO: GIFs of logging a transaction and refreshing the dashboard -->

## The problem

The club had no way to track money, and no one could answer *"how much can we spend on the next event?"* Shared spreadsheets break when several people edit them.

## Key decisions

| Decision | Why |
|---|---|
| **Access stores the data, Excel is only the front end** | One source of truth. Every report is a repeatable SQL query, and nobody types into a data sheet. |
| **All entries go through a validated form** | Bad data is stopped before it reaches the database, not cleaned up afterwards. |
| **Two statuses: `Actual` and `Committed`** | Budget vs. actual counts only money that has moved. The projection also counts money already promised (signed contracts, approved orders), so the warning comes *before* the cash is gone. |
| **Failed queries stop the refresh** | In a finance tool, a wrong number is worse than an error. A failed query raises an error instead of returning `0`, so it can never produce a false "on track" projection. |
| **One person edits, everyone else views** | `.accdb` files can corrupt under simultaneous cloud edits. The VP Finance logs transactions, and other executives open the synced workbook read-only and refresh. |
| **Parameterized SQL everywhere** | Descriptions with apostrophes can't break an insert or cause SQL injections. |

## How it works

**Projection**
```text
WeeklyBurnRate   = ActualExpense / WeeksElapsed
ProjectedEndCash = OpeningCash + ActualNet + CommittedNet - WeeklyBurnRate × RemainingWeeks
```
`Net` = Income − Expense. A projection below $0 shows **SHORTFALL WARNING**.

**Database:** three tables. `tblCategory` (Income/Expense), `tblBudget` (per category per term) and `tblTransaction`.

**Code** (`src/`): `modDB` handles the connection and SQL, `modValidate` checks form input, `modProjection` does the forecast, `modReport` refreshes the dashboard, `modRibbon` runs the ribbon buttons, and `frmTransaction` is the entry form.

## Try the demo

Requires Windows and desktop Excel.

1. Download both files from `demo/` into the same folder.
2. Right-click `LPMA_Budget.xlsm` → **Properties** → tick **Unblock**.
3. Open it, click **Enable Content**, then **LPMA Budget → Refresh Dashboard**.

The sample data (5 fictional transactions) triggers the shortfall warning. The workbook finds the database in its own folder, including OneDrive and SharePoint synced folders.

## Also handled

- Divide by zero and out-of-range week inputs
- Categories with no spending show `$0.00`, not errors
- ADO objects are always closed, even on error
- The admin reset (`ClearActiveTermTransactions`) only affects the active term, isn't on the ribbon, and defaults to **No**

## Known limitations

- **Mark as Paid:** paying a `Committed` item currently means logging it again and deleting the original by hand, or it's counted twice.
- **Single writer:** Access supports one editor at a time. Concurrent editing would mean swapping to another database - though only one person needs access for the club context.

## Next: connecting to my Wealth Management Engine

The tracker's weakest point is manual entry, since every transaction is typed by hand. My [Wealth Management Engine](https://github.com/ParkerWtnb/wealth-management-engine) (WME) already turns messy bank CSV exports into clean, consistently formatted rows, so the plan is to connect the two:

1. WME reads the club card's statement in memory (nothing is stored) and outputs a standard CSV.
2. The tracker imports it as `Actual` transactions through the same parameterized insert the form uses.
3. The VP Finance confirms the categories before anything is posted.

**Design rules**
- **AI maps columns, never numbers.** An LLM only works out an unfamiliar bank institution/fintech statement schema. Amounts are parsed with `Decimal`, and the import is refused if totals don't match the statement.
- **Error handling.** A mismatch or duplicate blocks the import, the same way failed queries stop the refresh.
- **Plain CSV between the two**, not a live API, so either project can change without breaking the other.

**Note:** imported rows that match an open `Committed` entry trigger "Mark as paid?", which fixes the double-counting limitation mentioned.

---
Built in Excel/Access; VBA exported to Git after the MVP. Only random demo data is in this repo.
