# LPMA Budget Tracker

An Excel + Access budget tracker for the Laurier Product Management Association (LPMA). It logs every transaction through a validated form, compares budget to actuals by category, and projects end-of-term cash, with an automated warning if the club is heading for a shortfall.

**Stack:** Excel VBA (front end) · Microsoft Access (back end) · SQL over ADO (`Microsoft.ACE.OLEDB.12.0`) · Custom UI Ribbon (RibbonX)

![LPMA Budget Tracker dashboard showing a shortfall warning](assets/dashboard-shortfall.png)

<!-- TODO: add GIFs of logging a transaction and refreshing the dashboard -->

## Why I built this

LPMA is a new club. We had no system for recording income and spending, and nobody could quickly answer *"how much can we spend on the next event?"* Shared spreadsheets break once multiple people edit them, so I split the system in two:

- **Access stores the data.** It acts as the single source of truth, and every report is a repeatable SQL query.
- **Excel is only the front end.** It handles data entry, the dashboard, and cash projections. Nobody types directly into a data sheet.

## Features

- **Validated data entry:** A UserForm checks every field before anything is written to the database.
- **Budget vs. actual:** SQL results land in an Excel Table, which feeds a PivotTable grouped by `CategoryType` → `CategoryName`.
- **Cash projection:** Calculates weekly burn rate, committed cash, and projected end-of-term balance.
- **Shortfall warning:** Displays `SHORTFALL WARNING` in red if projected cash drops below `$0.00`, and `ON TRACK` in green otherwise.
- **Custom ribbon tab (`LPMA Budget`):** Controls live inside the `.xlsm` via `customUI14.xml`, so they travel with the file and scale across monitors.
- **OneDrive / SharePoint path resolution:** Automatically translates cloud `https://` workbook paths to local synced file paths so ADO connections work across executive laptops without manual setup.

## Repository structure

```text
lpma-budget-tracker/
├── src/
│   ├── modDB.bas             # ADO connection, path resolution, parameterized SQL, admin reset
│   ├── modValidate.bas       # UserForm input validation
│   ├── modReport.bas         # Dashboard refresh pipeline
│   ├── modProjection.bas     # Burn rate, projected end cash, status formatting
│   ├── modRibbon.bas         # IRibbonControl callbacks
│   ├── frmTransaction.frm    # Transaction entry UserForm (code + layout)
│   └── frmTransaction.frx    # UserForm binary metadata
├── ribbon/
│   └── customUI14.xml        # Custom UI Ribbon definition
├── demo/
│   ├── LPMA_Budget.xlsm      # Sanitized workbook (blank DBPath)
│   └── LPMA_Budget.accdb     # Sample database: 5 fictional transactions
├── assets/                   # Screenshots
├── .gitignore
└── README.md
```

Only the sanitized demo files are in the repo. No real club data is committed. The project was built in Excel/Access, and the VBA was exported to Git after the MVP.

## Try the demo

Requires Windows and desktop Excel (see [Requirements](#requirements)).

1. Download both files from `demo/` into the same folder.
2. Right-click `LPMA_Budget.xlsm` → **Properties** → tick **Unblock** → **OK** (Windows blocks macros in downloaded files).
3. Open `LPMA_Budget.xlsm` and click **Enable Content**.
4. On the **LPMA Budget** ribbon tab, click **Refresh Dashboard**.

`DBPath` is blank, so the workbook finds the database in its own folder. The 5 sample transactions push the projection below $0, so the dashboard shows `SHORTFALL WARNING`.

## Requirements

| Requirement | Notes |
|---|---|
| Windows | macOS is not supported (no ACE OLEDB driver, RibbonX limitations) |
| Microsoft Excel (desktop) | Macros enabled |
| Microsoft Access Database Engine | ACE 12.0+ provider |
| VBA reference | Microsoft ActiveX Data Objects 6.1 Library |

## Database schema

| Table | Fields |
|---|---|
| `tblCategory` | `CategoryID` (PK), `CategoryName`, `CategoryType` (`Income` / `Expense`) |
| `tblBudget` | `BudgetID` (PK), `CategoryID` (FK), `Term` (e.g., `W2027`), `BudgetAmount` |
| `tblTransaction` | `TransactionID` (PK), `CategoryID` (FK), `TxnDate`, `Term`, `Amount`, `Status` (`Actual` / `Committed` / `Planned`), `Description` |

**Status meanings**

- `Actual`: Paid or received. Counts toward budget vs. actual and the cash projection.
- `Committed`: Locked in (signed contract, approved order) but not yet paid. Excluded from actuals, included in the cash projection.
- `Planned`: An idea only. Excluded from both actuals and projections.

## VBA architecture

| Module | Responsibility |
|---|---|
| `modDB` | `OpenDBConnection()` via ACE OLEDB; `ResolveLocalPath()` for OneDrive/SharePoint URLs; parameterized `ADODB.Command` inserts; `LoadBudgetVsActual()` (LEFT JOIN of categories, budgets, and Actual transactions → `tblBudgetVsActual`); `GetNetByStatus()`; `GetActualExpense()`; `ClearActiveTermTransactions()` admin utility |
| `modValidate` | Validates UserForm inputs before any database insert |
| `frmTransaction` | Data entry form launched via `ShowTransactionForm` |
| `modReport` | `RefreshDashboard()`: loads budget vs. actual → refreshes PivotTables → calls `UpdateProjection` |
| `modProjection` | `UpdateProjection()`: computes burn rate and projected end cash, applies conditional formatting, autofits status column |
| `modRibbon` | `IRibbonControl` callbacks (`OnLogTransaction`, `OnRefreshDashboard`) bound to `customUI14.xml` |

## Projection logic

```text
WeeklyBurnRate   = ActualExpense / WeeksElapsed
RemainingWeeks   = TotalWeeks - WeeksElapsed
ProjectedEndCash = OpeningCash + ActualNet + CommittedNet - (WeeklyBurnRate * RemainingWeeks)
```

`ActualNet` and `CommittedNet` are calculated as Income − Expense for each respective status. Budget vs. actual only sums `Status = 'Actual'`.

## Setup & multi-user workflow

### Setup

1. Place `LPMA_Budget.xlsm` and `LPMA_Budget.accdb` in the same folder (local or a synced OneDrive/SharePoint folder).
2. Open `LPMA_Budget.xlsm` in desktop Excel and enable macros.
3. Leave the `DBPath` named range blank to auto-resolve `LPMA_Budget.accdb` in the same folder (or enter a manual local path to override).
4. Set `ActiveTerm`, `OpeningCash`, `WeeksElapsed`, and `TotalWeeks` on the Dashboard sheet.
5. Enter term budgets directly in `tblBudget` inside `LPMA_Budget.accdb`.
6. Use the **LPMA Budget** ribbon tab:
   - **Log Transaction:** Opens `frmTransaction` to insert a new record.
   - **Refresh Dashboard:** Pulls the latest SQL data, refreshes the PivotTable, and recalculates the projection.

To wipe test transactions for the active term: press `Alt + F8` → run `ClearActiveTermTransactions`.

### Multi-user model

Because `.accdb` is a file-based database, concurrent cloud edits risk file corruption. The tracker is designed for a **single-writer / read-only viewer** model over a shared OneDrive/SharePoint folder: the VP Finance holds edit permissions to log transactions, while other executives open the synced workbook read-only and click **Refresh Dashboard** to view live numbers.

## Edge cases handled

| Case | How it's handled |
|---|---|
| Failed database queries | `GetNetByStatus` and `GetActualExpense` clean up their ADO objects and re-raise the error (`Err.Raise`) instead of returning `0`. `UpdateProjection` catches it and surfaces it, so a failed query never produces a false projection |
| Apostrophes / SQL injection | Every query uses parameterized `ADODB.Command` objects (`?` placeholders) |
| OneDrive / SharePoint URLs | `ResolveLocalPath()` translates `https://` workbook paths to local synced OneDrive directories automatically |
| Divide by zero | `WeeksElapsed <= 0` → `WeeklyBurnRate` defaults to 0 |
| Negative remaining weeks | `WeeksElapsed > TotalWeeks` → `RemainingWeeks` clamps to 0 |
| Categories with no transactions | IIf/null handling displays `$0.00` instead of null errors |
| Accidental data wipe | `ClearActiveTermTransactions` is scoped strictly to `ActiveTerm`, kept off the ribbon, defaults its confirmation to **No**, and never touches `tblBudget` |
| Resource leaks | Every DB routine closes Recordset, Command, and Connection objects in a `CleanExit` block, even on error |
| Clipped warning text | `ProjectionStatus` column autofits dynamically after each update |

## Workbook reference

### Sheets

- `Dashboard`: PivotTable plus the cash projection input/output block.
- `Report_Data`: Staging table `tblBudgetVsActual` (ListObject), populated by SQL.

### Named ranges (inputs)

| Name | What it holds |
|---|---|
| `DBPath` | Optional override path to `LPMA_Budget.accdb` (leave blank for auto-resolution) |
| `ActiveTerm` | Term code, e.g. `W2027` |
| `OpeningCash` | Starting cash balance |
| `WeeksElapsed` | Weeks passed in the term |
| `TotalWeeks` | Total weeks in the term |

### Named ranges (outputs, written by VBA)

`WeeklyBurnRate` · `CommittedNet` · `ProjectedEndCash` · `ProjectionStatus`

## Troubleshooting

| Symptom | Fix |
|---|---|
| Error 9 (Subscript out of range) | Sheet tabs must be named `Dashboard` and `Report_Data`, and the table must be named `tblBudgetVsActual` |
| Error 13 (Type mismatch) / Error 1004 | Open Name Manager (`Ctrl + F3`): verify every named range exists, points to a value cell (not a label), and `OpeningCash` / `WeeksElapsed` / `TotalWeeks` are numeric |
| Actuals show `$0.00` after logging | Confirm the transaction's Term matches `ActiveTerm` and its Status is `Actual` |
| Ribbon tab missing / XML error | Enable File → Options → Advanced → General → **Show add-in user interface errors** to see the exact `customUI14.xml` parse error |
| Connection failure | Verify `LPMA_Budget.accdb` is in the same folder (or `DBPath` is exact), Access isn't holding the file open in exclusive/design mode, and the ACE OLEDB driver is installed |

## Known limitations

- When a `Committed` item is paid and logged again as `Actual`, the original `Committed` row must be removed by hand, or the projection counts it twice. Planned fix: a "Mark as paid" action that updates the status in place.

## What I'd build next

- Bank-statement import using my [Wealth Management Engine](https://github.com/ParkerWtnb/wealth-management-engine) as the CSV parser: it normalizes the club card's statement, and the tracker imports the rows as `Actual` transactions
- PDF export of the Dashboard for executives on macOS
- Swap the Access backend for PostgreSQL / Azure SQL by updating only `modDB`, to support concurrent multi-user writes
