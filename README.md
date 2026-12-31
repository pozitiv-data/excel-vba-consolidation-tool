# Excel VBA Consolidation Tool

One button combines 12 monthly files into one table, adds employee details and refreshes the report.

![12 files, one click, one report](screenshots/00_cover.png)

> Demo data only. All names, emails, hours and rates are made up.

## The problem

Every month brings another file with employee hours. Copying them into one table and looking up names and rates by hand is slow and easy to get wrong.

## What the tool does

1. Reads every `.xlsx` file in the chosen folder.
2. Adds name, department and hourly rate by employee ID.
3. Calculates cost as hours x rate.
4. Refreshes the summary by department and month.
5. Lists unknown IDs, bad rows and unreadable files on the `Errors` sheet.

Running it again replaces the old result, so rows are never duplicated.

## The result

Sample run: **12 files, 960 rows, 3 unknown IDs**.

Hours with an unknown ID stay in the total with a cost of 0, so nothing is lost silently.

## Screenshots

**Monthly files**

![Monthly files](screenshots/01_folder.png)

**Start sheet**

![Start sheet](screenshots/02_start_sheet.png)

**VBA code**

![VBA code](screenshots/03_vba_code.png)

**Combined data**

![Combined data](screenshots/04_result.png)

**Summary**

![Summary](screenshots/05_summary.png)

## How to use

1. Click **Code > Download ZIP**.
2. Windows blocks macros in downloaded files. If you trust this file, right-click the ZIP, open **Properties**, tick **Unblock** and click **OK**. You can read the code first in `modConsolidate.bas`.
3. Unpack the ZIP. Keep `monthly_files` next to the workbook.
4. Open `Consolidation_Tool.xlsm` and enable macros if Excel asks.
5. Click **Consolidate & Refresh** on the `Start` sheet.
6. Check the `Errors` sheet, then open `Summary`.

To use your own files, keep these column names: `Employee ID`, `Date`, `Project`, `Hours`. Add your employees to the `Directory` sheet.

Built and tested in desktop Excel for Windows (version 16).

## Files

| Path | What it is |
|---|---|
| `Consolidation_Tool.xlsm` | Workbook with the macro and report |
| `modConsolidate.bas` | VBA code as text |
| `monthly_files/` | 12 sample monthly files |
| `screenshots/` | Images used on this page |

Made by pozitiv-data.
