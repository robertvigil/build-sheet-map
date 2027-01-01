# BuildSheetMap

Map how the sheets in an Excel workbook depend on each other, and keep your own notes on each one. It's an [Office Script](https://learn.microsoft.com/office/dev/scripts/overview/excel) that runs inside Excel.

It reads the formulas on every sheet and builds a **Sheet Map** sheet with four sections:

| Section | What it shows |
|---|---|
| **All Sheets** | Every sheet, with checkboxes for Precedents, Dependents and Hidden, plus **Category** and **Comments** columns for you to fill in |
| **Cross-Sheet References** | One row per source and target pair, with a count and up to five sample cells. Links to other workbooks are shaded peach |
| **Sheets with No References** | Sheets that don't use, and aren't used by, any other sheet |
| **Summary** | Totals for sheets, hidden sheets, and internal and external references |

- **Precedents:** the sheet pulls from another sheet or workbook.
- **Dependents:** another sheet in this workbook pulls from it.

## Usage

1. Open your workbook and go to **Automate** > **New Script**.
2. Paste in the contents of `BuildSheetMap.ts` and save.
3. Click **Run**.

Run it again whenever the workbook changes. The report is rebuilt each time.

## Your notes are kept

Type whatever you like in **Category** and **Comments**. On the next run they are carried over, matched by sheet name, and the list is sorted by category and then tab order. Sheets without a category go last.

- **Renamed or deleted sheets lose their notes.** The script's output lists the names it skipped.
- **A failed run doesn't lose them.** The previous report is kept as `Sheet Map (prev)` until the new one is finished, and the next run picks the notes up from there.
- **Only those two columns are kept.** Anything else you add to the sheet is replaced.

## Links

Sheet and workbook names in the report are clickable:

| Column | Goes to |
|---|---|
| Sheet, in All Sheets and Sheets with No References | That sheet |
| Source Sheet | The first cell that holds the reference |
| Target Sheet | The referenced sheet, in this workbook or the other one |
| External | The other workbook |

Hidden sheets aren't linked, because Excel can't jump to them.

### Links to other workbooks

Excel includes another workbook's folder path in a formula only while that workbook is **closed**:

```
closed:  ='C:\Reports\[Sales.xlsx]Summary'!A1
open:    ='[Sales.xlsx]Summary'!A1
```

If no path is found, the name stays as plain text and the script's output tells you which workbook it was. Close that workbook and run the script again.

The script doesn't use `workbook.getLinkedWorkbooks()`, which would return the paths directly. That call only works in Excel for the web, and just mentioning it stops the script from running in Excel for Windows.

## What it can't see

It finds references by looking for sheet names in the formula text, so it misses:

- named ranges and table references, which don't include a sheet name
- sheet names built as text, as in `INDIRECT`
- references across a range of sheets, such as `'Jan:Mar'!A1`
- anything outside cell formulas, such as charts, pivot tables, data validation and conditional formatting

Check those before you delete a sheet listed under **Sheets with No References**.

## Self-test

Run the script in a blank workbook (only `Sheet1`, with no data). It creates sample sheets, including hidden ones and names with spaces, apostrophes and brackets, builds the map, checks it, and writes the result at the bottom.

The self-test doesn't cover links to other workbooks.

## Requirements

Microsoft 365 with Office Scripts (the **Automate** tab).

## License

[MIT](LICENSE)

Built with [Claude Code](https://claude.com/claude-code).
