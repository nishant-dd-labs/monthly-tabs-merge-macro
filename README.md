# Monthly tabs to one list

An Excel macro, repaired. One button merges twelve monthly tabs into one list and puts every row that doesn't fit on a second list, with the reason.

![The old macro's result next to the repaired one](docs/before_after.png)

## What was wrong

`workbooks/before.xlsm` holds an old-style macro with five faults that are common in inherited workbooks. The first one stops it. The other four are worse, because the macro finishes, says "Done" and gives a wrong list.

| Fault in the old macro | What happens | Repair |
| --- | --- | --- |
| A Windows call declared without `PtrSafe` | 64-bit Excel refuses to run it: "The code in this project must be updated for use on 64-bit systems" | The call only timed the macro, so it's gone |
| Copies rows 2 to 500, always | 304 orders at the end of November and December are left out | Finds the last used row on each tab |
| Looks for a tab named `Sep`, but it is `Sept`, and ignores the error | September is left out, and rows from January to March are copied again in its place | Reads every tab that has the right columns, whatever its name |
| Copies columns A to G by position | August has an extra column, so unit prices land under Amount | Finds each column by its name |
| Adds below the previous result | A second click lists everything twice | Rebuilds both lists on each run |

With only the first fault fixed, the old macro returned 3,749 rows. That looks about right for 3,844, but 591 orders were missing and 501 rows were repeats.

## What the repaired macro does

Press **Merge the months** on the Start tab of `workbooks/after.xlsm`.

- **Merged** gets every row that passes the checks, with the tab it came from.
- **Check** gets the rest: tab, row number, reason and the original values. A click on the row number goes to that row.
- **Start** shows the count per tab. Rows read always equal rows merged plus rows to check, or the macro stops.

On the sample, 3,827 of 3,844 rows are merged and 17 are listed.

| Row on a tab | Where it goes |
| --- | --- |
| Order number already merged from another row | Check, with the place of the first one |
| Date typed as text, such as `03/04/2025` | Check, because it can be read as 3 April or March 4 |
| Date in another month than the tab | Check |
| Amount that isn't quantity times unit price | Check, with the amount it should be |
| Order number, date, customer, product, quantity or amount missing | Check |
| `1,250.00` or `$84.00` stored as text | Merged as a number |
| Empty line | Skipped |

The monthly tabs are only read, never changed.

## Use it on your own workbook

1. Open your workbook and press **Alt+F11**.
2. Choose **File > Import File** and pick `src/after.bas`.
3. Add a tab named `Start`. The macro makes `Merged` and `Check` itself.
4. If your columns have other names, add them to `COLUMN_NAMES` at the top of the module, after a `|`.
5. Close the editor, press **Alt+F8** and run `MergeMonths`. Save the workbook as **.xlsm**.

If Excel says that macros are blocked because the file came from the internet, close the file, right-click it, choose **Properties** and tick **Unblock**.

## Where it has been run

| | |
| --- | --- |
| LibreOffice 24.2, both workbooks | Yes. Results compared row by row with a separate calculation in Python |
| Excel for Windows, 64-bit | Yes, version 16.0.20729 (Microsoft 365), on 26 December 2026. The old macro stops with the message above. The repaired one merged 3,827 of 3,844 rows and listed 17 |
| Excel for Mac | Not yet |

In LibreOffice the old macro's Windows call was replaced by an empty function, because it exists only on Windows.

## Tests

```bash
python -m pytest tests
```

Six tests run both macros in LibreOffice. They check every merged row, the list of faulty rows, the summary, a second run, that the monthly tabs stay as they were, and an awkward workbook with a title above the table, moved columns and a missing column. They need LibreOffice with its Python bridge, `openpyxl`, `xlsxwriter` and `oletools`.

| Path | Contents |
| --- | --- |
| `workbooks/` | `before.xlsm` and `after.xlsm`, with the same invented orders |
| `src/` | The two macros as text |
| `tools/make_sample.py` | Writes the sample orders and plants the faults |

All orders, customers and prices are made up.
