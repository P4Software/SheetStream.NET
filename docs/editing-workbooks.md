---
title: "Edit existing .xlsx workbooks in .NET"
description: "Open a small .xlsx workbook, read or change some cells, save. Built for budgets, settings sheets, price lists and other files a person maintains by hand."
---

# Editing existing workbooks

Open a small workbook, read or change some cells, save. This is the "open, change a cell, save" flow EPPlus users expect, built for budgets, settings sheets, price lists and other files a person maintains by hand.

```csharp
using SheetStream;

using var package = ExcelPackage.Edit("budget.xlsx");           // In place
var sheet = package.Workbook.Worksheets.Edit("Summary");

var current = sheet.Cells["B4"].Value;                            // 1250.0, a DateTime, "text", true...
sheet.Cells["B4"].Value = 1400;                                   // Keeps the cell's number format
sheet.Cells["C4"].Formula = "B4*1.21";

var next = sheet.Cells.Dimension.LastRow + 1;                     // Append below the data
sheet.Cells[next, 1].Value = "Added by code";
sheet.Cells[next, 2].Value = DateTime.Today;

package.Save();                                                   // Replaces budget.xlsx atomically
```

Ways to open:

| Call | Writes to |
|---|---|
| `ExcelPackage.Edit("in.xlsx", "out.xlsx")` | A new file; the input is never touched. The output appears when `Save()` completes |
| `ExcelPackage.Edit("book.xlsx")` | The same file. The copy is built next to it as a temporary file and swapped in only when `Save()` succeeds |
| `ExcelPackage.Edit("in.xlsx", outputStream)` | A stream, such as a download |
| `ExcelPackage.Edit(inputStream, outputStream)` | A different stream, for workbooks your application keeps somewhere other than disk (blob storage, a database). Passing the same stream twice throws an `ArgumentException` |

In every form, nothing is committed without `Save()`. If your code throws half-way, or you forget the call, a file target is left exactly as it was and the temporary file is removed; the same holds when saving itself throws. A stream target cannot be undone, so one that was not saved holds an incomplete file: discard it.

If someone else changes `book.xlsx` between opening and saving, the in-place `Save()` throws an `IOException` and leaves their version alone. Set `PackageOptions.OverwriteChangedFile = true` to replace it anyway.

When you write to a new path, the extension decides the file type, so an `.xlsm` without macros can be saved as `.xlsx`. One that has macros cannot, and throws an `ArgumentException`. Editing in place or from stream to stream keeps the type.

## What happens on save

The whole workbook is re-written:

- A sheet opened with `Worksheets.Edit` is written from its cells. Cells you did not touch are written exactly as they were (formula text, cached result, rich text, metadata attributes). Row heights, hidden rows and outline levels are kept.
- Every other part is copied byte for byte, unless you rename a table column (see below): sheets you did not open, charts, pictures, tables, comments, defined names, print settings, document properties.
- Shared strings and styles are merged: the file's own entries keep their indexes, anything new is appended.
- The calculation chain is dropped and the workbook is set to recalculate on open, so formulas that read the cells you changed show correct values the moment Excel opens the file. SheetStream has no calculation engine; `Value` on a formula cell returns the result cached in the file.
- **Until Excel has opened and saved the file, those cached results are the old ones.** Change `B2` and a cell with `=B2*2` still holds the result for the old `B2`. Excel shows the right value at once, but a program that reads the file without calculating (`ExcelReader`, pandas, previews, some PDF converters) sees the old one. If such a program comes next, write the results yourself as values.

## Reading and changing cells

| | |
|---|---|
| `sheet.Cells["B4"].Value` | The stored value: `string`, `double`, `bool`, `DateTime` (numbers with a date format), `TimeSpan` (elapsed-time formats), `ExcelErrorValue`, or `null`. A formula cell returns its cached result |
| `sheet.Cells["B4"].Formula` | The formula text without `=`, or `null`. Cells a formula was filled down to report their own |
| `sheet.Cells["B4"].HasFormula` | True for every cell with a formula, also one whose text `Formula` cannot give |
| `sheet.Cells["B4"].Style` | A `CellStyle` referencing the format the cell has in the file. Assign it to another cell to copy the look, or `sheet.TemplateStyle("B4")` for a cell you did not load |
| `sheet.Cells["B4"].Value = x` | Replaces the content, keeps the style. `null` empties the cell but keeps its format |
| `sheet.Cells["B4"].Clear()` | Removes the cell: value, formula and style |
| `sheet.Cells.Existing` | Every cell that exists, in row then column order |
| `sheet.Cells.Dimension` | `(LastRow, LastColumn)` of the data, `(0, 0)` on an empty sheet |

New styles come from `package.Workbook.Styles.Create(...)` as usual; they are appended after the file's own styles. A style belongs to the workbook that created it; using it in another one throws an `ArgumentException`.

Rows appended below the original last row extend a table whose last row was the data's last row (and its filter), the same stretching template mode does. Nothing else moves.

## Several sheets

`package.Workbook.SheetNames` lists the sheets. Every sheet you open with `Worksheets.Edit` stays open, for reading and writing, until `Save()`:

```csharp
var prices = package.Workbook.Worksheets.Edit("Prices");
var orders = package.Workbook.Worksheets.Edit("Orders");
orders.Cells["C2"].Value = prices.Cells["B7"].Value;
prices.Cells["D7"].Value = "used";
```

All of them are in memory at the same time.

## Tables: changing a header renames the column

The header cell of a table is the name of its column. Change the cell and SheetStream renames the column and every formula that uses it, as Excel does:

```csharp
var stock = package.Workbook.Worksheets.Edit("Stock");
stock.Cells["B3"].Value = "On hand";      // =SUM(Stock[Qty]) becomes =SUM(Stock[On hand]), on every sheet
```

- Edited sheets can be opened in any order. A sheet of the same package that is filled with `Row()` is written at once: if one of its formulas uses the old name and it was written first, an `InvalidOperationException` names it, so rename before you fill.
- A header must be text. A number or a date you assign is stored as the text it shows; a formula is refused.
- A header cannot be empty, longer than 255 characters, or the same as another header of the table. That throws an `InvalidOperationException` when the sheet is written, because Excel could not open the file.
- Column names inside text, as in `INDIRECT("Stock[Qty]")`, and in VBA code are not changed.

## Limits

- **Size.** Editing holds the sheet in memory. A sheet with more than `PackageOptions.MaxEditableCells` cells (default 200,000) is refused with an `InvalidDataException` before anything is loaded; the rest of the package is unaffected, so you can still edit smaller sheets of the same file. For big sheets, fill a copy with [templates](templates.md) or write it from scratch with `Row()` streaming.
- **Workbooks from people you do not know.** `Edit` applies the same limits as `ExcelReader` to the workbook it loads, through `PackageOptions.SourceLimits`, so an uploaded file cannot exhaust memory: see [Reading workbooks](reading-workbooks.md#files-from-people-you-do-not-know). A file that goes over a limit, or is damaged, ends in `InvalidDataException`, `XmlException`, `FormatException` or `OverflowException`. The packed file itself is held in memory while the package is open, so cap the upload size as you would for any upload.
- **Layout comes from the file.** Column widths, frozen panes, merges, validation, conditional formatting, hyperlinks, comments, charts, page setup, visibility and protection cannot be changed on an edited sheet, and throw `NotSupportedException`; change them in Excel. To [append a new tab](templates.md#append-a-worksheet), use `package.Workbook.Worksheets.Add("Summary")`.
- **Array formulas.** A cell that shows part of the result of an array formula cannot be changed on its own, as in Excel. Changing the cell that holds the formula empties the rest of its range.
- **Chart sheets and Strict workbooks.** A sheet that is only a chart cannot be opened, and a workbook saved as "Strict Open XML Spreadsheet" is refused: save it as an ordinary Excel workbook first.
- **Dates in 1904-system workbooks** are read and written with the shifted epoch; everything else about the date system is left as it was.
- **Defined names and workbook protection** cannot be added from code to an edited workbook (they are copied from the file).

## Edit, template or stream?

| You want to | Use | Memory |
|---|---|---|
| Change a few cells in a file someone maintains in Excel | `ExcelPackage.Edit` + `Worksheets.Edit` | The edited sheet |
| Pour thousands to millions of rows into a designed layout | `ExcelPackage.OpenTemplate` + `Worksheets.Open` | Flat |
| Produce a new file from data | `ExcelPackage.Create` + `Worksheets.Add` | Flat |

Edit and template modes share one pipeline: both copy the untouched parts of the source and rewrite the sheets you open. The difference is only in how the opened sheet's rows are produced: streamed around the original rows (template) or loaded and written back from memory (edit). You can mix them in one package, editing one sheet and streaming into another.
