---
title: "Fill Excel templates from code"
description: "Design the report in Excel, then let SheetStream.NET pour the data in. Everything you do not touch is copied from the template unchanged."
---

# Filling templates

Design the report in Excel (logo, colours, a styled header row, totals, charts, print settings) and let SheetStream pour the data in. Everything you do not touch is copied from the template unchanged.

```csharp
using SheetStream;

using var package = ExcelPackage.OpenTemplate("invoice-template.xlsx", "invoice-1042.xlsx");
var sheet = package.Workbook.Worksheets.Open("Lines");

// Reuse the formatting the designer gave the first data row.
var money = sheet.TemplateStyle("D5");

var row = 5;
foreach (var line in invoice.Lines)
    sheet.Row(row++).WriteCell(line.Sku).WriteCell(line.Description).WriteCell(line.Qty).WriteCell(line.Amount, money);

package.Save();
```

## How rows merge with the template

- Template rows above your first row are kept: titles, logos, the header row.
- Each row you write replaces the template row with the same number. A formatted but empty row (the usual "first data row") is simply replaced.
- If you write the header row of a table yourself, write a text for every column. A different text renames the column, also in the formulas that use it. Formulas above the header row have already been written by then, so if one of them uses the old name an `InvalidOperationException` is thrown; keep the header, or change it with [`Worksheets.Edit`](editing-workbooks.md#tables-changing-a-header-renames-the-column).
- Template rows below your last row are kept, so leave room for footers. `sheet.ReplacedTemplateRows` tells you how many template rows that held values were overwritten, so you can detect a footer that the data ran into.
- A formula that was filled down in the template keeps working when you replace the row it started in.
- Rows stream, so a template can receive a million rows with flat memory.

## Loading a collection

`LoadFromCollection`, `LoadFromDataTable` and the other `LoadFrom` methods start in row 1 unless told otherwise. In a template that has its headers already, say where the data goes and leave the headers out:

```csharp
sheet.LoadFromCollection(invoice.Lines, new LoadOptions { StartRow = 5, PrintHeaders = false });
```

## File types

The copy is of the type its extension says: fill `report.xltx` into `report.xlsx` and you get an ordinary workbook. When the output is a stream there is no extension, so an Excel template (`.xltx`, `.xltm`) becomes an ordinary workbook with or without macros, as the template had. A template with macros cannot be written to `.xlsx` or `.xltx`; that throws an `ArgumentException`, so use `.xlsm`.

The output stream must not be the stream the template is read from.

Dates are written in the template's own date system, including the 1904 system some workbooks from Excel for Mac use.

## What stretches automatically

When a template range starts in the header row or the first data row and ends before your last row, SheetStream extends it to cover the data, in whatever order you write titles, headers and rows:

| In the template | After filling 100 rows from row 5 |
|---|---|
| Table `A4:D5` | `A4:D104` |
| Table filter `A4:D5` | `A4:D104` |
| Data validation on `C5` | `C5:C104` |
| Conditional format on `D5`, data bars included | `D5:D104` |
| Dropdown on `C5` with its list on another sheet | `C5:C104` |
| Print area `A1:D5` | `A1:D104` |
| Defined name for `Lines!D5` | `Lines!D5:D104` |
| Chart series over `D5` | `D5:D104` |

Formulas such as `=SUM(Lines[Amount])` follow the table, and the workbook is set to recalculate when opened, so totals are correct immediately. Tables with a totals row are left as they are, because the data would run into it.

The data is the block of rows written without a gap. Rows after a gap, such as a footer further down, do not count. If a template has no table and you write title, headers and data without a gap between them, SheetStream cannot see where the data begins: set `sheet.FirstDataRow = 5` before the first row.

## Append a worksheet

Use `Worksheets.Add` for a new tab and `Open` or `Edit` for a sheet in the original file. A new sheet goes after all the existing tabs, including any you never opened. For example, after filling the invoice lines and before `package.Save()`:

```csharp
var summary = package.Workbook.Worksheets.Add("Summary");
summary.Column(1).SetWidth(24);
summary.Row().WriteCell("Invoice total").WriteFormula("SUM(Lines[Amount])");
```

Adding the sheet finishes the current stream of rows. You can write the new sheet with `Row()` or `Cells[...]`. Retrieve it again with `Worksheets["Summary"]`. `Workbook.SheetNames` lists the original worksheets followed by the new ones.

The name must be unique across all tabs, ignoring case. You cannot add a sheet when the workbook structure is protected. Tables, charts, pictures, pivot tables and comments still have to come from the original file.

## What comes from the template

Column widths, frozen panes, sheet protection, merged cells, validation and formatting rules, charts and pictures belong to the template. So do page setup, visibility and document properties. Changing any of these on a template sheet throws `NotSupportedException` at the call, with a message pointing you back to Excel.

`Cells[...]` does not work on a sheet opened with `Worksheets.Open`, whose rows stream past. To set single cells, open the sheet with [`Worksheets.Edit`](editing-workbooks.md); one package can edit some sheets and fill others.

A template saved as "Strict Open XML Spreadsheet" is refused: save it as an ordinary Excel workbook or template.

New cell styles are fine: `package.Workbook.Styles.Create(...)` appends to the template's style table without disturbing the existing styles. A style belongs to the workbook that created it, so create the styles for each copy you fill instead of keeping them in a static field; a style of another workbook is refused with an `ArgumentException`.

The filled copy appears at the output path when `Save()` completes. Until then, and if the package is disposed without saving, nothing is written there.

## Templates from people you do not know

`OpenTemplate` applies the same limits as `ExcelReader` to the template it loads (see [Reading workbooks](reading-workbooks.md#files-from-people-you-do-not-know)), so a workbook a user uploaded can be used as a template without it being able to exhaust memory. A template that goes over a limit is refused with an `InvalidDataException` naming the limit. The limits are on `PackageOptions.SourceLimits`:

```csharp
var options = new PackageOptions { SourceLimits = new ReaderOptions { MaxCellTextLength = 32_767, MaxLoadedPartBytes = 32 * 1024 * 1024 } };
using var package = ExcelPackage.OpenTemplate(uploadedTemplate, output, leaveOpen: false, options);
```

Two things to know. The packed file itself is held in memory while the package is open, so cap the upload size in your web framework as you would for any upload. And comments and processing instructions inside the XML of a sheet you fill are not carried over to the copy; Excel writes neither, so this only affects files hand-edited as XML.

Templates are parsed with DTD processing and external entities disabled, and the template file is never modified: `OpenTemplate` refuses to write to the same path it reads.
