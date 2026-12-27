---
title: "Roslyn analyzers (SS0001-SS0005)"
description: "Roslyn analyzers that ship in the SheetStream.NET package and warn at build time when layout, row order or write mode break the streaming rules."
---

# Analyzers

SheetStream streams each worksheet straight into the file. That is what makes it fast, and it is also why a few
things must happen in a fixed order: layout before rows, rows ascending, one write mode per sheet. The library
throws `InvalidOperationException` when the order is wrong, but an exception at run time, often on a server, is a
poor place to learn a rule.

The SheetStream package therefore ships a Roslyn analyzer. It runs inside the compiler and the IDE and shows the
rules below as warnings while you type, with a message that says what to change. There is nothing to
install: `dotnet add package SheetStream.NET` is enough, and the analyzer adds nothing to your application's output.

| Id | Title | What it catches |
|---|---|---|
| [SS0001](#ss0001) | Layout setting after rows were written | `Column()`, `Columns()`, `FreezePanes()`, `TabColor`, `ShowGridLines`, `Zoom`, `RightToLeft`, `PageSetup.FitToWidth` / `FitToHeight` used after `Row()` or `LoadFrom*()`, and `AutoFitColumns()` itself when it comes after them |
| [SS0002](#ss0002) | Row() and Cells[] used on the same worksheet | A sheet written through both `Row()` streaming and `Cells[...]` random access |
| [SS0003](#ss0003) | Rows must ascend | `Row(3)` after `Row(5)` on the same sheet |
| [SS0004](#ss0004) | Package is never saved | A package created in a method that never calls `Save()` on it, so no workbook is written |
| [SS0005](#ss0005) | Row writer used after the next row was started | Cells written through a variable that holds an earlier row, which land in the current one |

All five are warnings in the `SheetStream` category.

## How sure the analyzer is

The analyzer only reports what it can prove from the code in one method: the two calls use the same local
variable or parameter, and the earlier one is certain to have run before the later one (same block, or an
enclosing block, with no `if`, loop, `try`, lambda or `??` in between that could skip it). When the order depends on
a branch or a loop, or the sheet lives in a field, it stays quiet rather than guess. A missed warning still ends in
the usual run-time exception; a wrong warning would make you distrust the right ones, so the analyzer errs on the
side of silence.

<a id="ss0001"></a>

## SS0001: Layout setting after rows were written

The OpenXML schema stores column widths, frozen panes, tab colour, gridlines, zoom, right-to-left and the
fit-to-page switch *before* the sheet data. SheetStream writes that header with the first row, so changing these
afterwards has nowhere to go.

Before:

```csharp
var sheet = workbook.Worksheets.Add("Orders");
sheet.LoadFromCollection(orders);
sheet.FreezePanes(1);              // SS0001
sheet.Column(1).SetWidth(20);      // SS0001
```

After, either set the layout first:

```csharp
var sheet = workbook.Worksheets.Add("Orders");
sheet.FreezePanes(1);
sheet.Column(1).SetWidth(20);
sheet.LoadFromCollection(orders);
```

or let `AutoFitColumns()` defer the header until the sheet is saved, which also lets the widths follow the data:

```csharp
var sheet = workbook.Worksheets.Add("Orders");
sheet.AutoFitColumns();
sheet.LoadFromCollection(orders);
sheet.FreezePanes(1);              // fine: the header is written at save time
```

This works only when `AutoFitColumns()` comes before the first row, because it measures the rows as they pass. After
rows it throws, and is reported as SS0001 too.

Sheets written through `Cells[...]` buffer everything until save, so the rule does not apply to them either.
Settings that live after the data (`AutoFilter`, `MergeCells`, protection, validation, conditional formats, print
margins, orientation) can be set at any time and are never reported.

<a id="ss0002"></a>

## SS0002: Row() and Cells[] used on the same worksheet

A sheet is either streamed forward-only through `Row()` and `LoadFrom*()`, or kept in memory and written in order
at save time through `Cells[row, column]`. The first `Cells` access on a streamed sheet, or the first `Row()` on a
buffered one, throws.

Before:

```csharp
var sheet = workbook.Worksheets.Add("Orders");
sheet.LoadFromCollection(orders);
sheet.Cells[1, 1].Value = "Total";   // SS0002
```

After, pick one mode per sheet. For a streamed sheet, write the extra cell as a row:

```csharp
var sheet = workbook.Worksheets.Add("Orders");
var result = sheet.LoadFromCollection(orders);
sheet.Row(result.LastRow + 1).WriteCell("Total").WriteFormula($"SUM(B2:B{result.LastRow})");
```

or, when the layout really is random access and the sheet is small, use `Cells` for all of it:

```csharp
var sheet = workbook.Worksheets.Add("Summary");
sheet.Cells[1, 1].Value = "Total";
sheet.Cells[1, 2].Formula = "SUM(Orders!B:B)";
```

<a id="ss0003"></a>

## SS0003: Rows must ascend

Rows stream in ascending order; a row index that has already been passed cannot be written. The analyzer checks
integer literals only (`Row(5)` then `Row(3)`), since those are the cases it can be certain about.

Before:

```csharp
var sheet = workbook.Worksheets.Add("Report");
sheet.Row(5).WriteCell("Body");
sheet.Row(3).WriteCell("Title");   // SS0003
```

After, write in order:

```csharp
var sheet = workbook.Worksheets.Add("Report");
sheet.Row(3).WriteCell("Title");
sheet.Row(5).WriteCell("Body");
```

or switch that sheet to random access when the order is genuinely data-driven:

```csharp
var sheet = workbook.Worksheets.Add("Report");
sheet.Cells[5, 1].Value = "Body";
sheet.Cells[3, 1].Value = "Title";
```

<a id="ss0004"></a>

## SS0004: Package is never saved

```csharp
using var package = ExcelPackage.Create("report.xlsx");   // SS0004
package.Workbook.Worksheets.Add("Data").Row().WriteCell("Hello");
// The method ends here. No file is written.
```

A package finishes its workbook only when `Save()` is called. Disposing it does not save: `Dispose` also runs when
the code building the workbook throws half-way, and a file that opens but holds half the rows would be worse than
no file. Code that forgets the call therefore runs without any error and produces nothing, which is easy to miss
until someone asks where the report is.

The fix is one line at the point where the workbook is complete:

```csharp
using var package = ExcelPackage.Create("report.xlsx");
package.Workbook.Worksheets.Add("Data").Row().WriteCell("Hello");
package.Save();
```

The rule looks at a local variable that is initialised with `new ExcelPackage(...)`, `ExcelPackage.Create(...)`,
`ExcelPackage.OpenTemplate(...)` or `ExcelPackage.Edit(...)`, and reports it when the method never calls `Save()`
on it. It stays quiet as soon as the package is handed to anything else: passed as an argument, returned, stored
in a field or another variable. Code elsewhere may save it then, and that code is out of the rule's sight. A
`Save()` through `workbook.Package` counts, and one anywhere in the method, including inside a branch, a lambda or a local function, is enough.
`ExcelPackage.CreateBytes` and `ExcelResults.Excel` save for you and are never reported.

A package opened with `Edit` only to look at it is reported as well. Use `ExcelReader` for that: it needs no `Save()` and
no second copy of the file.

<a id="ss0005"></a>

## SS0005: Row writer used after the next row was started

```csharp
var title = sheet.Row();
var header = sheet.Row();
title.WriteCell("Orders");         // SS0005: lands in row 2
```

`Row()` returns the same writer for every row of a sheet, because rows are written one after the other. A variable that
holds an earlier row therefore writes into the row that is open now. Finish each row before starting the next:

```csharp
sheet.Row().WriteCell("Orders");
var header = sheet.Row();
```

or use `Cells[row, column]` for that sheet, which takes any order.

## Suppressing a warning

The analyzer is meant to be right every time it speaks, so a warning usually means the code will throw. If you do
need to silence one, the standard mechanisms apply.

For one statement:

```csharp
#pragma warning disable SS0001 // header is deferred by an AutoFitColumns() call in another method
sheet.FreezePanes(1);
#pragma warning restore SS0001
```

For a member or type:

```csharp
[System.Diagnostics.CodeAnalysis.SuppressMessage("SheetStream", "SS0002:Row() and Cells[] used on the same worksheet", Justification = "The two calls never run in the same export")]
```

For a whole project, in `.editorconfig`:

```ini
[*.cs]
dotnet_diagnostic.SS0001.severity = none      # or suggestion, warning, error
dotnet_diagnostic.SS0002.severity = error
```

To turn the rules into build errors, set the severity to `error` the same way, or add `SS0001;SS0002;SS0003;SS0004;SS0005` to
`<WarningsAsErrors>` in the project file.

## Not what you expected?

If a warning fires on code that runs fine, or does not fire on code that throws, please open an issue at
<https://github.com/P4Software/SheetStream.NET/issues> with the snippet. False positives are treated as bugs.
