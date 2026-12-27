---
title: "Streaming Excel (.xlsx) library for .NET"
description: "A zero-dependency, MIT-licensed .NET library for creating and reading Excel (.xlsx) files. Rows stream straight into the file with flat memory."
---

# SheetStream.NET

A zero-dependency, MIT-licensed .NET library for creating and reading Excel (`.xlsx`) files. Rows stream straight into the file, so 10 million cells write in seconds with flat memory.

```bash
dotnet add package SheetStream.NET
dotnet add package SheetStream.AspNetCore   # optional: one-line Excel downloads
```

## Five-minute tour

```csharp
using SheetStream;
using SheetStream.Styles;

using var package = ExcelPackage.Create("orders.xlsx");
var workbook = package.Workbook;
var header = workbook.Styles.Create(o => { o.Font.Bold = true; o.Fill.BackgroundColor = "#0A5FAD"; o.Font.Color = "#FFFFFF"; });

var sheet = workbook.Worksheets.Add("Orders");
sheet.AutoFitColumns();
sheet.FreezePanes(rows: 1);
sheet.LoadFromCollection(orders, new LoadOptions { HeaderStyle = header, TableName = "Orders" });

var chart = sheet.AddChart(ChartType.Column, "H2:P20");
chart.AddSeries(values: "C2:C13", categories: "A2:A13", name: "=C1");

package.Save();
```

`Save()` is what writes the file. Disposing a package without it writes nothing: `Dispose` also runs when your code throws half-way through, and a file that opens but holds half the rows is worse than no file. `ExcelPackage.Create(path)` builds the workbook in a temporary file beside the target and puts it in place only when `Save()` succeeds, so a failed export never destroys the report that was there before. The extension decides the kind of file: `Create("report.xltx")` makes an Excel template. If you forget the call, the analyzer that ships in the package says so at build time ([SS0004](analyzers.md#ss0004)).

If a step fails and your code catches the exception and goes on, `Save()` does not write a damaged file. After a sheet that could not be finished (a table with two headers of the same name, for example) or a save that failed, it throws an `InvalidOperationException` that names the original error, also available as its `InnerException`. Start again with a new package.

## Styles

Create each style once per workbook with `workbook.Styles.Create(...)` and pass it to as many cells as you like; two styles with the same settings are stored once. Three rules:

- **A style belongs to the workbook that created it.** It is an index into that workbook's style table, so using it in another workbook throws an `ArgumentException`. Do not keep styles in static fields: create them in the method that writes the workbook. `Styles.Default` is accepted everywhere.
- **At most 64,000 different cell styles and 206 custom number formats** per workbook, counting those of a template. Excel cannot open a workbook with many more, so creating the next one throws an `InvalidOperationException`. For colours that follow the value, use a conditional format instead of one style per value.
- **Conditional formats take a differential style**, from `workbook.Styles.CreateDifferential(...)`, which belongs to its workbook in the same way.

A cell without a style of its own takes the one of its row, and without that the one set with `sheet.Column(n).SetStyle(...)` before the first row.

Number formats are Excel's, in English form: `#,##0.00`, `dd/mm/yyyy`, `0.00 "kg"` with text in quotes. .NET formats such as `N2` or `C2` throw an `ArgumentException`.

## What cells hold

| You write | Excel gets |
|---|---|
| `DateTime`, `DateOnly`, `TimeOnly`, `TimeSpan` | A date, a time or a duration with a format that shows it, unless your style has a number format of its own |
| `DateTimeOffset` | Its date and time. A cell has no room for the offset: write that in a column of its own if it matters |
| A date before 1900 | Text such as `1856-07-10`; Excel has no such dates |
| `long`, `ulong`, `decimal` | A number. Excel keeps 15 digits, so the last ones of a longer id become zeros: write such ids as text, `WriteCell(id.ToString())` |
| A list or an array | Refused, because a cell holds one value. `WriteCells` writes several |

## Links

`row.WriteHyperlink(text, url)` and `sheet.AddHyperlink(...)` take web, mail and file addresses, relative paths and Windows paths. Spaces and other characters that a link cannot hold are encoded. An address that cannot be stored, such as `http://`, throws an `ArgumentException` and leaves the row as it was, so you can write the text without a link. Excel opens links of up to 8,192 characters, and up to 2,084 for a place in the workbook.

## Values from people you do not know

A string is always written as text, whatever it starts with, so a user's `=1+1` is shown and not calculated. Two things need care: never build a formula from a user's text, and check the address of a link that a user gives (allow `http` and `https`, say), because a link to `file://server/share` can make Windows sign in to that server. [SECURITY.md](https://github.com/P4Software/SheetStream.NET/blob/main/SECURITY.md) has an example.

## Tables and merged cells

`sheet.AddTable("Sales", "A1:C101")` makes a table of a range whose first row is the header. Excel is strict about both features, so SheetStream refuses what Excel could not open:

- **The header cells are the column names.** Add the table before writing the header row and the names are taken from it. Numbers, dates and booleans in the header become the text they show. Names must be different from each other and at most 255 characters. If you pass `columnNames` as well, the header row must hold the same texts.
- **Merged ranges cannot overlap** each other or a table; `MergeCells` and `AddTable` throw an `ArgumentException`.

## Formulas and cached results

Write formulas in English form whatever the language of Excel: `SUM(A1,B1*1.21)`, with English function names, `,` between arguments and `.` in decimal numbers. Excel shows them in each user's own form. A formula Excel could not open throws an `ArgumentException` when it has one of these mistakes:

- `;` between arguments;
- a decimal comma, as in `A1*1,21`;
- a parenthesis, bracket, brace or quote without its partner;
- an operator without a value beside it, as in `A1+` or `A1**B1`, or two values without an operator, as in `A1 5`.

**Take care with decimal commas inside a function.** `SUM(A1*1,21)` is a valid formula: it adds `A1*1` and `21`. SheetStream cannot know that you meant 1.21, so the file opens and shows a wrong result. When you build formulas from numbers in C#, format them with `CultureInfo.InvariantCulture`. SheetStream does not know the functions either: a misspelled name shows `#NAME?`, and a function with too few or too many arguments, such as `ROUND(A1)`, still gives a file Excel cannot open.

`row.WriteFormula("SUM(C2:C101)")` writes the formula and asks Excel to calculate on open. Viewers that do not calculate (file previews, Quick Look, many mobile and web viewers, `ExcelReader`) show such a cell blank unless the file also carries the result. Turn on `sheet.CacheFormulaResults()` before the first row and SheetStream computes the result itself when the formula is simple enough: numbers, references to cells already written on the same sheet, ranges, `+ - * /`, `%`, parentheses and `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `ROUND`, `ABS`. Anything else (other functions, other sheets, rows not yet written, a range with an error in it, a division by zero, a result so close to zero that Excel may round it, a formula nested more than 64 levels deep) is written exactly as before, without a value; a wrong value is never written. A running total such as `SUM(A$1:A500)` in every row costs no more than the row. The sheet keeps about 8 bytes per numeric cell to do this, which is why it is opt-in. When you already know the result, `WriteFormula(formula, cachedValue)` stores it directly.

## Large exports

Nothing needs switching on: rows are written as you produce them, so memory does not grow with the row count. Two things are held until the file is saved, the style table and the shared string table (see [How text is stored](#how-text-is-stored): with the default settings only the columns whose values repeat feed it). The shared string table stops growing at `PackageOptions.MaxSharedStringChars` (16,000,000 by default, a few tens of megabytes); after that, strings it has not seen are written inline in the sheet and strings already in it stay shared. An export of millions of unique strings therefore stays flat. `PackageOptions.CompressionLevel = CompressionLevel.Fastest` roughly halves the write time in exchange for larger files. How much larger depends on the runtime: about a quarter on .NET 8 and about 80% on .NET 10 in our measurements, because newer runtimes compress less at that level. To keep files small, a cell in the column right after the previous one is written without its address (`r="B2"`), which the file format allows. Excel, ExcelReader, EPPlus, ClosedXML, ExcelDataReader and NPOI's XSSF reader read such cells correctly (we checked them on 2026-11-16), but some tools cannot: MiniExcel 1.46.0 puts a value that follows a gap in the wrong column, NPOI's event (SAX) reader gets no address for the cell, the Excel ADO / OleDb provider fails with "System resource exceeded", and Open XML SDK code that reads `Cell.CellReference` gets `null`. (Microsoft Spreadsheet Compare has been reported to need the address; we have not checked it.) If you need one of them, set `PackageOptions.WriteCellReferences = true` and every cell is written with its address, at the cost of a larger file and a slower write.

## How text is stored

A text cell can be stored in the .xlsx in two ways: once in a workbook-wide list (the shared string table), with the cell holding only its number, which is what Excel itself writes; or inside the cell ("inline"). Excel and `ExcelReader` show the same text either way. Only the file layout, the write speed and the memory differ. Some third-party readers do not treat the two layouts alike: openpyxl (and pandas through it) shows the `_xHHHH_` escapes that a file uses for control characters, and for a literal `_xHHHH_` in inline text, as characters of the text. Under `Auto`, text that needs such an escape is kept in the table even in a column that is written inline, because openpyxl does decode the escape of a literal `_xHHHH_` (`_x005F_`) in the table (checked with openpyxl 3.1.5). `PackageOptions.StringStorage` chooses:

| Value | What it does | Choose it when |
|---|---|---|
| `Auto` (default) | Decides column by column while the sheet is written. The first cells of each column are looked up in the table and counted: a column in which none of the first 128 cells repeats looks unique and is written inline from then on, without being hashed or remembered; any other is judged after 512 cells. A column whose values repeat (at least 5% of the sample) and are worth sharing (the repeated texts average 16 characters or more, or the sample holds 200 or more different values) keeps using the table. Every other column that repeats, such as short values from a small set like a status or a country, is written inline. A column that looked unique is looked at twice more, over 512 cells starting at its 512th and again at its 8,192nd, because it may repeat among thousands of different values (customer or product names): too far apart to show in its first cells, and too far apart for the zip compressor to fold away. A look counts how many of its cells repeat a text the column already put in the table, estimates from that how many different values the column has, and shares the column if those values together (their number times their average length) are more than 24 KB, which is about what the compressor can still see of the column. A shared column that stops repeating (under 2% over 4,096 cells) is written inline from then on. A sheet of fewer than 128 rows is stored exactly as `Shared` stores it. | Nearly always. It is the fastest and the lightest on memory. On our 100,000-row test sheets (ids, e-mail addresses, notes, names, statuses, countries) its files were 12% to 22% smaller than `Shared`'s on the two text-heavy ones and within 1.2% of an always-inline writer's. A column that repeats among many thousands of values, such as 20,000 different codes in 100,000 rows, is found by the looks and ends up as small as `Shared`'s (the same size to the kilobyte in our test, at 25 and at 80 characters per value) |
| `Shared` | Every text goes through the table, which is what SheetStream did before this setting existed. | You want the file to be laid out the way Excel lays it out, or a sheet dominated by short repeated texts (hundreds of thousands of status, country or category cells) must open as quickly as possible in Excel: it opened 15% to 30% faster than the same sheet stored inline in an informal test of ours on a workstation, at the price of a slower write and a table held in memory until the save. Choose it too when the file must be as small as it can be for text that repeats among thousands of values |
| `Inline` | Every text is written in its cell and no table is built. The same as `UseSharedStrings = false`, which still works and wins over this setting. | Memory must be flat and the data is known not to repeat |

The text of a column is judged from its first cells and, if it looked unique, from two more looks, so a column that starts as unique text and starts repeating further down is shared only if the repeats show up by its 8,700th cell, and only if they are not so scarce that they hide in the look (a column that draws from more than about 100,000 different values has too few repeats to see). Until then, and for any column the looks do not share, the file is larger than `Shared` would make it, never larger than a writer that always writes inline; set `StringStorage.Shared` for such data. Values that the compressor folds away stay inline whatever the number of cells: in our test, 1,920 customer names of 13 characters, built from 48 first names and 40 last names, made a 5% larger file and a slower write when they were shared than when they were written inline (at the default zip level), because the compressor finds the same few dozen words again and again. Sampling puts at most 512 texts per column into the table, and a column of unique text 1,152 (128 first, then the two looks), and the table never grows past `PackageOptions.MaxSharedStringChars`. The bookkeeping is one small record per column that holds text (at most 16,384 of them, about 650 KB for the widest sheet Excel allows), whatever the number of rows.

## Files left behind

`Create`, `OpenTemplate` and `Edit` build the workbook in a file named `~ss*.tmp` beside the target. It is removed when the package is disposed, so keep the `using`. A process that is killed half-way can leave one; it can be deleted.

## Versions and compatibility

Before 1.0, a new minor version (0.8, 0.9) may change behaviour, and a patch (0.8.1) only corrects it. For both:

- Everything that can change what an existing program gets is listed under **Breaking changes** in the [changelog](https://github.com/P4Software/SheetStream.NET/blob/main/CHANGELOG.md). That includes the layout of the files when it matters to other programs that read them, and not only the API.
- Public members are not removed without notice: they are marked `[Obsolete]`, with what to use instead, for at least one minor version. Every release is compared with the one before it by a tool.
- The package works on .NET Framework 4.7.2 and later and on .NET 8 and later. Dropping one of these is a breaking change.

## Where to go next

- [Migrating from EPPlus](migrating-from-epplus.md): a real exporter converted line by line.
- [Migrating from ClosedXML](migrating-from-closedxml.md): the same export in both libraries, and what each is better at.
- [Reading workbooks](reading-workbooks.md): rows, objects and DataTables, and the limits that make uploaded files safe to read.
- [Filling templates](templates.md): design in Excel, fill from code.
- [Editing existing workbooks](editing-workbooks.md): open a small workbook, change cells, save.
- [Pivot tables](pivot-tables.md): pivots over a table or range, refreshed when Excel opens the file.
- [Trimming, Native AOT and the source generator](aot-and-source-generator.md): object mapping without reflection.
- [Analyzers](analyzers.md): build-time warnings for the streaming rules.
- [Gap analysis versus EPPlus 8](gap-analysis-epplus-8.md): area by area, where SheetStream.NET is ahead, where it is not, and the order the gaps close.
- [A 98 KB spreadsheet that takes 400 MB](small-file-large-memory.md): how a small upload can exhaust a server's memory, what the 0.5.0 fix missed, and what changed in 0.6.0.
- [API reference](api/SheetStream.yml): every public type, generated from the source.
- [Benchmarks](https://github.com/P4Software/SheetStream.NET/tree/main/benchmarks): reproducible comparisons with EPPlus, ClosedXML, MiniExcel and NPOI.

## Design in one paragraph

SheetStream writes each worksheet directly into the zip archive as the rows arrive, so it never builds the workbook in memory. That buys flat memory and speed, and costs random access: rows are written in ascending order, one sheet at a time, and layout that Excel stores before the data (column widths, frozen panes) is declared first. Sheets that need random access can use `sheet.Cells[row, column]`, which keeps that sheet in memory, and open for changes, until `Save()`. A workbook that exercises every feature is validated against the ECMA-376 schema in CI, and pivot tables are also checked by opening them in Excel itself (`tests/excel-check-pivot.ps1`).
