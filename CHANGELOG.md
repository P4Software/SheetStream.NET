# Changelog

All notable changes to SheetStream. Versions follow [Semantic Versioning](https://semver.org/); what that means before 1.0 is in the [compatibility policy](https://p4software.github.io/SheetStream.NET/index.html#versions-and-compatibility).

## Unreleased

### Breaking changes

- **`Worksheets.Add` now appends a worksheet in `OpenTemplate` and `Edit`.** It used to throw `NotSupportedException`. The original tabs keep their positions, and `Workbook.SheetNames` includes the new worksheets at the end. A protected workbook structure still prevents adding sheets.

## 0.8.0 (2026-12-27)

### Breaking changes

- **`Read<T>` refuses values it used to change.** Text such as `1,5` was read as 15; it now throws `FormatException`, and so do a number with decimals for an integer member (3.5 became 4) and a number that is no value of an enum without `[Flags]`. Group separators are accepted where they group (`1,234.50`). To read numbers and dates that were typed as text in another notation, set the new `ReaderOptions.Culture`.
- **`Read<T>` throws when no header matches.** A title above the headers, or headers in another language, gave zero records and no error. The `FormatException` lists the headers found. Blank rows above the header are skipped, and of two columns with the same header the first is read, where it used to depend on the row.
- **`DateTimeOffset` members read with offset zero.** A cell holds no offset; the reading machine's was used, so one file gave different moments on different servers.
- **`ExcelReader` refuses more kinds of damaged file** with `InvalidDataException`: a file without sheets (a .docx, say), two sheets with one name or one part, a row number outside Excel's range, a text cell that points outside the table of texts, and a missing styles part. They used to give no sheets, wrong row numbers, or empty cells without a word.
- **`DateOnly` and `TimeOnly` are written as dates and times** on .NET 8 and later. They were written as US-format text (`04/03/2026`, seconds dropped), which `Read<T>` could not read back. It now can.
- **Settings that did nothing now throw.** Changing a table, chart, validation, pivot table or page setup after its sheet is written, or a column after the first row, was ignored; it throws `InvalidOperationException`. On a sheet that fills a template or is edited, everything that comes from the file and cannot be changed there (tables, charts, comments, merges, filters, validation, conditional formats, protection, page setup, visibility, document properties, defined names) throws `NotSupportedException` at the call.
- **Values Excel cannot open are refused where they are given,** with `ArgumentException`: number formats (`N2`, `0.00 kg` without quotes, `[Rojo]0`), font names over 31 characters and sizes outside 1 to 409, formulas over 8,192 characters, table and defined names such as `R1Data`, `C19Cases` or `TRUE`, a header or footer over 255 characters, page margins, scales and frozen panes outside the sheet, two comments on one cell, and sheet names with control characters. The number format check was compared with Excel 16 on more than 3,000 formats. .NET formats such as `C2` and `P0` are refused too, though Excel opens some of them, because they do not show what a .NET developer expects.
- **A column's style applies to the cells written into it,** as the documentation said. Cells without a style of their own, in a row without one, take it; it used to affect only cells that were never written.
- **A collection whose items have no columns is refused.** `LoadFromCollection` with numbers, text or dates wrote headers such as `Length`, or empty rows. Items of different types in one collection, and a first item that is null in a collection of `object`, are refused as well.
- **A list or an array is refused as the value of one cell.** It was written as `System.Collections.Generic.List...`.
- **Dates before 1900 are written as text** (`1856-07-10`). Excel has no number for them and showed `########`. In a workbook that counts from 1904 the limit is 1904.
- **`Cells[...]` on a sheet opened with `Worksheets.Open` throws** and points to `Worksheets.Edit`. Setting one cell there erased the rest of its row.
- **`ExcelPackage.Edit(path)` does not overwrite a file that someone else changed in the meantime:** `Save` throws `IOException`. Set `PackageOptions.OverwriteChangedFile` to replace it anyway.
- **A cell that shows part of the result of an array formula cannot be changed on its own,** as in Excel, which would have put the result back. Changing the formula's own cell empties the rest of its range.
- **A chart sheet cannot be opened with `Worksheets.Edit` or `Open`.** It appeared as an empty sheet, and what was written into it was ignored by Excel.

- **`ReadDataTable` leaves out rows without a value.** Rows that a sheet keeps only for their height or borders gave records full of `DBNull`.
- **One `ExcelReader` used by two threads at the same moment throws `InvalidOperationException`.** It gave errors about damage in a good file, or rows of another sheet. Open a reader for each thread. Rows asked for after the reader is disposed throw `ObjectDisposedException`.
- **Generated mappers set `init`-only properties when reading.** With `[SheetRow]`, they stayed empty, or no row was read at all. Column headers of such properties are now matched, as they are without the generator.
- **Projects that treat warnings as errors may see new ones:** the rules SS0005 and SSG006 to SSG008 below, and SS0001 for `AutoFitColumns()` or layout after `LoadFromArrays`, `LoadFromDataTable` and the other `LoadFrom` methods.

### Added

- **Analyzer rule SS0005** reports a row writer that is used after the next row was started. Its cells land in the wrong row.
- `Worksheet.AutoFilter("A1:D1")` takes a range, as the other methods do.
- `Read<T>`, `ReadAsync<T>`, `ReadDataTable` and `ReadDataTableAsync` take the position of a sheet as well as its name.
- **Links are encoded for you.** `WriteHyperlink` and `AddHyperlink` take addresses with spaces, quotes, braces and letters of any alphabet, and Windows paths (`C:\Reports\q4.pdf`, `\\server\share\q4.pdf`), as Excel does. They threw, in the middle of an export. An address that cannot be stored still throws, and leaves the row as it was.
- **Several sheets can be edited at the same time.** Sheets opened with `Worksheets.Edit` or filled through `Cells[...]` stay open, for reading and writing, until `Save`; opening the next one used to close them. Sheets written with `Row()` are still written one after the other.
- `Workbook.SheetNames`, also for the sheets of a file that is edited or filled, `Worksheets["name"]` and `Worksheets.Open(index)`.
- `ExcelCell.HasFormula`.
- `Worksheet.FirstDataRow`, for a template without a table in which titles, headers and data are written without a gap.
- `OpenTemplate` and `Edit` from a file to a stream, and `AddPicture` from a stream.
- `LoadOptions.StartRow` loads below the rows a template already has, for example under its header.
- `PageSetup.EscapeText` for text that holds `&` in a header or footer.
- `RowWriter.WriteCell` takes `char` and `ulong`.

### Fixed

- **Durations keep their last tick.** About 7% of whole-second durations read one tick short, so 11 seconds showed as 10.
- **.NET Framework: a workbook can be written to an output that cannot seek**, such as the response of a web request. It threw `NotSupportedException`.
- **.NET Framework: every `double` reads back as the number that was written.** A few came back changed in the last digit.
- **Results stored by `CacheFormulaResults` are the ones Excel shows.** `SUM`, `MIN`, `MAX` and `AVERAGE` skipped cells with an error, where Excel shows the error; results around zero, `ROUND` with extreme digits and numbers of more than 15 digits could differ. What cannot be told with certainty is left for Excel to calculate. Compared with Excel 16 on 764 formulas.
- **Running totals with `CacheFormulaResults` are fast.** 80,000 rows of `SUM(A$1:A80000)` take half a second instead of twelve.
- **`ExcelPackage.Create("name.xltx")` writes an Excel template.** It wrote an ordinary workbook under that name, which Excel does not open; the same went for `.xlsm` and `.xltm`.
- **A picture that is added many times is stored once.**
- **A row that is refused can be started again,** and a call that throws leaves the row where it was.
- Text such as `_x0041_` directly before a control character is no longer changed.
- `LoadOptions.ColumnStyles` is keyed by the header, as documented now, and `DataTable` columns by caption.
- A chart series name that starts with `=` but is no reference, a validation without a rule and similar slips are refused where they are made.
- **`[SheetRow]` works with C# 8 on .NET Framework,** with members named after keywords, `required` members of structs, obsolete members and types whose names differ only in case. One such type used to switch off the generator for the whole project.
- **Analyzers:** no more false warnings for code in local functions, for `AutoFitColumns()` chained to `Worksheets.Add`, for a package saved through `Workbook.Package`, or for values swapped between two sheets.
- **On Linux and macOS** two files whose names differ only in case are two files, and a file that is replaced keeps its permissions.
- Messages say where: the sheet and cell of a text that is too long, the folder that does not exist, what a file is when it is not an .xlsx (protected by a password, .xls, .xlsb, Word), and that a sheet is full.
- `MaxCellTextLength` counts the characters of the text and not those of its encoding, so 32,767 takes every cell Excel writes.
- The web sample answers 400 for a number of rows that does not fit.
- **A `float` is written with its own digits.** 19.99f appeared in Excel as 19.98999977.
- **A date read into a text member is ISO text**, as `ExcelRow.GetString` gives, and no longer `12/09/2025`.
- **Plain numbers read as dates follow the workbook's date system**, also when it counts from 1904.
- **Date formats that Excel for Chinese, Japanese, Korean and Thai stores without a code are recognised as dates.**
- **A number at the very edge of the range of dates** reads as the number; it threw `ArgumentException`.
- `Read<T>` reads `Uri` members, and a `char` member that holds a space.
- **Workbooks saved as "Strict Open XML Spreadsheet" can be read.** They appeared to have no sheets. `Edit` and `OpenTemplate` refuse them and say how to save them.
- **Form controls no longer add empty rows** after the last row of a sheet.
- A cell stored as an ISO date keeps its clock, whatever the machine's time zone, and one that holds only a time no longer gets today's date.
- Part names are found whatever their case.
- Exception messages quote text from a file shortened and on one line.
- **Items typed `object` or `dynamic` get their columns from the first item.** The sheet was empty.
- `LoadFromAsyncEnumerable` returns the headers and the table, as `LoadFromCollection` does.
- **A table that cannot be made is reported before any row is read,** and a refused table no longer keeps its name taken.
- Columns inherited from a base class come before those of the class itself in every case, and a property hidden with `new` appears once.
- **A template's formulas survive when the row they were filled down from is replaced.** Excel stores such a formula once, in its first cell; Excel then refused the file, and lost the formulas when it repaired it. The remaining cells now get the formula themselves. When editing, each of these cells reports its own formula (it was null), and the first cell can be changed (it threw).
- **The ranges of a template grow with the data in every order of filling.** When title fields or the header row were written before the lines, the table kept its size and totals over it were wrong, without a word. Each range is now looked at on its own. A block written after a gap, such as a footer, is no longer counted as data.
- **Dropdowns fed from another sheet, data bars, the print area, named ranges and charts over the data grow too.** Only tables, filters and plain rules did.
- Sheets edited in one workbook can rename table columns in any order.
- A row with only a height below a table no longer keeps the table from growing over appended rows.
- Workbooks without a styles part can be edited and filled.
- Editing a sheet whose cells carry certain extension markup no longer writes a damaged file.
- `Save` can be called again after it refused a workbook in which every sheet is hidden.
- Comments in the last rows and columns of a sheet no longer make a file Excel refuses.

### Security

- **A small file could cause work out of proportion to its size** by listing many sheets on one part, or many names for one compressed block. Both are refused when the file is opened, for reading, editing and templates.
- **A sheet with a single cell in the last column of each row** no longer costs an array of 16,384 entries per row.
- `ExcelReader.SheetNames` is one list; reading it in a loop over many sheets took quadratic time.
- A file that lists more than 100,000 parts, or two parts with one name, is refused when it is opened.
- **Temporary files can be read only by the account that runs the program,** also on Linux and macOS, and the system deletes them when the program stops.
- The documentation says what to do with [values from people you do not know](https://p4software.github.io/SheetStream.NET/index.html#values-from-people-you-do-not-know).
- Releases are published only after the tests on Windows, .NET Framework, ARM64 and macOS and the native code check, and the tool that lists their contents no longer runs with permission to sign.

## 0.7.4 (2026-12-26)

### Fixed

- **Formulas with a missing value or operator are refused.** `A1+`, `*A1`, `SUM(A1,*B1)`, `A1**B1`, `A1=>B1`, `A1 5` and a bare `=` throw `ArgumentException` with a message that says what is missing and where. Excel could not open the file, or, for some defined names, turned the name into `#REF!`. Signs (`A1*-1`, `--A1`), percentages, arguments left out (`IF(A1>0,,5)`), intersections (`A1:B1 B1:C1`) and fractions (`1 1/2`) are fine. The check covers `WriteFormula`, `Cells[...].Formula`, conditional formats, validation and defined names, not formulas already in a workbook you edit or fill.

## 0.7.3 (2026-12-26)

### Fixed

- **Formulas with a decimal comma are refused where it can be told.** `A1*1,21` has to be written `A1*1.21`; Excel could not open the file. The call throws `ArgumentException`. Ranges joined by a comma, as in `LARGE((A1:B1,A2:B2),1)`, are fine. **Directly inside a function a decimal comma cannot be recognised:** `SUM(A1*1,21)` is a valid formula that adds 21, so it is written as it is and gives a wrong result.
- **Formulas with unpaired parentheses, brackets, braces or quotes are refused**, and so are empty parentheses that belong to no function. Excel could not open the file, except for a defined name with an unclosed parenthesis, which it turned into `#REF!`. The message says what is missing.

Both checks cover `WriteFormula`, `Cells[...].Formula`, conditional formats, validation and defined names. Formulas already in a workbook you edit or fill are not checked.

## 0.7.2 (2026-12-26)

The cases in which 0.7.1 still wrote a workbook Excel refuses to open while `Save()` reported success. Where the library now throws, the file could not be opened in Excel before; other programs may have read it.

### Fixed

- **Overlapping merges are refused.** `MergeCells` throws `ArgumentException` naming both ranges when a range shares a cell with an earlier merge. Merging the same range twice does nothing the second time. A merge that touches a table is refused too, whichever of the two comes first.
- **Formulas with `;` between arguments are refused.** A file stores formulas in English form (`SUM(A1,B1)`), also when the user's Excel shows `SUMA(A1;B1)`. `WriteFormula`, `Cells[...].Formula`, conditional formats, validation and defined names throw `ArgumentException` and say so. A semicolon inside text, a sheet or column name or an array constant (`{1;2}`) is fine.
- **Table headers that are not text are written as text.** A number, date or boolean in the header row of a table is stored as the text it shows (`2026`, `Mar 2026`, `TRUE`), with its style, as Excel does when a range becomes a table. Dates without a format of their own become `2026-03-09`. Month and day names are English.
- **Table headers must match the column names.** When `columnNames` is passed to `AddTable` before the header row is written, `Save()` throws `InvalidOperationException` if a header cell is missing or holds another text. A header of more than 255 characters is refused, and so is a formula in a header cell unless its result is given as text.
- **Editing the header cell of a table renames its column.** In `Edit`, and when a filled template's header row is rewritten, the table's column names now follow the cells. Formulas that use the column (`Sales[Qty]`) get the new name throughout the workbook: on every sheet, in defined names, calculated columns and totals, as in Excel. One order matters: a sheet that was already written cannot be changed, so open the table's sheet before sheets whose formulas use it. Otherwise `Save()`, or opening the next sheet, throws `InvalidOperationException` and says which sheet it is. An empty or repeated header is refused.

### Changed

- **A sheet with a very large relationships part can be filled as a template.** Only its tables are looked up, so the part no longer counts against `MaxLoadedPartBytes`.

## 0.7.1 (2026-12-25)

A reliability release. Most of these problems ended in a workbook Excel refuses to open while `Save()` reported success. Where the library cannot write what was asked, the call now throws and says what to do instead; code that never met the problem is not affected.

### Fixed

- **An `async` builder without a cancellation token is awaited.** `ExcelResults.Excel("x.xlsx", async wb => ...)` compiled as `async void`: the client got an empty workbook, and the rest of the builder then failed on another thread, which ends the process. `ExcelResults.Excel` and `Results.Extensions.Excel` have a new overload that takes a `Func<Workbook, Task>`, so the same code now works. `ExcelPackage.CreateBytes(async wb => ...)` had the same fault; it now gives a compiler warning that names `CreateBytesAsync`, and throws `InvalidOperationException` when the builder has not finished. Code built against an earlier version must be compiled again to benefit.
- **Decimals read on .NET 11 have no binary noise.** From .NET 11 on, the runtime converts a double to a decimal with every binary digit, so a cell holding 1.1 was read into a `decimal` property as 1.1000000000000000888178419700. `Read<T>` now rounds to 15 significant digits itself, which gives the values .NET 8 and .NET 10 gave.
- **Dates written into a workbook that counts from 1904 keep their day.** Rows streamed into such a template (`Row().WriteCell`, `LoadFrom*`), and a `DateTimeOffset` set through `Cells`, were four years and a day late. They now use the workbook's own date system.
- **A sheet that cannot be finished makes `Save()` fail.** When adding the next sheet threw (a table whose header texts are missing or repeated, for example) and the caller went on, the workbook was saved with a damaged sheet. The package now refuses further sheets and `Save()`, and the exception carries the original failure as its `InnerException`, as it now also does after a failed save.
- **A style of another workbook is refused** with an `ArgumentException`, wherever a style is accepted. A style is an index into its own workbook's style table, so one kept in a static field showed some other format in the next workbook, or made Excel refuse the file. **This can surface in code that seemed to work** because the indexes happened to agree: create the styles again for each workbook. The default style is accepted from anywhere.
- **Line breaks and tabs in table headers, validation messages and tooltips are kept.** They were written raw in XML attributes, where every parser reads them as spaces. A table with a line break in a header (Alt+Enter in Excel) could not be opened, because the column name no longer matched its cell.
- **A pivot table field can be placed once** among the rows, columns and filters; a second placement throws `ArgumentException`. Excel refuses such a workbook. The field can still be a data field too.
- **A copy is declared as the type its extension says.** Filling an `.xltx` into an `.xlsx`, or editing an `.xlsm` into an `.xlsx`, kept the source's type, and Excel refuses a file whose type and extension differ. A path decides by its extension; `OpenTemplate` to a stream makes a template into a workbook; editing in place or from stream to stream keeps the type. A workbook with macros written to `.xlsx` or `.xltx` throws `ArgumentException`, because those types cannot hold them.
- **One stream as both input and output is refused.** `Edit(stream, stream)` and `OpenTemplate(stream, stream)` wrote the new workbook after the old one. They now throw `ArgumentException` and leave the stream as it was.
- **More styles than Excel can open are refused.** Creating more than 64,000 cell styles or 206 custom number formats throws `InvalidOperationException`. (Microsoft documents a limit of 200 to 250 number formats depending on the language version; 206 is the most the English Excel 16 opened in our test.)
- **New styles are written correctly into workbooks made by ClosedXML, MiniExcel and the Open XML SDK.** Their style table uses a namespace prefix, and the styles `Edit` and `OpenTemplate` added to it were written outside that namespace, so Excel refused the file. A date written without a style was enough.

## 0.7.0 (2026-11-18)

### Changed

- **Text is stored in the cell or in the shared string table, whichever suits the column.** The new `PackageOptions.StringStorage` is `Auto` by default, with `Shared` (every text through the shared string table, which is what SheetStream did until now) and `Inline` (every text in its cell, the same as `UseSharedStrings = false`, which still works and wins) as the other choices. Until now every text went through the table: a hash lookup per cell, every distinct text held in memory until the save, and a table the size of the sheet for columns whose values never repeat. A sheet of 100,000 rows of ten text columns allocated 25 to 44 MB doing it and took about twice as long as it needed. With `Auto` SheetStream looks at the first cells of each column (128 if none repeats, otherwise 512) and decides: a column whose values repeat and are long or varied (the repeated texts average 16 characters or more, or the sample holds 200 or more different values) keeps using the table; every other column (ids, e-mail addresses, free text, and short values from a small set such as a status or a country) is written inline from then on, without being hashed or remembered. A column that looked unique is not written off at once, because a column can repeat among thousands of different values (customer or product names: 20,000 different ones in 100,000 rows) and show no repeat in its first cells. Such a column gets two more looks, at its 512th and its 8,192nd cell, of 512 cells each. Each look counts how many of the cells repeat a text the column has already put in the table and from that estimates how many different values the column has (the number of cell pairs compared divided by the number of pairs that were equal, the "birthday" estimate). The zip compressor only folds away a repeat that is within 32 KB of the last one, so a column whose different values together (their number times their average length) are more than that cannot be helped by the compressor, and sharing makes the file several times smaller (20,000 different values of 25 or 80 characters in 100,000 rows: from 6.4 MB and 17.1 MB inline to 1.9 MB and 2.6 MB shared, at the default zip level). If the estimated vocabulary is more than 24 KB, and the column repeats at all (at least 3 repeats in the look, and by the estimate at least one cell in a hundred so far), the column is shared from there on. A vocabulary that fits in the window stays inline however many cells there are, and so does one that the compressor reads easily: 1,920 customer names of 13 characters built from 48 first and 40 last names made a 5% larger file and a slower write when shared, at the default zip level. A shared column that stops repeating is written inline from then on. The same 100,000 by 10 sheets now allocate under 300 KB. **Files can differ in how the same text is stored** (a cell reads `t="inlineStr"` where it used to read `t="s"`), but Excel and every reader show the same text; the one difference we found is openpyxl 3.1.5 (and pandas through it), which shows the `_xHHHH_` escape of a control character as text in either layout and does not decode the `_x005F_` escape of a literal `_xHHHH_` in an inline cell (it does in a shared string), so such text is kept in the table even in an inline column. Third-party readers may show the escapes of text written inline (`StringStorage.Inline`, or a column `Auto` writes inline) as characters of the text; Excel and ExcelReader read both layouts alike. A sheet of fewer than 128 rows has its text stored exactly as with `StringStorage.Shared` (the sheet and `sharedStrings.xml` are the same bytes as `Shared` writes; with the default options the sheet XML still differs from 0.6.0 because cells no longer repeat their address). Two things to know. A column that repeats among more different values than the two looks can see (about 100,000 or more, so few repeats that they hide in a look), or that only starts repeating after its 8,700th cell, stays inline: the file is then as large as one from a writer that always writes inline, and larger than `Shared` would make it; set `StringStorage.Shared` for such data. And Excel opened a sheet made of short repeated texts faster when they were shared (about 15 to 30% in an informal test on a workstation), which is the reason to choose `Shared` when opening speed matters more than writing speed. The figures for this release come from the benchmark runs in `benchmarks/`, not from this note.
- **Text written inline is composed in one pass.** Inline text used to be scanned three times (to sanitise it, to find the characters that need an entity, and to encode it). It is now checked and encoded in one pass, eight characters at a time on .NET 8 and later, and a cell without a style or an address is composed in one piece. The file is the same, byte for byte (checked against a real `XmlWriter` for every text length around the block size and the size limit of the fast route, with every kind of special character at every position, and for `Auto` with columns that change from shared to inline).
- **Less work per text cell and per shared string.** On .NET 8 and later the 24 opening and 13 closing bytes of an inline text cell are written with a few 8-byte stores instead of a block copy and a byte loop, the cell's closing tags are written in the same pass as its text (one room check per cell), a plain unstyled cell is recognised with one flag, and the check for text that needs escaping reads sixteen characters per step. The shared string table is looked up and added to with one hash instead of two (.NET 8 and later), and `sharedStrings.xml` is composed as text in chunks and handed to the XML writer raw instead of through three XML writer calls per entry, which also makes a workbook written with `StringStorage.Shared` faster (6 ms on the 360,000 distinct texts of StringHeavy, 13 ms on the one million of the all-unique sheet). The files are the same byte for byte (the sheet and shared strings parts hash the same before and after for eight scenarios in all three storage modes, and the differential tests against a real `XmlWriter` pass unchanged); only the .NET 8 and later build changed, the `netstandard2.0` build keeps its loops. Measured on a quiet VM, the 100,000 by 10 text sheets with default options, median of 21 runs, next to SpreadCheetah in the same run: StringHeavy 82.4 to 76.0 ms at the Fastest zip level (SpreadCheetah 79.2 and 78.1 in those two runs) and 193.6 to 186.4 ms at Optimal (189.4 and 187.2); the all-unique sheet 62.7 to 56.0 ms and 172.6 to 168.0 ms (SpreadCheetah 54.7 to 56.0 and 165.4 to 167.3). The figures for this release come from the benchmark runs in `benchmarks/`, not from this note.
- **Smaller sheet files: cells no longer repeat their address.** A cell that sits in the column right after the previous cell of its row is written without its `r="B2"` attribute, which the Open XML specification makes optional (a cell without one belongs in the next column; the first cell of a row belongs in column A). A cell that follows a gap, whether from `Skip()` or an empty cell with no style, still carries its address, so every value stays exactly where you put it. Excel, ExcelReader, `Worksheets.Edit` and `OpenTemplate` all read these files as before, and so do EPPlus 4.5.3.3, ClosedXML 0.105.1, ExcelDataReader 3.9.0 and NPOI 2.7.6's XSSF reader (each checked on 2026-11-16 by reading a sheet with gaps and comparing every cell with what was written). Some tools do need the address on every cell, and we checked three of them: **MiniExcel 1.46.0** ignores the addresses of a sheet whose first cell has none, so a value that follows a gap is put in the wrong column (a sheet with no gaps reads correctly; this corrects an earlier note in this entry that listed MiniExcel as reading such files correctly), NPOI 2.7.6's XSSF event (SAX) reader gets no address for such a cell, and the Excel ADO / OleDb provider (ACE 12.0 and 16.0) fails with "System resource exceeded". Open XML SDK code that reads `Cell.CellReference` gets null for such a cell (the attribute is absent). Microsoft Spreadsheet Compare has been reported to need the address; we have not checked it. If you or your users rely on one of them, set `PackageOptions.WriteCellReferences = true`: every cell is then written with its address, as before this change, at the price of a larger file and a slower write. The option is new and off by default.
- **Writing numbers creates no garbage.** Every number, style index and shared-string index written to a cell used to be turned into a new string first. They are now formatted straight into a reused buffer, so writing a million cells of numbers, dates and repeated text no longer allocates per cell (about 25 megabytes less garbage for a 100,000 by 10 sheet), which also means fewer garbage collections and a lower peak under load. The text in the file is unchanged, byte for byte. On .NET Framework (the `netstandard2.0` build) doubles, decimals, dates and durations still go through a string, because that runtime cannot format them into a buffer; integers, style numbers and text are free of it there too.

- **Faster cell writing.** A sheet's rows are now composed as UTF-8 text straight in the write buffer of the zip entry, instead of being handed to the XML writer, which re-encoded them and copied them again. Numbers, dates, durations, booleans, text (shared and inline), formulas, error cells and styled empty cells are formatted once, in place, and reach the compressor in large blocks; the `<row>` element is written the same way. Rich text still renders its runs with the XML writer. Numbers that are short decimals (`1234.5`, `19.99`, `0.07`, which is nearly every price, quantity and date in a business sheet) are now turned into text by a small routine instead of the runtime's general shortest-round-trip formatter; it gives exactly the same text (checked against the runtime over hundreds of millions of values) and anything it cannot decide goes to the runtime as before. On .NET Framework the runtime formats every double, as before, because its formatter does not always find the shortest text and a file must not change with the runtime that wrote it (the build for `netstandard2.0` tells .NET Framework from .NET Core 3 and later and .NET 5 and later by the runtime's description; .NET Core 1 and 2 describe themselves as ".NET Core 4.6.x", are not told apart and are not supported). The file is identical in content, character for character (checked against a real `XmlWriter` for every kind of cell and every character, in new sheets, AutoFit sheets and sheets filled into a template, and against the previous build on the samples). Only the compressed bytes can differ slightly, because the data now reaches the compressor in different pieces. A package also keeps one write buffer for all its parts instead of one of 64 KB per part, so writing a sheet allocates about 150 KB instead of about 690 KB; `PackageOptions.BufferSize` sizes that one buffer (4 KB at least). The speed-up depends on the machine and the data; the figures for this release come from the benchmark runs in `benchmarks/`, not from this note.

- **Benchmarks re-measured on a clean virtual machine, with raw results published.** The tables in the README and in `benchmarks/README.md` now come from one Azure `Standard_D8s_v6` machine (2026-11-18) instead of a developer workstation, with three launches per row for the five standard write scenarios and a SpreadCheetah 1.29.0 row at the same zip level next to every SheetStream row. The BenchmarkDotNet reports, the `--peak` output, the correctness-guard log and the hardware record of this run and of two earlier full runs are in `benchmarks/published-results`. The comparison with SpreadCheetah is mixed and stated as it measured: SheetStream is ahead on long, wide, very wide, million-row and styled sheets, level on mixed text, and about 2% behind on all-unique text at the `Optimal` zip level; SpreadCheetah allocates less per write.

### Fixed

- **A line break written as a carriage return (`"a\r\nb"`, `"a\rb"`) now reads back as written.** The text was written with a raw carriage return in the XML, and every XML parser turns that into a line feed (XML 1.0, section 2.11), so `"a\r\nb"` came back as `"a\nb"` in Excel, ExcelReader and every other reader. A carriage return is now written as the character reference `&#xD;`, in inline text, in the shared string table, in rich-text runs, in the cached text of a formula, and in the cells and shared strings that `OpenTemplate` and `Edit` copy from the workbook they open (including text made of nothing but white space, such as `"\r"` or `" \r\n "`, and the untouched inline, formula and rich-text cells of an edited sheet). The reference is the spelling every reader we tried gives back as a carriage return: Excel (opened through COM, `Range.Value2`), ExcelReader and openpyxl. Excel's own spelling, `_x000D_`, was not chosen: Excel and ExcelReader decode it, but openpyxl (and pandas through it) show it as the literal text `_x000D_`. Text without a carriage return is written byte for byte as before; a line feed alone, which is what Excel itself stores for Alt+Enter, is unchanged. Comments, document properties and other text that is not a cell still write a raw carriage return.
- **Text of more than 32,767 characters is refused when it is written.** Excel refuses to open a workbook that holds a cell with more than 32,767 characters ("Unable to get the Open property"); the whole workbook, not just the cell. SheetStream used to save such a workbook without a word, in every storage mode. **This changes behaviour for text Excel could not open anyway:** `WriteCell` (text, and any object that becomes text), `WriteInlineString`, `WriteRichText` (the runs are counted together), the cached text of `WriteFormula`, the text of `WriteHyperlink` and `WriteInternalLink`, `LoadFrom*`, and `Cells[...].Value` (also when editing a workbook; an object that is only turned into text when it is written, such as a `StringBuilder` or a type with its own `ToString`, is converted by the same rule at the assignment and checked there) now throw an `ArgumentException` that says what happened and how long the text is ("Excel cannot open a cell with more than 32,767 characters; this text has 40,000."), before anything of the cell is written, so the row is as it was and you can shorten the text and go on. A text of exactly 32,767 characters is written as before. The length counted is that of the text, the way Excel counts it: a control character or a literal `_x0041_` is one character or seven, not the longer spelling it has in the file. If you relied on writing long text for readers other than Excel, split it over several cells.
- **`Skip` refuses a count that would take the next cell past column XFD.** `Skip(int.MaxValue)` added to the column unchecked, so the column wrapped to a negative number; the next cell then wrote its opening bytes before the column letters failed, and a caller that caught the exception and carried on saved a sheet Excel could not open (with `StringStorage.Auto` it ended in an `IndexOutOfRangeException` instead). `Skip` now throws `ArgumentOutOfRangeException` for a count that goes past the column after XFD, and every way of writing a cell (text, numbers, formulas, hyperlinks) checks the column before it stages a byte, adds to the shared string table or registers a link, so a refused call leaves the row as it was and writing can go on. A hyperlink written at a column past XFD used to be remembered anyway and made `Save()` fail.
- **A second sheet is judged on its own text under `StringStorage.Auto`.** A column of unique text written on a second sheet (the same ids listed twice, say) was shared as soon as it was sampled, because the sample found the first sheet's entries in the table and counted them as repeats. About eleven times as many texts went into the shared string table as for one sheet (12,800 instead of 1,152 for 20,000 or 100,000 rows). A text that an earlier sheet put in the table now counts as a repeat on a sheet only from the second time that sheet uses it, so each sheet is judged as if it started with an empty table, while the cells still share the entries. The strings of a template (or of an edited workbook) are the exception: they are in the file anyway, so a column that uses them is judged as before, and counting them as new would have made the file 38% larger for 20,000 rows cycling through 300 phrases that the template lists (130 KB to 180 KB). The output for one sheet of a new package, and for one sheet filled into a template, is unchanged byte for byte (checked on 8 scenarios in the three storage modes and on 9 template fills); a column that really repeats is still shared on every sheet.
- **A formula written with `NaN` or an infinity as its result no longer stores a result.** `WriteFormula(formula, double.NaN)` (and the infinities) wrote `NaN`, `INF` or `-INF` as the stored result, which Excel cannot use as a number. The formula is now written without a stored result on every build, so Excel calculates it when the file is opened.

## 0.6.0 (2026-11-14)

A security and safety release. It closes, for every way of opening a workbook, the class of problem that 0.5.0 fixed only in part, and it changes when a workbook is written. Two changes can break existing code; they are listed first.

### Breaking changes

- **`Dispose` no longer saves.** A package writes its workbook only when you call `Save()`. `Dispose` also runs when your code throws half-way through, and until now that produced a file that opened normally and held half the rows. Code that relied on the `using` block to save now writes nothing; add `package.Save()` where the workbook is complete. The analyzer reports such code at build time (SS0004). `ExcelPackage.CreateBytes`, `CreateBytesAsync` and `ExcelResults.Excel` always saved explicitly and are unaffected.
- **A sheet too large to edit is refused with `InvalidDataException`**, not `InvalidOperationException`, so that one `catch` covers every limit on a workbook the library did not write. This is the `PackageOptions.MaxEditableCells` check in `Worksheets.Edit`.

### Changed

- **A package that writes to a path is all-or-nothing.** `ExcelPackage.Create(path)` and `OpenTemplate(template, outputPath)` now build the workbook in a temporary file beside the target and put it in place when `Save()` succeeds, as `Edit(path)` already did. A failed or abandoned export leaves whatever was at the path exactly as it was, where it used to leave a truncated file. The target does not exist until `Save()` returns.
- **`Save()` after a failure is refused** with an `InvalidOperationException` that says why, where it used to write a broken workbook: after a failed save, or after the source workbook of an edit or template could not be read.
- **`OpenTemplate` and `Edit` apply the reader's limits** to the workbook they load, through the new `PackageOptions.SourceLimits`. They were documented as being for files your application owns; they are now safe on a workbook a user uploaded.
- **`ReaderOptions.MaxLoadedPartBytes` now bounds memory, not only file size.** Besides capping the unpacked size of each part held in memory, the library adds up what those parts occupy once parsed (a string costs two bytes a character) and refuses a workbook when the total passes the limit. Two things that 0.5 accepted can now be refused at the default of 256 MB, each with a message naming the property to raise: a workbook with about three million or more distinct shared strings of 30 characters, and a `ReadDataTable` of a sheet with roughly 400,000 rows of ten numeric columns or more (a table that size takes a few hundred megabytes). `ReadRows` and `Read<T>` are not affected.
- **Parts are decoded as text before they reach the XML parser.** UTF-8 and UTF-16 are detected from the byte order mark or the first bytes, and an encoding named in the XML declaration is honoured when the runtime provides it. Bytes that are not valid in the part's encoding are refused as damage.
- Comments and processing instructions inside the XML of a template sheet that is filled are no longer copied to the output. Excel writes neither.

### Security

Versions up to and including 0.5.1 can be made to exhaust memory, or to run for minutes, by a small crafted `.xlsx`. 0.5.0 fixed the case that was reported (one very long cell) and missed others of the same class. All of the following are fixed in this release, for `ExcelReader`, `OpenTemplate` and `Edit` alike. If your application opens workbooks from people you do not know, upgrade.

- **A CDATA section** was buffered whole by the XML parser before any limit could see it: a 98 KB file reached 418 MB in the reader.
- **A part encoded as UTF-16** could hide a long attribute from the length check, which counted bytes: characters such as U+3C3C look like markup when seen as bytes.
- **A row of cells without references** had no width limit: a 524 KB file made the reader hold 313 MB for one row.
- **Many different element or attribute names** grew the parser's name table without limit, in a streamed sheet as well.
- **A tag with a very large number of attributes** cost the parser hundreds of megabytes while staying under the length limit that was meant for text.
- **`OpenTemplate` and `Edit` had no limits at all**: a 429 KB file reached 5.6 GB in `Edit`, and template filling of a 16 KB file of deeply nested elements was still running after five minutes when it was stopped.
- **A template row with a number far outside Excel's range** made template filling allocate in proportion to the number.
- **A workbook whose relationships name a part that is not in the file** threw `NullReferenceException` in template and edit mode. It is now reported as damage.
- **A streamed sheet could be any size**, so a small upload could cost minutes of processing. The new `ReaderOptions.MaxStreamedPartBytes` (default 4 GB) bounds it.
- **A zip directory can point many names at one compressed block.** Saving an edit or a template copied every one: a 259 KB file made `Save()` unpack and repack 10 GB, and the format allows far more. The parts copied unchanged are now capped in total by `MaxStreamedPartBytes`.
- **`ReadDataTable` had no bound.** A table is rows times columns, so 3,000 rows with one cell each in the last column (15 KB on disk) built a table of 1 GB. What the table holds is now counted against `MaxLoadedPartBytes`.
- **Three things took time out of all proportion to the file.** A relationship target made of `./` repeated was resolved in quadratic time (a 6 KB file took 43 seconds to open); a very long number format was inspected again for every cell format, and in edit mode for every cell (a 10 KB file took 18 seconds); and a `DataTable` header of identical names was made unique by counting up from 2 for each one.
- **A formula from a file could overflow the stack.** With `CacheFormulaResults()`, a formula nested a few thousand levels deep ended the process, which no `catch` can stop. The evaluator now leaves a formula uncached when it is nested deeper than 64 levels or longer than 8,192 characters, Excel's own limits.
- **`CacheFormulaResults()` on an edited sheet could take 1.6 GB** when the sheet's cells were scattered one to a page of the value store. The store now stops at 256 MB, after which formulas go uncached.
- **Part names from the source workbook were copied into the output unchecked**, including `../../name` and absolute paths, which can place a file outside the folder a careless tool unpacks into, and the same name twice. Such a workbook is now refused.

Measured with the default limits on seventeen kinds of file built to exhaust memory, each about 100 MB unpacked, through reading, editing, template filling and template copying: the process now peaks at 65 MB or less, where 0.5.1 reached up to 5.9 GB. The one exception is a workbook whose shared strings part is genuinely 100 MB, which uses 250 MB, inside the 256 MB the default limit allows.

### Fixed

- **`Worksheets.Edit` counted only every other cell against `MaxEditableCells`.** A sheet of between one and two times the limit was refused late, after part of it had been loaded, and saving the package afterwards wrote that sheet with cells missing. The count is now exact and made before anything is loaded.
- **Workbooks in the 1904 date system written by Excel were read four years and a day off.** Excel writes a second `workbookPr` element in an extension list, and that one switched the date system back to 1900. Dates in such workbooks are now right in `ExcelReader` and in `Worksheets.Edit`. Found by comparing the reader with Excel on files Excel wrote.
- **A `Save()` that could not put the file in place could not be retried.** When the target was open in Excel, `Save()` threw, and a second call returned without doing anything, so the workbook was lost while the message said to try again. The finished workbook now stays in its temporary file and the next `Save()` puts it in place. `IsSaved` is true only once the file is where it was asked to be.
- `ReadDataTable` threw `DuplicateNameException` when a data row was wider than the header and the header already used the letter of the added column as a text.
- `ExcelRow.GetDateTime` threw `ArgumentException` for a number outside the range of dates; it is now the `FormatException` every other failed conversion gives.
- In `Worksheets.Edit`, a date cell read as a plain number when its format id shared its code with an earlier format id.
- Strings added to a workbook whose shared strings part has an `si` element nested in an extension pointed one place too far.
- A target with a long file name failed in `Create`, because the temporary file was named after it plus 37 characters.
- A reader or package that fails to open releases the stream it was given when it was told to own it.
- **On .NET Framework, a damaged zip could surface as `ArgumentException` or `IOException`.** That runtime reads the zip directory on first use and reports some damage with those types. The directory is now read when the file is opened, on every runtime, and damage is reported as `InvalidDataException`.
- On .NET Framework, a number read as text had up to 17 digits where 16 are enough (`0.33333333333333331`). `GetString` and `Read<T>` into a string now give the shortest text that reads back, the same on every runtime.
- Filling a template whose range lists hold very many tokens that are not ranges took seconds per list, an exception per token. Ranges read from a file are now parsed without exceptions.
- `Cells.Dimension` walked every cell on each call, so appending rows with `Cells[Dimension.LastRow + 1, 1]` was quadratic. `TemplateStyle` re-read the sheet on every call; it now remembers its answers.
- A template with a number format id near the top of the integer range made the next new format get a negative id, an invalid file.
- A relationship that points at a missing sheet part, a workbook with two sheets of one name, a part that consists of an empty root element and a part whose root is the wrong element are all reported as a damaged file (`InvalidDataException`). They used to end in `ArgumentException` or `InvalidOperationException`.

### Added

- `PackageOptions.SourceLimits` and `ReaderOptions.MaxStreamedPartBytes` (see above).
- **Analyzer rule SS0004**, "Package is never saved": a package created in a method that never calls `Save()` on it.
- Passing a `CellStyle` as a cell value throws `ArgumentException`. `WriteCells(style, "a", "b")` compiles, binds to the overload that takes only values, and used to write the style's type name into the first cell; the message now says to write `WriteCells(style, new[] { "a", "b" })`.
- A guide for [migrating from ClosedXML](docs/migrating-from-closedxml.md).
- Fixed limits that need no setting because no real workbook comes near them: 16,384 distinct XML names per part, 16,384 cells per row, a tag no longer than a cell's text limit, row numbers within Excel's range in a sheet that is edited or filled.

### Testing

- About sixty kinds of hostile workbook are run through every way of opening one, and the outcome of each combination is recorded and compared on every build.
- The same combinations run in a separate process whose heap is capped at 64 MB by the runtime, which proves peak memory in a way an in-process test cannot. They pass at 40 MB.
- The template and edit code is fuzz-tested like the reader, from library-written workbooks and from workbooks Excel wrote. Deep runs before this release fed several hundred thousand randomly damaged files through every way of opening a workbook, on a dozen seeds.
- **A separate adversarial review pass was run on the work before release**, with its own exploit harness and fuzzer, and found thirteen problems the tests above had missed: unbounded time, the zip container, and what callers collect. Each is fixed and has a regression test (`ReviewFindingsTests`), and the review's own repros and fuzzer were rerun against the fixes.
- The limits are tested on .NET Framework 4.8 as well.
- **A corpus of workbooks written by Excel** (`tests/corpus/excel`), each with Excel's own account of every cell: its value and type, the date it displays, merges, links, sheet order and visibility. The reader is compared with it cell by cell, and again after a template copy and after an edit, so data lost in a round trip shows up as a difference from Excel.
- `tests/excel-check.ps1` opens workbooks in an installed Excel and fails on any that Excel has to repair. It is run before a release on everything the samples write and on every corpus workbook after a copy, an edit and a fill.

## 0.5.1 (2026-11-13)

No change to the library's code or behaviour; this release updates what the packages carry and show.

### Changed

- **README rewritten** for both packages. The package pages on nuget.org now show a shorter README with plain headings, exact benchmark figures and links to the docs, and `SheetStream.AspNetCore` has a complete page of its own (what it solves, how the response behaves, options).
- The OpenSSF Scorecard badge is served from a domain nuget.org allows, which removes the "images are not displayed as they are not from trusted domains" banner from the package page.

### Security

- The reader memory issue fixed in 0.5.0 is published as security advisory [GHSA-rvj5-c489-67jr](https://github.com/P4Software/SheetStream.NET/security/advisories/GHSA-rvj5-c489-67jr). It affects `SheetStream.NET` before 0.5.0 and the retired `SheetStream` package 0.2.0 to 0.3.0. If you read workbooks from untrusted users, upgrade.

### Build

- Package versions for the build, tests and samples are declared once in `Directory.Packages.props`. The web sample uses the published `SheetStream.NET` package.
## 0.5.0 (2026-11-13)

A hardening release: it fixes defects found in a review of 0.4.0. Two behaviours change; both are listed first.

### Changed

- **In-place edits commit only on `Save()`.** `ExcelPackage.Edit(path)` used to save when the package was disposed, like every other package. Dispose also runs when your code throws half-way through its changes, so a half-finished edit replaced the original file. Now leaving the `using` block without calling `Save()` discards the changes and leaves the file untouched. **If you relied on dispose to save an in-place edit, add `package.Save()`.** Creating a file, filling a template and `Edit(input, output)` still save on dispose.
- **The shared string table has a memory budget.** `PackageOptions.MaxSharedStringChars` (default 16,000,000) caps what the table holds until the save. Once it is full, strings it has not seen are written inline and strings already in it stay shared, so repeated values still de-duplicate while an export of millions of unique strings no longer grows memory without limit (it used to retain about 122 MB per million short unique strings). Files are identical for exports under the budget.

### Fixed

- **The reader could be made to exhaust memory by a small file.** A 192 KB workbook holding one 200-million-character cell drove a reading process to 1.5 GB. `ExcelReader` now reads cell text in chunks against limits and rejects such a file with an `InvalidDataException` as soon as a value passes its limit; the same file now peaks at 32 MB. New `ReaderOptions` (`MaxCellTextLength`, `MaxRowTextLength`, `MaxLoadedPartBytes`) on new `ExcelReader.Open` / `OpenAsync` overloads; oversized tags and absurdly deep XML are rejected too, and merged-range and hyperlink lists are capped. The defaults sit far above anything Excel writes.
- **`ExcelReader.Open(Stream)` buffered a non-seekable upload entirely in memory.** It now spills to a self-deleting temporary file above 64 MB, as `OpenAsync` already did.
- **A duration-formatted cell holding `NaN` threw `ArgumentException`**, outside the exception types the reader promises for damaged files. `NaN` and infinities now read as text, and durations or dates too large for their type as the raw number.
- **Cached `ROUND` results disagreed with Excel** (`ROUND(1.005, 2)` cached 1, Excel shows 1.01; `ROUND(0.285, 2)` cached 0.28, Excel shows 0.29). The evaluator now rounds the 15-significant-digit decimal value the way Excel does; verified against Excel 16 on 4,000 generated cases. A number too large to round exactly gets no cached value.
- **Dates before 1 March 1900 were written one day late.** Excel's serials differ from OLE dates there (it counts a 29 February 1900 that never existed): 1 January 1900 is now written as serial 1, and the reader applies the same rule in reverse.

### Known limits

- `ExcelPackage.OpenTemplate` and `ExcelPackage.Edit` still load the whole source workbook into memory and do not apply `ReaderOptions`; they are for workbooks your application owns. See `SECURITY.md`.
- Reading is up to about 10% slower than 0.4.0 on the 100,000-row benchmark file (and allocates about 10% less), the cost of the limit checks. The read benchmark tables predate this release.

### Added

- A `.NET Framework 4.8` test project (`tests/SheetStream.NetFx.Tests`) and a Windows CI job, so the netstandard2.0 build and Windows are covered by CI; the main tests now also run on .NET 8.
- Packing checks the public API against the previous release (`EnablePackageValidation`), so a breaking change cannot ship by accident.
- `global.json` pins the .NET 10 SDK.

## 0.4.0 (2026-10-14)

### Changed

- **Package renamed to `SheetStream.NET`** (the repository is now `P4Software/SheetStream.NET`, the docs live at https://p4software.github.io/SheetStream.NET/). The C# namespace stays `SheetStream` and `SheetStream.AspNetCore` keeps its name, so upgrading is one package reference: `dotnet remove package SheetStream` then `dotnet add package SheetStream.NET`. The old `SheetStream` package stays on nuget.org at 0.3.0, marked as renamed.

### Added

- **Edit small existing workbooks**: `ExcelPackage.Edit(path)` (in place, atomic replace) or `Edit(input, output)`, then `Worksheets.Edit(name)` loads the sheet into `Cells[...]`: read values, change cells, add rows, `Cells.Existing`, `Cells.Dimension`, `ExcelCell.Clear()`. Untouched cells, rows, formulas (shared and array formulas included), charts, tables and other sheets are written back unchanged. Guarded by `PackageOptions.MaxEditableCells` (200,000 by default); large files keep using streaming or templates.
- **Trimming and Native AOT**: the `net8.0` build is `IsTrimmable` and `IsAotCompatible`. A bundled **source generator** turns `[SheetRow] partial` types into compile-time mappers (`ISheetRowMapper<T>`, `SheetMappers`), so `LoadFromCollection<T>`, `LoadFromAsyncEnumerable<T>` and `ExcelReader.Read<T>` work without reflection or `Expression.Compile`; new overloads take a mapper explicitly. Reflection stays the fallback for unmarked types and is now annotated for the trimmer.
- **Roslyn analyzer** shipped inside the package: **SS0001** layout setting after rows were written, **SS0002** `Row()` and `Cells[]` mixed on one sheet, **SS0003** rows written out of order. Warnings at design time instead of exceptions at run time.
- **Pivot tables**: `Worksheet.AddPivotTable` over a table or range written earlier, with row, column, filter and data fields (Sum, Count, Average, Max, Min and more), styles and grand totals. The cache is marked refresh-on-open, so Excel computes the pivot when the file opens; verified against Excel 16 through COM automation (`tests/excel-check-pivot.ps1`).
- **Cached formula results**: `Worksheet.CacheFormulaResults()` opts a sheet into a small evaluator (`+ - * / %`, `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MIN`, `MAX`, `ROUND`, `ABS` over cells already written) so viewers that do not calculate show totals instead of blanks. Anything it cannot prove is written without a value, as before.
- **Async reading** (.NET 8+): `ExcelReader.OpenAsync`, `ReadRowsAsync`, `ReadAsync<T>` and `ReadDataTableAsync`, with cancellation between rows; non-seekable uploads are buffered asynchronously and spill to a temp file above 64 MB.
- **From the first production migration (LogisticaHQ)**: `Worksheet.LoadFromArrays` replaces EPPlus' `Cells.LoadFromArrays` one for one; `ExcelPackage.CreateBytesAsync` lets a builder await a query per sheet; the migration guide gained "Things EPPlus did for you silently" (the code-page encoding provider that ExcelDataReader imports depend on, AutoFit timing, default date formats).
- **AutoFit** measures columns with a Calibri 11 glyph table calibrated against Excel's own AutoFit (bold, font size, formatted numbers and dates as displayed) and Excel's column-width formula, instead of counting characters; `Worksheet.AutoFitColumns(Func<string, bool, double> measure, ...)` and `PackageOptions.TextMeasurer` accept real font metrics in digit units.
- **Reader**: `ReadMergedRanges` and `ReadHyperlinks` (issue #6) read a sheet's merged cells and links, external URLs resolved from the sheet relationships, without parsing the rows.
- **Benchmarks**: 1,000,000-row and 1,000 × 10,000-column write scenarios, and read benchmarks against MiniExcel, ExcelDataReader, ClosedXML, EPPlus and NPOI.
- **Web sample** (`samples/SheetStream.Sample.Web`): a minimal API with a download button, a 50,000-row streamed export and a `Cells[...]` report with charts; double-click `run.cmd`. A [DotNetFiddle](https://dotnetfiddle.net/BR59ju) runs the quick start in the browser.
- **Trust signals**: OpenSSF Scorecard workflow and badge, an SPDX SBOM and a signed build-provenance attestation attached to every release (`gh attestation verify <nupkg> --owner P4Software`), a coverage badge served from the docs site, and every GitHub Action pinned to a commit SHA.

### Changed

- The release workflow signs provenance in a job that only sees the finished packages; the build job stays read-only.

## 0.3.0 (2026-10-13)

### Added

- **Template filling**: `ExcelPackage.OpenTemplate(template, output)` and `Worksheets.Open(name)` stream rows into a workbook designed in Excel. Everything not touched is copied unchanged; tables, filters, data validations and conditional formats on the first data row stretch over the new rows; template styles are reusable with `TemplateStyle("D5")`; new styles append to the template's style table; the calculation chain is dropped and the workbook recalculates on open.
- **Async loading** (.NET 8+): `Worksheet.LoadFromAsyncEnumerable(...)` streams an `IAsyncEnumerable<T>` such as an EF Core query, with cancellation.
- **SheetStream.AspNetCore** package: `ExcelResults.Excel(...)` and `Results.Extensions.Excel(...)` return a streamed download from minimal APIs and controllers, with flat memory, accurate `Content-Length`, correct non-ASCII file names and no synchronous I/O.
- **Documentation site** at https://p4software.github.io/SheetStream.NET/ with guides and the API reference generated from the XML comments.
- **Migration guide** from EPPlus, built on a real production exporter and compiled as a test.
- **Benchmarks** project comparing SheetStream with EPPlus 4.5.3.3, ClosedXML, MiniExcel and NPOI.
- Reader **fuzz tests**, code coverage in CI, `SECURITY.md` and Dependabot.

## 0.2.0 (2026-10-13)

Closes most of the gap with EPPlus while keeping the streaming, zero-dependency design.

### Added

- **Excel tables** with built-in styles, banding and filter buttons (`Worksheet.AddTable`).
- **Charts**: column, bar, line, area, pie, doughnut and scatter, with titles, axis titles, legends, data labels and series colours (`Worksheet.AddChart`).
- **Pictures**: PNG, JPEG and GIF, sized by pixels with the aspect ratio kept (`Worksheet.AddPicture`).
- **Conditional formatting**: cell value, expression, contains text, duplicates, unique, top / bottom, above / below average, colour scales, data bars and icon sets, with differential styles (`StyleSheet.CreateDifferential`).
- **Data validation**: lists, whole numbers, decimals, dates, text length and custom formulas, with prompts and error alerts.
- **Hyperlinks** to the web, e-mail and places in the workbook, using Excel's built-in Hyperlink style.
- **Comments** (notes), **rich text** cells and **formulas with cached values**.
- **Protection**: sheet and workbook protection with salted SHA-512 password hashes, plus locked / hidden-formula cell styles.
- **Print setup**: orientation, paper size, scale, fit to page, margins, header and footer, print titles, print area, gridlines and centering.
- **Layout**: AutoFit columns, tab colour, gridline visibility, zoom, right-to-left, row and column outlining, hidden rows, sheet visibility (hidden and very hidden).
- **Defined names** and **document properties** (title, author, company...).
- **Load helpers**: `LoadFromCollection` (with `[SheetColumn]` and `[DisplayName]`), `LoadFromDataTable` and `LoadFromDataReader`, optionally as a table.
- **Random-access cells**: `Worksheet.Cells[row, column]` for small, irregular layouts.
- **Streaming reader** (`SheetStream.Reading.ExcelReader`): `ReadRows`, `Read<T>` and `ReadDataTable`, with typed dates, durations and errors.
- More cell style options: indent, text rotation and shrink to fit.
- The NuGet package now carries the official P4 Software logo as its icon.
- Marker colours on line and scatter series; the reader rejects cell references beyond column XFD.

### Changed

- A workbook saved with no sheets now gets an empty "Sheet1", which Excel requires.
- `Dispose` no longer retries a save that already failed, so the original exception is not masked.
- Single-cell absolute references are written as `$B$2` rather than `$B$2:$B$2`.

## 0.1.0 (2026-10-13)

First release: streaming .xlsx writer with shared strings, styles (fonts, fills, borders, number formats, alignment), column widths, frozen panes, AutoFilter, merged cells, formulas and inline strings.
