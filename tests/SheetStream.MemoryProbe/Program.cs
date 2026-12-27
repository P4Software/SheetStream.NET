// Opens every hostile workbook through every entry point and prints what happened. Exit code 0 means every
// combination either read the file or refused it with a documented exception; anything else names the
// combination that failed. Run with DOTNET_GCHeapHardLimit set to make "used too much memory" a failure.
using System.Diagnostics;
using SheetStream.Tests;

if (args.Length > 0 && (args[0] == "write" || args[0] == "write-buffered"))
{
    // A large export through every way of writing rows that promises flat memory. Kept in memory, the rows of one take more than the limit.
    try
    {
        const int rows = 300_000;
        // "buffered" is Cells[...], which keeps the sheet by design: it shows that a sheet in memory does not fit under the limit.
        foreach (var way in args[0] == "write" ? new[] { "rows", "table, rules and validation", "collection", "fitted columns", "template" } : new[] { "buffered" })
        {
            Console.WriteLine(way);
            var options = new SheetStream.PackageOptions { CompressionLevel = System.IO.Compression.CompressionLevel.Fastest, StringStorage = SheetStream.StringStorage.Inline };
            var output = Stream.Null;
            using var package = way == "template"
                ? SheetStream.ExcelPackage.OpenTemplate(new MemoryStream(SheetStream.ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Big"))), output, options: options)
                : new SheetStream.ExcelPackage(output, leaveOpen: true, options);
            var sheet = way == "template" ? package.Workbook.Worksheets.Open("Big") : package.Workbook.Worksheets.Add("Big");
            if (way == "fitted columns") sheet.AutoFitColumns();
            if (way.StartsWith("table"))
            {
                sheet.AddTable("Big", 1, 1, rows + 1, 6);
                sheet.AddConditionalFormatting(2, 1, rows + 1, 1).DataBar("#638EC6");
                sheet.AddDataValidation(2, 4, rows + 1, 4).List("x", "y");
                sheet.Row().WriteCells("A", "B", "C", "D", "E", "F");
            }
            if (way == "collection")
                sheet.LoadFromCollection(Enumerable.Range(1, rows).Select(i => new { Id = i, Half = i * 0.5, Date = new DateTime(2026, 1, 1).AddMinutes(i), Kind = "x", Text = "row " + i, Last = i % 2 == 0 }));
            else if (way == "buffered")
                for (var i = 1; i <= rows; i++)
                    for (var c = 1; c <= 6; c++) sheet.Cells[i, c].Value = i * 0.5;
            else
                for (var i = 1; i <= rows; i++)
                    sheet.Row().WriteCell(i).WriteCell(i * 0.5).WriteCell(i * 0.37).WriteCell("x").WriteCell("row").WriteCell(i % 2 == 0);
            package.Save();
        }
    }
    catch (OutOfMemoryException)
    {
        Console.Error.WriteLine("Writing needed more memory than the limit allows.");
        return 3;
    }
    Console.WriteLine($"written inside the limit, peak working set {Process.GetCurrentProcess().PeakWorkingSet64 / 1048576} MB.");
    return 0;
}

var only = args.Length > 0 ? args[0] : null;
var combinations = 0;
var watch = Stopwatch.StartNew();
foreach (var shape in HostileWorkbooks.Shapes.Keys)
{
    if (only != null && !shape.Contains(only, StringComparison.OrdinalIgnoreCase)) continue;
    // Built for this shape only and dropped afterwards, so the files do not add up under the limit.
    var workbook = HostileWorkbooks.Build(shape);
    foreach (var entry in HostileWorkbooks.Entries.Keys)
    {

        // Printed before the work, so a process killed outright still shows which combination it was on.
        Console.Write($"{shape} | {entry} | ");
        Console.Out.Flush();
        try
        {
            var (outcome, _) = await HostileWorkbooks.Run(workbook, shape, entry);
            Console.WriteLine(outcome);
            combinations++;
        }
        catch (OutOfMemoryException)
        {
            Console.WriteLine("OUT OF MEMORY");
            Console.Error.WriteLine($"'{entry}' on '{shape}' needed more memory than the limit allows.");
            return 3;
        }
        catch (Exception ex)
        {
            Console.WriteLine("FAILED");
            Console.Error.WriteLine(ex.Message);
            return 2;
        }
    }
}
Console.WriteLine($"{combinations} combinations inside the limit, in {watch.Elapsed.TotalSeconds:F0} s, peak working set {Process.GetCurrentProcess().PeakWorkingSet64 / 1048576} MB.");
return 0;