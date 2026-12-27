using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Microsoft.AspNetCore.Http;
using SheetStream.AspNetCore;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream.Tests;

/// <summary>
/// The high-severity findings of the review of 0.7.0 that 0.7.1 fixes. Most of them ended in a file Excel refuses while
/// <c>Save()</c> reported success, which the Open XML validator did not notice, so these tests look at the parts themselves.
/// </summary>
public class ReviewFixes071Tests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static string PartText(byte[] workbook, string part)
    {
        using var zip = new ZipArchive(new MemoryStream(workbook), ZipArchiveMode.Read);
        using var reader = new StreamReader(zip.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }

    /// <summary>Returns a copy of the workbook with one part's text changed.</summary>
    private static byte[] Patch(byte[] workbook, string part, Func<string, string> change)
    {
        var text = change(PartText(workbook, part));
        var stream = new MemoryStream();
        stream.Write(workbook, 0, workbook.Length);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry(part)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part).Open());
            writer.Write(text);
        }
        return stream.ToArray();
    }

    private static byte[] Edit(byte[] source, Action<Workbook> change)
    {
        var output = new MemoryStream();
        using (var package = ExcelPackage.Edit(new MemoryStream(source), output, leaveOpen: true))
        {
            change(package.Workbook);
            package.Save();
        }
        return output.ToArray();
    }

    private static byte[] Fill(byte[] source, Action<Workbook> change)
    {
        var output = new MemoryStream();
        using (var package = ExcelPackage.OpenTemplate(new MemoryStream(source), output, leaveOpen: true))
        {
            change(package.Workbook);
            package.Save();
        }
        return output.ToArray();
    }

    private static void AssertValid(byte[] workbook)
    {
        using var doc = SpreadsheetDocument.Open(new MemoryStream(workbook), false);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2016).Validate(doc).ToList();
        Assert.True(errors.Count == 0, string.Join(Environment.NewLine, errors.Select(e => $"{e.Path?.PartUri} {e.Path?.XPath}: {e.Description}")));
    }

    private static byte[] Simple() => ExcelPackage.CreateBytes(wb =>
    {
        var s = wb.Worksheets.Add("Data");
        s.Row().WriteCells("Name", "Value");
        s.Row().WriteCells("a", 1);
    });

    // ---- Asynchronous builders ------------------------------------------------------------------------------------

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelResult_WaitsForAnAsyncBuilderWithoutAToken(bool extension)
    {
        var context = new DefaultHttpContext { Response = { Body = new MemoryStream() } };
        var result = extension
            ? Results.Extensions.Excel("x.xlsx", async wb => { await Task.Delay(20); wb.Worksheets.Add("Late").Row().WriteCell("here"); })
            : ExcelResults.Excel("x.xlsx", async wb => { await Task.Delay(20); wb.Worksheets.Add("Late").Row().WriteCell("here"); });
        await result.ExecuteAsync(context);

        using var reader = ExcelReader.Open(new MemoryStream(((MemoryStream)context.Response.Body).ToArray()));
        Assert.Equal("here", reader.ReadRows("Late").Single()[0]);
    }

#pragma warning disable CS0618 // The overload exists to catch this mistake.
    [Fact]
    public async Task CreateBytes_RefusesABuilderThatIsStillRunning()
    {
        var release = new TaskCompletionSource();
        Task? builder = null;
        var error = Assert.Throws<InvalidOperationException>(() => ExcelPackage.CreateBytes(wb => builder = Build(wb)));
        Assert.Contains("CreateBytesAsync", error.Message);

        // The rest of the builder fails in its own task, where it cannot end the process as an async void did.
        release.SetResult();
        await Assert.ThrowsAnyAsync<Exception>(() => builder!);

        async Task Build(Workbook wb)
        {
            await release.Task;
            wb.Worksheets.Add("Late");
        }
    }

    [Fact]
    public void CreateBytes_AcceptsAnAsyncBuilderThatHasFinished_AndRethrowsItsOwnException()
    {
        var bytes = ExcelPackage.CreateBytes(async wb => { await Task.CompletedTask; wb.Worksheets.Add("Data").Row().WriteCell(7); });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(7d, reader.ReadRows("Data").Single()[0]);
        Assert.Throws<FormatException>(() => ExcelPackage.CreateBytes(async wb => { await Task.CompletedTask; throw new FormatException(); }));
    }
#pragma warning restore CS0618

    // ---- Decimals -------------------------------------------------------------------------------------------------

    public sealed class Priced
    {
        public decimal Price { get; set; }
        public decimal? Discount { get; set; }
    }

    /// <summary>On .NET 11 the runtime's own conversion returns the binary digits of the double (1.1000000000000000888).</summary>
    [Theory]
    [InlineData("1.1", "1.1")]
    [InlineData("19.99", "19.99")]
    [InlineData("2.675", "2.675")]
    [InlineData("-0.07", "-0.07")]
    [InlineData("1234567.89", "1234567.89")]
    [InlineData("1.1000000000000001", "1.1")] // How Excel itself stores 1.1.
    [InlineData("0.30000000000000004", "0.3")]
    [InlineData("1E+20", "100000000000000000000")]
    [InlineData("1E-40", "0")]
    public void Read_GivesDecimalsWithoutBinaryNoise(string stored, string expected)
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.Row().WriteCells("Price", "Discount");
            s.Row().WriteCells(424242, 424242);
        });
        bytes = Patch(bytes, "xl/worksheets/sheet1.xml", xml => xml.Replace("424242", stored));

        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var row = reader.Read<Priced>("Data").Single();
        Assert.Equal(expected, row.Price.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Assert.Equal(row.Price, row.Discount);
    }

    // ---- 1904 date system -----------------------------------------------------------------------------------------

    public sealed class Dated
    {
        public DateTime When { get; set; }
    }

    private static byte[] Workbook1904() => Patch(Simple(), "xl/workbook.xml", xml =>
    {
        var doc = XDocument.Parse(xml);
        var properties = doc.Root!.Element(Main + "workbookPr");
        if (properties == null) doc.Root.AddFirst(properties = new XElement(Main + "workbookPr"));
        properties.SetAttributeValue("date1904", "1");
        return doc.ToString(SaveOptions.DisableFormatting);
    });

    [Fact]
    public void DatesStreamedIntoA1904Template_KeepTheirDay()
    {
        var date = new DateTime(2026, 12, 24);
        var moment = new DateTime(2026, 12, 24, 18, 30, 0);
        var early = new DateTime(1904, 2, 1);
        var filled = Fill(Workbook1904(), wb =>
        {
            var s = wb.Worksheets.Open("Data");
            s.Row(3).WriteCell(date).WriteCell(moment).WriteCell(new DateTimeOffset(moment, TimeSpan.FromHours(-5))).WriteCell((object)date).WriteCell(early);
            s.Row(4, new RowOptions { Style = wb.Styles.Create(o => o.Font.Bold = true) }).WriteCell(date).WriteCell(TimeSpan.FromHours(30));
        });
        Assert.Contains("<v>44918</v>", PartText(filled, "xl/worksheets/sheet1.xml")); // Excel's 1904 serial of 24 December 2026.
        using var reader = ExcelReader.Open(new MemoryStream(filled));
        var rows = reader.ReadRows("Data").ToDictionary(r => r.Index);
        Assert.Equal(new object?[] { date, moment, moment, date, early }, rows[3].Values);
        Assert.Equal(new object?[] { date, TimeSpan.FromHours(30) }, rows[4].Values);
    }

    [Fact]
    public void LoadedCollectionsAndEditedCells_KeepTheirDayInA1904Workbook()
    {
        var date = new DateTime(2026, 12, 24);
        var loaded = Fill(Workbook1904(), wb => wb.Worksheets.Open("Data").LoadFromCollection(new[] { new Dated { When = date } }));
        using (var reader = ExcelReader.Open(new MemoryStream(loaded)))
            Assert.Equal(date, reader.ReadRows("Data").ElementAt(1)[0]);

        var edited = Edit(Workbook1904(), wb =>
        {
            var cells = wb.Worksheets.Edit("Data").Cells;
            cells["A3"].Value = date;
            cells["B3"].Value = new DateTimeOffset(date, TimeSpan.Zero);
        });
        using (var reader = ExcelReader.Open(new MemoryStream(edited)))
            Assert.Equal(new object?[] { date, date }, reader.ReadRows("Data").Single(r => r.Index == 3).Values);
    }

    // ---- A sheet that cannot be finished --------------------------------------------------------------------------

    [Theory]
    [InlineData("Name", "Name")]
    [InlineData("Name", null)]
    public void ASheetThatFailsToFinish_MakesSaveFail_AndNothingReachesTheTarget(string first, string? second)
    {
        var directory = Directory.CreateTempSubdirectory("ss071");
        try
        {
            var path = Path.Combine(directory.FullName, "out.xlsx");
            using (var package = ExcelPackage.Create(path))
            {
                var s = package.Workbook.Worksheets.Add("Orders");
                s.AddTable("Orders", "A1:B2");
                s.Row().WriteCells(first, second);
                s.Row().WriteCells("a", 1);
                var cause = Assert.Throws<InvalidOperationException>(() => package.Workbook.Worksheets.Add("Summary"));

                // A caller that logs the error per sheet and goes on is told at the next sheet, and again at the end.
                var next = Assert.Throws<InvalidOperationException>(() => package.Workbook.Worksheets.Add("Totals"));
                var save = Assert.Throws<InvalidOperationException>(() => package.Save());
                Assert.All(new[] { next, save }, e =>
                {
                    Assert.Same(cause, e.InnerException);
                    Assert.Contains(cause.Message, e.Message);
                });
                Assert.False(package.IsSaved);
            }
            Assert.Empty(Directory.GetFiles(directory.FullName));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // ---- Styles of another workbook -------------------------------------------------------------------------------

    [Fact]
    public void AStyleOfAnotherWorkbook_IsRefusedWhereverAStyleIsAccepted()
    {
        CellStyle foreign = null!;
        DifferentialStyle foreignDxf = null!;
        CellStyle foreignDefault = null!;
        ExcelPackage.CreateBytes(wb =>
        {
            foreign = wb.Styles.Create(o => o.Font.Bold = true);
            foreignDxf = wb.Styles.CreateDifferential(o => o.Font.Bold = true);
            foreignDefault = wb.Styles.Default;
        });

        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            Assert.Throws<ArgumentException>(() => s.Column(1).SetStyle(foreign));
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A9").Expression("A1>1", foreignDxf));
            Assert.Throws<ArgumentException>(() => s.Row(1, new RowOptions { Style = foreign }));
            var row = s.Row(2).WriteCell("before");
            foreach (var write in new Action[]
            {
                () => row.WriteCell("x", foreign), () => row.WriteCell(1, foreign), () => row.WriteCell(1.5, foreign), () => row.WriteCell(true, foreign),
                () => row.WriteCell(new DateTime(2026, 1, 1), foreign), () => row.WriteEmpty(foreign), () => row.WriteFormula("1+1", foreign),
                () => row.WriteRichText(foreign, new RichText("x")), () => row.WriteHyperlink("x", "https://example.com", foreign),
                () => row.WriteInternalLink("x", "Data!A1", foreign), () => row.WriteInlineString("x", foreign),
            })
            {
                Assert.Contains("another workbook", Assert.Throws<ArgumentException>(write).Message);
            }
            // The default style is the same index everywhere, and the row is as it was before the refused calls.
            row.WriteCell("after", foreignDefault).WriteCell("own", wb.Styles.Create(o => o.Font.Italic = true));

            var buffered = wb.Worksheets.Add("Buffered");
            Assert.Throws<ArgumentException>(() => buffered.Cells["A1"].Style = foreign);
        });

        AssertValid(bytes);
        Assert.DoesNotContain("hyperlink", PartText(bytes, "xl/worksheets/sheet1.xml"));
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(new object?[] { "before", "after", "own" }, reader.ReadRows("Data").Single(r => r.Index == 2).Values);
    }

    // ---- Line breaks in attributes --------------------------------------------------------------------------------

    [Fact]
    public void LineBreaksAndTabs_SurviveInTableHeadersMessagesAndTooltips()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Prices", "A1:C2");
            s.AddDataValidation("B2").WholeNumber(ValidationOperator.GreaterThan, 0).WithPrompt("Quantity", "Line one\nLine two");
            s.Row().WriteCells("Unit\nPrice", "Qty\tOrdered", "Old\r\nMac");
            s.Row().WriteCell(1).WriteCell(2).WriteHyperlink("link", "https://example.com", tooltip: "tip 1\ntip 2");
        });

        AssertValid(bytes);
        // Parsed by a real XML reader, which turns a raw line break or tab in an attribute into a space.
        var table = XDocument.Parse(PartText(bytes, "xl/tables/table1.xml"));
        Assert.Equal(new[] { "Unit\nPrice", "Qty\tOrdered", "Old\r\nMac" }, table.Descendants(Main + "tableColumn").Select(c => (string)c.Attribute("name")!));
        var sheet = XDocument.Parse(PartText(bytes, "xl/worksheets/sheet1.xml"));
        Assert.Equal("Line one\nLine two", (string)sheet.Descendants(Main + "dataValidation").Single().Attribute("prompt")!);
        Assert.Equal("tip 1\ntip 2", (string)sheet.Descendants(Main + "hyperlink").Single().Attribute("tooltip")!);
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(new object?[] { "Unit\nPrice", "Qty\tOrdered", "Old\r\nMac" }, reader.ReadRows("Data").First().Values);
    }

    // ---- Pivot fields ---------------------------------------------------------------------------------------------

    [Fact]
    public void APivotField_GoesOnOneAxisOnce_AndMayAlsoBeADataField()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Sales");
            s.AddTable("Sales", "A1:C2");
            s.Row().WriteCells("Region", "Product", "Amount");
            s.Row().WriteCells("North", "Pen", 5);
            var pivot = wb.Worksheets.Add("Pivot").AddPivotTable("P", "Sales", "A1:C2", 3, 1, new[] { "Region", "Product", "Amount" });
            pivot.AddRowField("Region").AddFilterField("Product").AddDataField("Amount").AddDataField("Region", PivotFunction.Count);

            Assert.Contains("already a row field", Assert.Throws<ArgumentException>(() => pivot.AddColumnField("Region")).Message);
            Assert.Throws<ArgumentException>(() => pivot.AddRowField("region")); // Names are matched without regard to case.
            Assert.Throws<ArgumentException>(() => pivot.AddFilterField("Region"));
            Assert.Contains("already a filter field", Assert.Throws<ArgumentException>(() => pivot.AddRowField("Product")).Message);
        });

        AssertValid(bytes);
        var xml = XDocument.Parse(PartText(bytes, "xl/pivotTables/pivotTable1.xml"));
        Assert.Equal("1", (string)xml.Descendants(Main + "rowFields").Single().Attribute("count")!);
        Assert.Empty(xml.Descendants(Main + "colFields").Where(e => e.Elements().Any(f => (string)f.Attribute("x")! == "0")));
    }

    // ---- The declared file type -----------------------------------------------------------------------------------

    private const string Sheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private const string Template = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";
    private const string MacroSheet = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
    private const string MacroTemplate = "application/vnd.ms-excel.template.macroEnabled.main+xml";

    private static byte[] OfType(string contentType) => Patch(Simple(), "[Content_Types].xml", xml => xml.Replace(Sheet, contentType));

    private static string TypeOf(byte[] workbook) => (string)XDocument.Parse(PartText(workbook, "[Content_Types].xml")).Root!.Elements()
        .Single(e => (string?)e.Attribute("PartName") == "/xl/workbook.xml").Attribute("ContentType")!;

    [Theory]
    [InlineData(Template, "in.xltx", "out.xlsx", Sheet)]
    [InlineData(Template, "in.xltx", "out.xltx", Template)]
    [InlineData(Template, "in.xltx", "out.XLSX", Sheet)]
    [InlineData(Template, "in.xltx", "out.tmp", Sheet)]
    [InlineData(MacroTemplate, "in.xltm", "out.xlsm", MacroSheet)]
    [InlineData(MacroSheet, "in.xlsm", "out.xlsx", Sheet)] // Macro-enabled by name only: there is nothing to lose.
    [InlineData(MacroSheet, "in.xlsm", "out.xlsm", MacroSheet)]
    [InlineData(Sheet, "in.xlsx", "out.xlsm", MacroSheet)]
    [InlineData(Sheet, "in.xlsx", "out.xlsx", Sheet)]
    public void TheCopy_IsDeclaredAsWhatItsExtensionSays(string sourceType, string input, string output, string expected)
    {
        var directory = Directory.CreateTempSubdirectory("ss071");
        try
        {
            var source = Path.Combine(directory.FullName, input);
            var target = Path.Combine(directory.FullName, output);
            File.WriteAllBytes(source, OfType(sourceType));
            using (var package = ExcelPackage.OpenTemplate(source, target)) package.Save();
            Assert.Equal(expected, TypeOf(File.ReadAllBytes(target)));
            File.Delete(target);
            using (var package = ExcelPackage.Edit(source, target)) package.Save();
            Assert.Equal(expected, TypeOf(File.ReadAllBytes(target)));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Fact]
    public void FromStreamToStream_ATemplateBecomesAWorkbook_AndAnEditKeepsTheType()
    {
        Assert.Equal(Sheet, TypeOf(Fill(OfType(Template), _ => { })));
        Assert.Equal(MacroSheet, TypeOf(Fill(OfType(MacroTemplate), _ => { })));
        Assert.Equal(MacroSheet, TypeOf(Fill(OfType(MacroSheet), _ => { })));
        Assert.Equal(Template, TypeOf(Edit(OfType(Template), _ => { })));
    }

    [Fact]
    public void AWorkbookWithMacros_IsNotWrittenToAFileTypeThatCannotHoldThem()
    {
        var directory = Directory.CreateTempSubdirectory("ss071");
        try
        {
            var source = Path.Combine(directory.FullName, "in.xlsm");
            File.WriteAllBytes(source, Patch(OfType(MacroSheet), "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
                "<Relationship Id=\"rIdVba\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>")));
            var error = Assert.Throws<ArgumentException>(() => ExcelPackage.Edit(source, Path.Combine(directory.FullName, "out.xlsx")));
            Assert.Contains(".xlsm", error.Message);
            using (var package = ExcelPackage.Edit(source, Path.Combine(directory.FullName, "out.xlsm"))) package.Save();
            using (var package = ExcelPackage.Edit(source)) package.Save(); // In place: nothing about the type changes.
            Assert.Equal(MacroSheet, TypeOf(File.ReadAllBytes(source)));
            Assert.Equal(2, Directory.GetFiles(directory.FullName).Length);
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    // ---- One stream as input and output ---------------------------------------------------------------------------

    [Fact]
    public void OneStreamForInputAndOutput_IsRefused_AndLeftAsItWas()
    {
        var original = Simple();
        var stream = new MemoryStream();
        stream.Write(original, 0, original.Length);
        stream.Position = 0;

        Assert.Equal("output", Assert.Throws<ArgumentException>(() => ExcelPackage.Edit(stream, stream)).ParamName);
        Assert.Equal("output", Assert.Throws<ArgumentException>(() => ExcelPackage.OpenTemplate(stream, stream)).ParamName);
        Assert.True(stream.CanRead);
        Assert.Equal(0, stream.Position);
        Assert.Equal(original, stream.ToArray());
    }

    // ---- Excel's style limits -------------------------------------------------------------------------------------

    [Fact]
    public void TheNumberFormatThatExcelWouldRefuse_IsRefused_AndTheWorkbookStaysUsable()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            for (var i = 0; i < 206; i++) s.Row().WriteCell(i, wb.Styles.Create(o => o.NumberFormat = $"0 \"u{i}\""));
            Assert.Contains("206", Assert.Throws<InvalidOperationException>(() => wb.Styles.Create(o => o.NumberFormat = "0 \"one more\"")).Message);
            Assert.Throws<InvalidOperationException>(() => wb.Styles.CreateDifferential(o => o.NumberFormat = "0 \"one more\""));
            s.Row().WriteCell(1, wb.Styles.Create(o => { o.NumberFormat = "0 \"u7\""; o.Font.Bold = true; })); // One it has already.
            s.Row().WriteCell(new DateTime(2026, 1, 1)); // A built-in one.
        });
        AssertValid(bytes);

        // A workbook that is at the limit can still be filled with its own formats, and only a new one is refused.
        AssertValid(Fill(bytes, wb =>
        {
            wb.Worksheets.Open("Data").Row(1).WriteCell(5, wb.Styles.Create(o => { o.NumberFormat = "0 \"u7\""; o.Font.Italic = true; }));
            Assert.Throws<InvalidOperationException>(() => wb.Styles.Create(o => o.NumberFormat = "0 \"one more\""));
        }));
    }

    [Fact]
    public void MoreCellStylesThanExcelCanOpen_AreRefused()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            CellStyle last = wb.Styles.Default;
            for (var i = 1; i < StyleSheet.MaxCellFormats; i++) last = wb.Styles.Create(o => { o.Indent = i % 250; o.TextRotation = i / 250 % 180; o.WrapText = i >= 45_000; });
            Assert.Equal(StyleSheet.MaxCellFormats, wb.Styles.Count);
            Assert.Throws<InvalidOperationException>(() => wb.Styles.Create(o => o.Font.Bold = true));
            s.Row().WriteCell("still works", last);
        });
        Assert.Contains("count=\"64000\"", PartText(bytes, "xl/styles.xml"));
    }

    // ---- Workbooks whose styles use a namespace prefix ------------------------------------------------------------

    /// <summary>ClosedXML, MiniExcel and the Open XML SDK write their styles part with the prefix <c>x:</c>.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void StylesAddedToAPrefixedStylesPart_AreInTheMainNamespace(bool edit)
    {
        var source = Patch(Simple(), "xl/styles.xml", xml =>
        {
            var doc = XDocument.Parse(xml);
            doc.Root!.Attributes().Where(a => a.IsNamespaceDeclaration).Remove();
            doc.Root.SetAttributeValue(XNamespace.Xmlns + "x", Main.NamespaceName);
            return doc.ToString(SaveOptions.DisableFormatting);
        });
        Assert.Contains("<x:cellXfs", PartText(source, "xl/styles.xml"));

        void Change(Workbook wb)
        {
            var style = wb.Styles.Create(o =>
            {
                o.Font.Bold = o.Font.Italic = o.Font.Underline = o.Font.Strikethrough = true;
                o.Font.Color = "#FF0000";
                o.Fill.BackgroundColor = "#FFFF00";
                o.Border.Left = BorderStyle.Thin;
                o.NumberFormat = "0.000";
                o.WrapText = true;
                o.Protection.Locked = false;
            });
            wb.Styles.CreateDifferential(o => { o.Font.Bold = true; o.Font.Color = "#FF0000"; o.Fill.BackgroundColor = "#FFFF00"; o.Border.Top = BorderStyle.Thin; o.NumberFormat = "0.0000"; });
            if (edit)
            {
                var cells = wb.Worksheets.Edit("Data").Cells;
                cells["A3"].Value = new DateTime(2026, 12, 24);
                cells["B3"].Value = 1.5;
                cells["B3"].Style = style;
            }
            else
            {
                wb.Worksheets.Open("Data").Row(3).WriteCell(new DateTime(2026, 12, 24)).WriteCell(1.5, style);
            }
        }

        var result = edit ? Edit(source, Change) : Fill(source, Change);
        AssertValid(result);
        var styles = XDocument.Parse(PartText(result, "xl/styles.xml"));
        Assert.All(styles.Descendants(), e => Assert.Equal(Main, e.Name.Namespace));
        Assert.Equal((string)styles.Descendants(Main + "cellXfs").Single().Attribute("count")!, styles.Descendants(Main + "cellXfs").Single().Elements(Main + "xf").Count().ToString());
        using var reader = ExcelReader.Open(new MemoryStream(result));
        Assert.Equal(new DateTime(2026, 12, 24), reader.ReadRows("Data").Single(r => r.Index == 3)[0]);
    }
}
