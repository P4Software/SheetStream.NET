using System.Globalization;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream.Tests;

/// <summary>
/// The cases in which 0.7.1 still wrote a file Excel refuses: overlapping merges, formulas with semicolons, table headers
/// that are not text, and edited table headers. What Excel accepts was established with Excel 16; the Open XML validator
/// notices none of these.
/// </summary>
public class ReviewFixes072Tests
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

    private static void AssertValid(byte[] workbook) => PackageCheck.Open(workbook).Dispose();

    private static List<string> ColumnNames(byte[] workbook, int table = 1)
        => XDocument.Parse(PartText(workbook, $"xl/tables/table{table}.xml")).Descendants(Main + "tableColumn").Select(c => c.Attribute("name")!.Value).ToList();

    private static List<string> Formulas(byte[] workbook, string part)
        => XDocument.Parse(PartText(workbook, part)).Descendants(Main + "f").Select(f => f.Value).ToList();

    private static object?[] Row(byte[] workbook, string sheet, int row)
    {
        using var reader = ExcelReader.Open(new MemoryStream(workbook));
        var cells = reader.ReadRows(sheet).Single(r => r.Index == row);
        return Enumerable.Range(0, cells.Values.Count).Select(i => cells[i]).ToArray();
    }

    // ---- Merges

    [Theory]
    [InlineData("A1:B2", "B2:C3")]
    [InlineData("A1:D1", "B1:C1")]
    [InlineData("A1:A5000", "A4000:B4000")]
    [InlineData("A4000:B4000", "A1:A5000")]
    [InlineData("A64:A65", "A65:A66")]
    public void OverlappingMerges_AreRefused(string first, string second)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.MergeCells(first);
            var ex = Assert.Throws<ArgumentException>(() => s.MergeCells(second));
            Assert.Contains(first, ex.Message);
            Assert.Contains(second, ex.Message);
        });
    }

    [Fact]
    public void AdjacentMerges_AndTheSameMergeTwice_AreFine()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.MergeCells("A1:B2").MergeCells("C1:D2").MergeCells("A3:D3").MergeCells("A1:B2");
        });
        Assert.Equal(new[] { "A1:B2", "C1:D2", "A3:D3" },
            XDocument.Parse(PartText(bytes, "xl/worksheets/sheet1.xml")).Descendants(Main + "mergeCell").Select(m => m.Attribute("ref")!.Value));
        AssertValid(bytes);
    }

    [Fact]
    public void RandomMerges_AreJudgedAsAPlainComparisonWould()
    {
        var random = new Random(72);
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var kept = new List<(int R1, int C1, int R2, int C2)>();
            for (var i = 0; i < 3000; i++)
            {
                int r1 = random.Next(1, 6000), c1 = random.Next(1, 40);
                int r2 = r1 + (random.Next(20) == 0 ? random.Next(3000) : random.Next(4)), c2 = c1 + random.Next(1, 4);
                var overlaps = kept.Any(k => k != (r1, c1, r2, c2) && k.R1 <= r2 && r1 <= k.R2 && k.C1 <= c2 && c1 <= k.C2);
                if (overlaps) Assert.Throws<ArgumentException>(() => s.MergeCells(r1, c1, r2, c2));
                else { s.MergeCells(r1, c1, r2, c2); kept.Add((r1, c1, r2, c2)); }
            }
            Assert.InRange(kept.Count, 100, 2900);
        });
    }

    [Fact]
    public void AMergeInsideATable_IsRefused_InEitherOrder()
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Stock", "A1:B3", new[] { "Item", "Qty" });
            Assert.Contains("Stock", Assert.Throws<ArgumentException>(() => s.MergeCells("B3:C4")).Message);
            s.MergeCells("A5:B5");
            Assert.Contains("A5:B5", Assert.Throws<ArgumentException>(() => s.AddTable("Other", "A5:B7")).Message);
            s.Row(1).WriteCells("Item", "Qty");
        });
    }

    // ---- Formulas

    [Theory]
    [InlineData("SUM(A1;B1)")]
    [InlineData("=IF(A1>1;\"a;b\";\"c\")")]
    [InlineData("SUM('My;Sheet'!A1;B1)")]
    [InlineData("SUM({1;2};3)")]
    [InlineData("SUM(Stock[a;b];1)")]
    public void SemicolonSeparators_AreRefused_WhereverAFormulaIsGiven(string formula)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var red = wb.Styles.CreateDifferential(o => o.Font.Color = "#FF0000");
            var row = s.Row();
            Assert.Contains("SUM(A1,B1)", Assert.Throws<ArgumentException>(() => row.WriteFormula(formula)).Message);
            Assert.Throws<ArgumentException>(() => row.WriteFormula(formula, 1.0));
            Assert.Throws<ArgumentException>(() => row.WriteFormula(formula, "x"));
            Assert.Throws<ArgumentException>(() => row.WriteFormula(formula, true));
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A3").Expression(formula, red));
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A3").CellValue(ConditionalOperator.Equal, formula, red));
            Assert.Throws<ArgumentException>(() => s.AddDataValidation("A1:A3").Custom(formula));
            Assert.Throws<ArgumentException>(() => wb.DefinedNames.Add("Total", formula));
            row.WriteFormula("1+1"); // Nothing was left behind.
            var cells = wb.Worksheets.Add("Random").Cells;
            Assert.Throws<ArgumentException>(() => cells["A1"].Formula = formula);
        });
    }

    [Theory]
    [InlineData("SUM({1,2;3,4})")]
    [InlineData("A1&\"a;\"\"b;\"")]
    [InlineData("SUM('a;''b'!A1:A2)")]
    [InlineData("SUM(Stock[x;y])")]
    [InlineData("SUM(Stock[it''s \"q\"; '[z']])")]
    public void SemicolonsWithAnotherMeaning_AreKept(string formula)
    {
        var bytes = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Data").Row().WriteFormula(formula));
        Assert.Equal(formula, Assert.Single(Formulas(bytes, "xl/worksheets/sheet1.xml")));
    }

    // ---- Table headers that are not text

    [Fact]
    public void NonTextHeaders_BecomeTheTextTheyShow_AndKeepTheirStyle()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var month = wb.Styles.Create(o => { o.NumberFormat = "mmm yyyy"; o.Font.Bold = true; });
            var money = wb.Styles.Create(o => o.NumberFormat = "#,##0.00");
            s.AddTable("Stock", "B1:K2");
            s.Row(1).WriteCell(5).WriteCell(2026).WriteCell(2.5).WriteCell(true).WriteCell(new DateTime(2026, 3, 9)).WriteCell(new DateTime(2026, 3, 9, 14, 5, 0))
                .WriteCell(new DateTime(2026, 3, 9), month).WriteCell(1234.5m, money).WriteCell(TimeSpan.FromHours(26.5)).WriteCell(7L).WriteCell((object)8).WriteCell(9);
            s.Row(2).WriteCell(1);
        });
        var expected = new[] { "2026", "2.5", "TRUE", "2026-03-09", "2026-03-09 14:05", "Mar 2026", "1,234.50", "26:30:00", "7", "8" };
        Assert.Equal(expected, ColumnNames(bytes));
        var row = Row(bytes, "Data", 1);
        Assert.Equal(5.0, row[0]);  // Outside the table a number stays a number.
        Assert.Equal(9.0, row[11]);
        Assert.Equal(expected, row.Skip(1).Take(10));
        var styled = XDocument.Parse(PartText(bytes, "xl/worksheets/sheet1.xml")).Descendants(Main + "row").First().Elements(Main + "c").ElementAt(7);
        Assert.NotNull(styled.Attribute("s"));
        AssertValid(bytes);
    }

    [Theory]
    [InlineData("dd/mm/yyyy", "09/03/2026")]
    [InlineData("d-mmm-yy", "9-Mar-26")]
    [InlineData("[$-409]dddd, mmmm d", "Monday, March 9")]
    [InlineData("yyyy\"-W\"mm", "2026-W03")]
    [InlineData("h:mm AM/PM", "2:05 PM")]
    [InlineData("hh:mm:ss", "14:05:07")]
    [InlineData("mm:ss.00", "05:07.25")]
    [InlineData("mmmmm\\.yy", "M.26")]
    public void DateHeaders_FollowTheirFormat_InEveryCulture(string format, string expected)
    {
        var before = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo("es-PA");
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                var s = wb.Worksheets.Add("Data");
                s.AddTable("Stock", "A1:A2");
                s.Row(1).WriteCell(new DateTime(2026, 3, 9, 14, 5, 7, 250), wb.Styles.Create(o => o.NumberFormat = format));
            });
            Assert.Equal(expected, Assert.Single(ColumnNames(bytes)));
        }
        finally { CultureInfo.CurrentCulture = before; }
    }

    [Fact]
    public void NonTextHeaders_ThroughCells_AndWithGivenNames()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Stock", "A1:B2", new[] { "2025", "Year 2026" });
            s.Cells["A1"].Value = 2025;
            s.Cells["B1"].Value = 2026; // The given name is what the column is called, so the cell shows it.
        });
        Assert.Equal(new object[] { "2025", "Year 2026" }, Row(bytes, "Data", 1));
        Assert.Equal(new[] { "2025", "Year 2026" }, ColumnNames(bytes));
    }

    [Fact]
    public void GivenNamesThatDoNotMatchTheHeaderRow_AreRefused()
    {
        static void Write(Action<RowWriter> header) => ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Stock", "A1:B2", new[] { "Item", "Qty" });
            header(s.Row(1));
        });

        Assert.Contains("'Quantity'", Assert.Throws<InvalidOperationException>(() => Write(r => r.WriteCells("Item", "Quantity"))).Message);
        Assert.Contains("B1", Assert.Throws<InvalidOperationException>(() => Write(r => r.WriteCell("Item"))).Message);
        Assert.Contains("A1", Assert.Throws<InvalidOperationException>(() => Write(r => { })).Message);
        Write(r => r.WriteCells("Item", "QTY")); // Excel does not mind the case.
    }

    [Fact]
    public void FormulaHeaders_NeedATextResult_AndLongHeadersAreRefused()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Stock", "A1:A2");
            var row = s.Row(1);
            Assert.Throws<InvalidOperationException>(() => row.WriteFormula("2000+26"));
            Assert.Throws<InvalidOperationException>(() => row.WriteFormula("2000+26", 2026.0));
            Assert.Throws<InvalidOperationException>(() => row.WriteFormula("1=1", true));
            row.WriteFormula("\"Q\"&\"ty\"", "Qty");
        });
        Assert.Equal("Qty", Assert.Single(ColumnNames(bytes)));

        Assert.Contains("255", Assert.Throws<InvalidOperationException>(() => ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.AddTable("Stock", "A1:A2");
            s.Row(1).WriteCell(new string('x', 256));
        })).Message);
    }

    // ---- Edited table headers

    /// <summary>
    /// "Before" uses the table from above it in the workbook order, "Stock" holds it (header in row 3, a formula above and
    /// a calculated column), "After" uses it from below.
    /// </summary>
    private static byte[] WithTable()
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            wb.Worksheets.Add("Before").Row().WriteFormula("SUM(Stock[Qty])", 3.0).WriteFormula("\"Stock[Qty]\"", "Stock[Qty]");
            var s = wb.Worksheets.Add("Stock");
            s.AddTable("Stock", "A3:C5");
            s.Row(1).WriteFormula("SUM(Stock[Qty])&\" < 9\"", "3 < 9");
            s.Row(3).WriteCells("Item", "Qty", "Double");
            s.Row(4).WriteCell("a").WriteCell(1).WriteFormula("Stock[[#This Row],[Qty]]*2", 2.0);
            s.Row(5).WriteCell("b").WriteCell(2).WriteFormula("Stock[[#This Row],[Qty]]*2", 4.0);
            wb.Worksheets.Add("After").Row().WriteFormula("SUM(Stock[Qty])+SUM(Other[Qty])+SUM(Stock[[Item]:[Qty]])", 3.0);
        });
        bytes = Patch(bytes, "xl/tables/table1.xml", t => t.Replace("name=\"Double\" />", "name=\"Double\"><calculatedColumnFormula>Stock[[#This Row],[Qty]]*2</calculatedColumnFormula></tableColumn>"));
        Assert.Contains("calculatedColumnFormula", PartText(bytes, "xl/tables/table1.xml"));
        return Patch(bytes, "xl/workbook.xml", t => t.Replace("</sheets>", "</sheets><definedNames><definedName name=\"AllQty\">Stock[Qty]</definedName></definedNames>"));
    }

    [Fact]
    public void EditingAHeader_RenamesTheColumn_AndTheFormulasThatUseIt()
    {
        var bytes = Edit(WithTable(), wb =>
        {
            var cells = wb.Worksheets.Edit("Stock").Cells;
            cells["B3"].Value = "On hand [#1]";
            cells["E1"].Formula = "MAX(Stock[Qty])"; // Written with the old name after the change: Excel would show #REF!.
        });

        Assert.Equal(new[] { "Item", "On hand [#1]", "Double" }, ColumnNames(bytes));
        const string Name = "On hand '['#1']";
        Assert.Equal(new[] { $"SUM(Stock[{Name}])&\" < 9\"", $"MAX(Stock[{Name}])", $"Stock[[#This Row],[{Name}]]*2", $"Stock[[#This Row],[{Name}]]*2" }, Formulas(bytes, "xl/worksheets/sheet2.xml"));
        Assert.Equal(new[] { $"SUM(Stock[{Name}])", "\"Stock[Qty]\"" }, Formulas(bytes, "xl/worksheets/sheet1.xml"));
        Assert.Equal($"SUM(Stock[{Name}])+SUM(Other[Qty])+SUM(Stock[[Item]:[{Name}]])", Assert.Single(Formulas(bytes, "xl/worksheets/sheet3.xml")));
        Assert.Contains($">Stock[{Name}]</definedName>", PartText(bytes, "xl/workbook.xml"));
        Assert.Contains($">Stock[[#This Row],[{Name}]]*2</calculatedColumnFormula>", PartText(bytes, "xl/tables/table1.xml"));
        Assert.Equal("3 < 9", Row(bytes, "Stock", 1)[0]); // The stored result is untouched.
        AssertValid(bytes);
    }

    [Fact]
    public void EditingAHeaderToANumberOrDate_WritesText()
    {
        var bytes = Edit(WithTable(), wb =>
        {
            var cells = wb.Worksheets.Edit("Stock").Cells;
            cells["A3"].Value = 2026;
            cells["B3"].Value = new DateTime(2026, 3, 9);
            cells["C3"].Value = new[] { new RichText("Tw") { Bold = true }, new RichText("ice") };
        });
        Assert.Equal(new[] { "2026", "2026-03-09", "Twice" }, ColumnNames(bytes));
        Assert.Equal(new object[] { "2026", "2026-03-09", "Twice" }, Row(bytes, "Stock", 3));
        AssertValid(bytes);
    }

    [Fact]
    public void SwappedHeaders_SwapInTheFormulasToo()
    {
        var bytes = Edit(WithTable(), wb =>
        {
            var cells = wb.Worksheets.Edit("Stock").Cells;
            cells["A3"].Value = "Qty";
            cells["B3"].Value = "Item";
            cells["E1"].Formula = "ROWS(Stock[Qty])"; // Both names exist, so the caller means what it says.
        });
        Assert.Equal(new[] { "Qty", "Item", "Double" }, ColumnNames(bytes));
        Assert.Equal(new[] { "SUM(Stock[Item])&\" < 9\"", "ROWS(Stock[Qty])" }, Formulas(bytes, "xl/worksheets/sheet2.xml").Take(2));
        Assert.EndsWith("SUM(Stock[[Qty]:[Item]])", Assert.Single(Formulas(bytes, "xl/worksheets/sheet3.xml")));
    }

    [Fact]
    public void ARename_IsRefused_WhenASheetAlreadyWrittenUsesTheOldName()
    {
        var output = new MemoryStream();
        using var package = ExcelPackage.Edit(new MemoryStream(WithTable()), output, leaveOpen: true);
        package.Workbook.Worksheets.Open("Before").Row(50).WriteCell(1); // Rows are written at once, and those above are copied.
        package.Workbook.Worksheets.Edit("Stock").Cells["B3"].Value = "Quantity";
        var ex = Assert.Throws<InvalidOperationException>(() => package.Save());
        Assert.Contains("'Before'", ex.Message);
        Assert.Contains("Stock[Qty]", ex.Message);

        // Sheets that are both edited are written at Save, so their order does not matter.
        foreach (var tableFirst in new[] { true, false })
        {
            var bytes = Edit(WithTable(), wb =>
            {
                if (tableFirst) wb.Worksheets.Edit("Stock").Cells["B3"].Value = "Quantity";
                wb.Worksheets.Edit("Before").Cells["A5"].Value = 1;
                if (!tableFirst) wb.Worksheets.Edit("Stock").Cells["B3"].Value = "Quantity";
            });
            Assert.Equal("SUM(Stock[Quantity])", Formulas(bytes, "xl/worksheets/sheet1.xml")[0]);
        }
    }

    [Fact]
    public void AHeader_CannotChangeOnceRowsOfAnotherSheetWereWritten()
    {
        Edit(WithTable(), wb =>
        {
            var stock = wb.Worksheets.Edit("Stock");
            stock.Cells["B3"].Value = "Quantity";
            wb.Worksheets.Open("Before").Row(50).WriteFormula("SUM(Stock[Quantity])");
            Assert.Contains("can no longer change", Assert.Throws<InvalidOperationException>(() => stock.Cells["B3"].Value = "Count").Message);
            stock.Cells["B4"].Value = 5; // The data still can.
        });
    }

    [Fact]
    public void HeadersThatExcelWouldRefuse_AreRefused()
    {
        static string Error(Action<CellCollection> change)
            => Assert.Throws<InvalidOperationException>(() => Edit(WithTable(), wb => change(wb.Worksheets.Edit("Stock").Cells))).Message;

        Assert.Contains("B3", Error(c => c["B3"].Value = null));
        Assert.Contains("B3", Error(c => c["B3"].Value = ""));
        Assert.Contains("B3", Error(c => c["B3"].Clear()));
        Assert.Contains("'item'", Error(c => c["B3"].Value = "item"));
        Assert.Contains("formula", Error(c => c["B3"].Formula = "\"Q\""));
        Assert.Contains("255", Error(c => c["B3"].Value = new string('x', 256)));
    }

    [Fact]
    public void AnUntouchedHeader_LeavesTheTableAsItWas()
    {
        var source = WithTable();
        var bytes = Edit(source, wb =>
        {
            var cells = wb.Worksheets.Edit("Stock").Cells;
            cells["B4"].Value = 10;
            cells["B3"].Value = "Qty";
            cells["A3"].Style = wb.Styles.Create(o => o.Font.Bold = true);
        });
        Assert.Equal(PartText(source, "xl/tables/table1.xml"), PartText(bytes, "xl/tables/table1.xml"));
        Assert.Equal(PartText(source, "xl/worksheets/sheet3.xml"), PartText(bytes, "xl/worksheets/sheet3.xml"));
    }

    [Fact]
    public void RewritingTheHeaderRowOfATemplate_RenamesTheColumns()
    {
        // The formula in row 1 stands above the header, so it has left before the new name is known; without it all is well.
        var source = Patch(WithTable(), "xl/worksheets/sheet2.xml", t => t.Replace("SUM(Stock[Qty])", "SUM(1)"));
        var bytes = Fill(source, wb =>
        {
            var s = wb.Worksheets.Open("Stock");
            s.Row(3).WriteCell("Item").WriteCell(2026).WriteCell("Double");
            s.Row(4).WriteCell("z").WriteCell(5).WriteFormula("Stock[[#This Row],[Qty]]*3");
        });
        Assert.Equal(new[] { "Item", "2026", "Double" }, ColumnNames(bytes));
        Assert.Equal(new[] { "Stock[[#This Row],[2026]]*3", "Stock[[#This Row],[2026]]*2" }, Formulas(bytes, "xl/worksheets/sheet2.xml").Skip(1));
        Assert.Equal("SUM(Stock[2026])", Formulas(bytes, "xl/worksheets/sheet1.xml")[0]);
        AssertValid(bytes);

        var above = Assert.Throws<InvalidOperationException>(() => Fill(WithTable(), wb => wb.Worksheets.Open("Stock").Row(3).WriteCells("Item", "Quantity", "Double")));
        Assert.Contains("Quantity", above.Message);
        var missing = Assert.Throws<InvalidOperationException>(() => Fill(source, wb => wb.Worksheets.Open("Stock").Row(3).WriteCells("Item", "Qty")));
        Assert.Contains("C3", missing.Message);
        Fill(WithTable(), wb => wb.Worksheets.Open("Stock").Row(3).WriteCells("Item", "Qty", "Double")); // The same names: nothing to rename.
    }

    [Fact]
    public void ATableWithoutAHeaderRow_IsLeftAlone()
    {
        var source = Patch(WithTable(), "xl/tables/table1.xml", t => t.Replace(" ref=\"A3:C5\" totalsRowShown", " ref=\"A3:C5\" headerRowCount=\"0\" totalsRowShown"));
        Assert.Contains("headerRowCount", PartText(source, "xl/tables/table1.xml"));
        var bytes = Edit(source, wb => wb.Worksheets.Edit("Stock").Cells["B3"].Value = 12);
        Assert.Equal(12.0, Row(bytes, "Stock", 3)[1]);
        Assert.Equal(new[] { "Item", "Qty", "Double" }, ColumnNames(bytes));
    }
}
