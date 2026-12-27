using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using SheetStream.Reading;
using SheetStream.Styles;
using Xunit;

namespace SheetStream.Tests;

/// <summary>Settings that did nothing and values Excel cannot open: applied, or refused where they are given.</summary>
public class InputCheckTests
{
    private static string Part(byte[] file, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var r = new StreamReader(zip.GetEntry(name)!.Open());
        return r.ReadToEnd();
    }

    private static byte[] Sheet(Action<Worksheet> build) => ExcelPackage.CreateBytes(wb => build(wb.Worksheets.Add("Data")));

    private static void Refuses<T>(Action<Worksheet> build, string part) where T : Exception
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            Assert.Contains(part, Assert.Throws<T>(() => build(s)).Message);
        });
    }

    private static byte[] Template() => ExcelPackage.CreateBytes(wb =>
    {
        var s = wb.Worksheets.Add("Form");
        s.Row(1).WriteCell("Title");
        s.Row(4).WriteCells("Item", "Qty");
        s.Row(8).WriteCell("Footer");
    });

    // ------------------------------------------------------------------ number formats

    public static IEnumerable<(bool Opens, string Format)> ExcelFormats()
    {
        using var r = new StreamReader(typeof(InputCheckTests).Assembly.GetManifestResourceStream("ExcelNumberFormats.txt")!);
        while (r.ReadLine() is string line)
            if (line[0] != '#') yield return (line[0] == 'O', System.Text.RegularExpressions.Regex.Unescape(line.TrimEnd().Substring(3, line.TrimEnd().Length - 4)));
    }

    [Fact]
    public void NoNumberFormatExcelOpens_IsRefused_ExceptDotNetOnes()
    {
        var missed = 0;
        foreach (var (opens, format) in ExcelFormats())
        {
            var dotNet = Regex.IsMatch(format, @"^[CDEFGNPRX]\d{1,2}$", RegexOptions.IgnoreCase) || Regex.IsMatch(format, @"^\{0[,:}]");
            string? message = null;
            try { Create(format); }
            catch (ArgumentException e) { message = e.Message; }
            if (opens && !dotNet) Assert.True(message == null, format + " -> " + message);
            else if (message == null) missed++;
        }
        Assert.InRange(missed, 0, 50); // Of some 1,600 that Excel refuses.

        static void Create(string format) => ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("A").Row().WriteCell(1, wb.Styles.Create(o => o.NumberFormat = format)));
    }

    [Theory]
    [InlineData("N2", "#,##0.00")]
    [InlineData("{0:N2}", ".NET")]
    [InlineData("0.00 kg", "letter g")]
    [InlineData("0.00 USD", "letter S")]
    [InlineData("0 PAB", "letter B")]
    [InlineData("0;0;0;0", "fourth section")]
    [InlineData("0 \"kg", "not closed")]
    [InlineData("[Rojo]0", "[Red]")]
    public void ANumberFormatExcelCannotOpen_IsRefusedWithAReason(string format, string reason)
    {
        Refuses<ArgumentException>(s => s.Workbook.Styles.Create(o => o.NumberFormat = format), reason);
        Refuses<ArgumentException>(s => s.Workbook.Styles.CreateDifferential(o => o.NumberFormat = format), reason);
        Refuses<ArgumentException>(s => { var c = s.AddChart(ChartType.Bar, "C1:F9"); c.AddSeries("A1:A2"); c.ValueAxisNumberFormat = format; }, reason);
    }

    [Fact]
    public void EveryBuiltInFormat_CanBeUsed()
    {
        foreach (var field in typeof(NumberFormats).GetFields().Where(f => f.FieldType == typeof(string)))
            Sheet(s => s.Row().WriteCell(1, s.Workbook.Styles.Create(o => o.NumberFormat = (string)field.GetValue(null)!)));
    }

    [Fact]
    public void FontsOutsideExcelsLimits_AreRefused()
    {
        foreach (var size in new[] { 0.5, 410, double.NaN, double.PositiveInfinity })
            Refuses<ArgumentOutOfRangeException>(s => s.Workbook.Styles.Create(o => o.Font.Size = size), "between 1 and 409");
        Refuses<ArgumentException>(s => s.Workbook.Styles.Create(o => o.Font.Name = new string('F', 32)), "31");
        Refuses<ArgumentException>(s => s.Workbook.Styles.Create(o => o.Font.Name = "Cali\u0001bri"), "U+0001");
        Sheet(s => s.Row().WriteCell("x", s.Workbook.Styles.Create(o => { o.Font.Name = new string('F', 31); o.Font.Size = 409; })));
    }

    // ------------------------------------------------------------------ columns

    [Fact]
    public void AColumnStyle_AppliesToCellsWithoutOneOfTheirOwn()
    {
        int money = 0, row = 0, own = 0;
        var file = Sheet(s =>
        {
            var styles = s.Workbook.Styles;
            var m = styles.Create(o => o.NumberFormat = "#,##0.00");
            var fill = styles.Create(o => o.Fill.BackgroundColor = "#FFFF00");
            var bold = styles.Create(o => o.Font.Bold = true);
            (money, row, own) = (m.Id, fill.Id, bold.Id);
            s.Column(2).SetStyle(m);
            s.Column(3).SetStyle(fill);
            s.Row(1).WriteCell("a").WriteCell(1.5).WriteCell(new DateTime(2026, 12, 27)).WriteCell(4);
            s.Row(2).WriteCell("a").WriteCell(1.5, bold).WriteCell("t").WriteCell(4);
            s.Row(3, fill).WriteCell("a").WriteCell(1.5);
            s.Row(4).WriteCell("a").WriteCell(2.5, styles.Default).WriteCell(new DateTime(2026, 12, 28));
        });
        var xml = Part(file, "xl/worksheets/sheet1.xml");
        Assert.Contains($"<c s=\"{money}\"><v>1.5</v></c>", xml);
        Assert.Contains($"<c s=\"{own}\"><v>1.5</v></c>", xml);
        Assert.Contains($"<c s=\"{row}\"><v>1.5</v></c>", xml);
        Assert.Contains("<c><v>2.5</v></c>", xml);
        Assert.Contains("<c><v>4</v></c>", xml);
        // The dates have the column's fill and a date format, one derived style for both.
        var dates = Regex.Matches(xml, "<c s=\"(\\d+)\"><v>4638[34]</v>").Cast<Match>().Select(m => m.Groups[1].Value).ToArray();
        Assert.Equal(2, dates.Length);
        Assert.Equal(dates[0], dates[1]);
        using var reader = ExcelReader.Open(new MemoryStream(file));
        Assert.Equal(new DateTime(2026, 12, 27), reader.ReadRows("Data").First()[2]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AKeptColumnHandle_CannotChangeAfterTheFirstRow(bool autoFit)
    {
        Sheet(s =>
        {
            if (autoFit) s.AutoFitColumns();
            var column = s.Column(1);
            var range = s.Columns(2, 3);
            var style = s.Workbook.Styles.Create(o => o.Font.Bold = true);
            s.Row().WriteCell("x");
            Assert.Throws<InvalidOperationException>(() => column.SetStyle(style));
            Assert.Throws<InvalidOperationException>(() => range.SetStyle(style));
            if (autoFit) { column.SetWidth(20); return; } // The header is still to come.
            Assert.Throws<InvalidOperationException>(() => column.SetWidth(20));
            Assert.Throws<InvalidOperationException>(() => column.Hide());
            Assert.Throws<InvalidOperationException>(() => range.SetOutlineLevel(1));
        });
    }

    [Fact]
    public void SizesAndPanesOutsideTheSheet_AreRefused()
    {
        Refuses<ArgumentOutOfRangeException>(s => s.Column(1).SetWidth(double.NaN), "0 and 255");
        Refuses<ArgumentOutOfRangeException>(s => s.Row(1, null, double.NaN), "0 and 409");
        Refuses<ArgumentOutOfRangeException>(s => s.AutoFitColumns(double.NaN), "minWidth");
        Refuses<ArgumentOutOfRangeException>(s => s.FreezePanes(1048576), "1048575");
        Refuses<ArgumentOutOfRangeException>(s => s.FreezePanes(0, 16384), "16383");
    }

    // ------------------------------------------------------------------ names and formulas

    [Fact] // Not an attribute argument: the compiler stores those as UTF-8, which has no lone surrogates.
    public void ASheetNameWithHalfACharacter_IsRefused() => Refuses<ArgumentException>(s => s.Workbook.Worksheets.Add("Lone\uD800"), "U+D800");

    [Theory]
    [InlineData("Q4 \u000BReport")]
    [InlineData("Tab\tName")]
    [InlineData("Line\nBreak")]
    [InlineData("\uFFFE")]
    public void ASheetNameAFileCannotHold_IsRefusedWhenTheSheetIsAdded(string name)
        => Refuses<ArgumentException>(s => s.Workbook.Worksheets.Add(name), "sheet name holds the character U+");

    [Theory]
    [InlineData("TRUE", false)]
    [InlineData("false", false)]
    [InlineData("R1Data", false)]
    [InlineData("C19Cases", false)]
    [InlineData("R2D2", false)]
    [InlineData("RC1x", false)]
    [InlineData("r1_a", false)]
    [InlineData("C16384x", false)]
    [InlineData("AB12", false)]
    [InlineData("R1.a", true)]
    [InlineData("C16385x", true)]
    [InlineData("R1048577", true)]
    [InlineData("R0x", true)]
    [InlineData("RCx", true)]
    [InlineData("Rate", true)]
    [InlineData("Cost", true)]
    [InlineData("NULL", true)]
    public void NamesFollowExcel(string name, bool allowed)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.Row().WriteCell("x");
            if (allowed) { wb.DefinedNames.Add(name, "Data!A1"); return; }
            Assert.StartsWith("Defined name", Assert.Throws<ArgumentException>(() => wb.DefinedNames.Add(name, "Data!A1")).Message);
            Assert.StartsWith("Table name", Assert.Throws<ArgumentException>(() => s.AddTable(name, "C1:D5", new[] { "a", "b" })).Message);
        });
        if (allowed) Sheet(s => { s.AddTable(name, "A1:B2"); s.Row().WriteCells("a", "b"); s.Row().WriteCells(1, 2); });
    }

    [Fact]
    public void ARefusedTable_LeavesItsNameFree_AndNamesDoNotClash()
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            Assert.Throws<ArgumentException>(() => s.AddTable("Sales", "A1:B3", new[] { "only one" }));
            s.AddTable("Sales", "A1:B3");
            Assert.Contains("name of a table", Assert.Throws<ArgumentException>(() => wb.DefinedNames.Add("SALES", "Data!A1")).Message);
            wb.DefinedNames.Add("Rate", "=0.07");
            Assert.Throws<ArgumentException>(() => s.AddTable("rate", "D1:E3"));
            s.Row().WriteCells("a", "b");
        });
    }

    [Fact]
    public void FormulasLongerThanExcelOpens_AreRefused()
    {
        string Formula(int length)
        {
            var f = "LEN(";
            while (length - 1 - f.Length > 260) f += "\"" + new string('a', 200) + "\"&";
            return f + "\"" + new string('a', length - 3 - f.Length) + "\")";
        }
        Assert.Equal(8192, Formula(8192).Length);
        Sheet(s => { s.Row().WriteFormula("=" + Formula(8192)); s.Workbook.DefinedNames.Add("Long", Formula(8191)); });
        Refuses<ArgumentException>(s => s.Row().WriteFormula(Formula(8193)), "8,193");
        Refuses<ArgumentException>(s => s.Cells[1, 1].Formula = Formula(8193), "8,193");
        Refuses<ArgumentException>(s => s.Workbook.DefinedNames.Add("Long", Formula(8192)), "8,191");
    }

    // ------------------------------------------------------------------ page setup and comments

    [Fact]
    public void PageSetup_IsCheckedWhenItIsSet()
    {
        Refuses<ArgumentOutOfRangeException>(s => s.PageSetup.Scale = 5, "10 and 400");
        Refuses<ArgumentOutOfRangeException>(s => s.PageSetup.FitToWidth = -1, "0 (automatic)");
        Refuses<ArgumentOutOfRangeException>(s => s.PageSetup.Margins = (double.NaN, 1, 1, 1, 1, 1), "inches");
        Refuses<ArgumentOutOfRangeException>(s => s.PageSetup.PrintTitleRows = (0, 1), "From");
        Refuses<ArgumentOutOfRangeException>(s => s.PageSetup.PrintTitleColumns = (3, 2), "From");
        Refuses<ArgumentException>(s => s.PageSetup.PrintArea = "nowhere!", "");
        Refuses<ArgumentException>(s => s.PageSetup.Header = new string('h', 254), "256"); // "&C" is put in front.
        Sheet(s => s.PageSetup.Header = new string('h', 253));
    }

    [Fact]
    public void AnAmpersandInAHeader_CanBePrinted()
    {
        Assert.Equal("R&&L", PageSetup.EscapeText("R&L"));
        var xml = Part(Sheet(s => s.PageSetup.Header = PageSetup.EscapeText("R&L")), "xl/worksheets/sheet1.xml");
        Assert.Contains("<oddHeader>&amp;CR&amp;&amp;L</oddHeader>", xml);
    }

    [Fact]
    public void Comments_OnePerCell_WithinExcelsLimits()
    {
        Refuses<ArgumentException>(s => { s.AddComment(1, 1, "a"); s.AddComment(1, 1, "b"); }, "A1");
        Refuses<ArgumentException>(s => s.AddComment(1, 1, new string('x', 32768)), "32,768");
        var vml = Part(Sheet(s => s.AddComment(1048576, 16384, "corner").AddComment(1, 1, "a")), "xl/drawings/vmlDrawing1.vml");
        Assert.Contains("<x:Anchor>16381, 15, 1048571, 10, 16383, 15, 1048575, 4</x:Anchor>", vml);
        Assert.Contains("<x:Anchor>1, 15, 0, 10, 3, 15, 4, 4</x:Anchor>", vml);
    }

    // ------------------------------------------------------------------ too late, or on a template

    [Fact]
    public void ChangesAfterTheSheetIsWritten_Throw()
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var chart = s.AddChart(ChartType.Bar, "D1:H9");
            chart.AddSeries("B2:B3");
            var table = s.AddTable("T", "A1:B3");
            var rule = s.AddDataValidation("C1:C5").List("a", "b");
            s.Row().WriteCells("a", "b");
            s.Row().WriteCells(1, 2);
            wb.Worksheets.Add("Next");
            Assert.Throws<InvalidOperationException>(() => chart.Title = "late");
            Assert.Throws<InvalidOperationException>(() => chart.AddSeries("A2:A3"));
            Assert.Throws<InvalidOperationException>(() => table.StyleName = "TableStyleLight1");
            Assert.Throws<InvalidOperationException>(() => rule.WithError("x", "y"));
            Assert.Throws<InvalidOperationException>(() => s.PageSetup.Orientation = PageOrientation.Landscape);
            s.PageSetup.PrintArea = "A1:B3"; // These are written with the workbook, so they still count.
            s.Visibility = SheetVisibility.Hidden;
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OnAnEditedOrFilledSheet_WhatCannotBeWrittenThrowsAtTheCall(bool edit)
    {
        var output = new MemoryStream();
        using var package = edit ? ExcelPackage.Edit(new MemoryStream(Template()), output) : ExcelPackage.OpenTemplate(new MemoryStream(Template()), output);
        var wb = package.Workbook;
        var s = edit ? wb.Worksheets.Edit("Form") : wb.Worksheets.Open("Form");
        var refused = new Action[]
        {
            () => s.AddTable("T", "A1:B3", new[] { "a", "b" }), () => s.AddChart(ChartType.Bar, "D1:H9"), () => s.AddComment(1, 1, "x"),
            () => s.MergeCells("A1:B1"), () => s.AddDataValidation("A1:A2"), () => s.AddConditionalFormatting("A1:A2"), () => s.Protect(),
            () => s.AutoFilter(1, 1, 2), () => s.AddHyperlink(1, 1, "https://example.com"), () => s.PageSetup.Orientation = PageOrientation.Landscape,
            () => s.PageSetup.PrintArea = "A1:B2", () => s.Visibility = SheetVisibility.Hidden, () => wb.Properties.Title = "x",
            () => wb.DefinedNames.Add("Rate", "=1"), () => wb.Protect("x"), () => s.Column(1).SetWidth(9), () => s.AutoFitColumns(),
        };
        foreach (var call in refused) Assert.Contains("Excel", Assert.Throws<NotSupportedException>(call).Message);
        if (edit) s.Cells[2, 1].Value = "still works";
        else s.Row(5).WriteCell("still works");
        package.Save();
        using var reader = ExcelReader.Open(new MemoryStream(output.ToArray()));
        Assert.Contains(reader.ReadRows("Form"), r => Equals(r[0], "still works"));
    }

    // ------------------------------------------------------------------ loads

    public class Item
    {
        public string Name { get; set; } = "";
        [SheetColumn("Order total")] public decimal Total { get; set; }
    }

#if NET8_0_OR_GREATER
    [Fact]
    public async Task ItemsTypedObject_TakeTheirColumnsFromTheFirst()
    {
        IDictionary<string, object?> dynamicRow = new System.Dynamic.ExpandoObject();
        dynamicRow["Sku"] = "A-1";
        dynamicRow["Qty"] = 3;
        var file = await ExcelPackage.CreateBytesAsync(async wb =>
        {
            wb.Worksheets.Add("Anonymous").LoadFromCollection(new List<object> { new { Id = 1, City = "Colón" }, new { Id = 2, City = "David" } });
            wb.Worksheets.Add("Dynamic").LoadFromCollection(new List<dynamic> { dynamicRow });
            var loaded = await wb.Worksheets.Add("Async").LoadFromAsyncEnumerable(Stream<dynamic>(dynamicRow), new LoadOptions { TableName = "Stock" });
            Assert.Equal(new[] { "Sku", "Qty" }, loaded.Headers);
            Assert.Equal("Stock", loaded.Table!.Name);
            Assert.Equal(1, loaded.DataRows);
        });
        using var reader = ExcelReader.Open(new MemoryStream(file));
        Assert.Equal(new object?[] { "Id", "City", 1.0, "Colón", 2.0, "David" }, reader.ReadRows("Anonymous").SelectMany(r => new[] { r[0], r[1] }));
        foreach (var sheet in new[] { "Dynamic", "Async" })
            Assert.Equal(new object?[] { "Sku", "Qty", "A-1", 3.0 }, reader.ReadRows(sheet).SelectMany(r => new[] { r[0], r[1] }));
    }
#endif

#if NET8_0_OR_GREATER
    private static async IAsyncEnumerable<T> Stream<T>(params T[] items)
    {
        foreach (var item in items) { await Task.Yield(); yield return item; }
    }
#endif

    [Fact]
    public void CollectionsWithoutColumns_AreRefused_AndEmptyOnesAreFine()
    {
        Refuses<ArgumentException>(s => s.LoadFromCollection(new[] { 1, 2 }), "Int32");
        Refuses<ArgumentException>(s => s.LoadFromCollection(new[] { "a" }), "String");
        Refuses<ArgumentException>(s => s.LoadFromCollection(new[] { DateTime.Today }), "DateTime");
        Refuses<ArgumentException>(s => s.LoadFromCollection(new List<object> { new object[] { 1 } }), "LoadFromArrays");
        Refuses<ArgumentException>(s => s.LoadFromCollection(new List<object> { new Item(), new { A = 1 } }), "Load each kind");
        Refuses<ArgumentException>(s => s.LoadFromCollection(new List<object?> { null, new Item() }), "first item is null");
        Sheet(s => Assert.Equal(0, s.LoadFromCollection(new List<object>()).DataRows));
        Sheet(s => Assert.Equal(1, s.LoadFromCollection(new List<Item>()).LastRow));
    }

    [Fact]
    public void ATableThatCannotBeMade_IsReportedBeforeAnyRowIsRead()
    {
        IEnumerable<Item> Items(List<string> log) { log.Add("read"); yield return new Item(); log.Add("read more"); }
        Sheet(s =>
        {
            var log = new List<string>();
            Assert.Throws<ArgumentException>(() => s.LoadFromCollection(Items(log), new LoadOptions { TableName = "Orders 2026" }));
            Assert.DoesNotContain("read more", log);
            Assert.Equal(0, s.CurrentRow);
            var table = new DataTable();
            table.Columns.Add("a").Caption = "X";
            table.Columns.Add("b").Caption = "x";
            Assert.Contains("two columns", Assert.Throws<ArgumentException>(() => s.LoadFromDataTable(table, new LoadOptions { TableName = "Orders" })).Message);
            Assert.Equal(0, s.CurrentRow);
        });
    }

#if NET8_0_OR_GREATER
    [Fact]
    public async Task StartRow_LoadsBelowTheDesignOfATemplate()
    {
        foreach (var isAsync in new[] { false, true })
        {
            var output = new MemoryStream();
            using (var package = ExcelPackage.OpenTemplate(new MemoryStream(Template()), output))
            {
                var s = package.Workbook.Worksheets.Open("Form");
                var options = new LoadOptions { StartRow = 5, PrintHeaders = false };
                var items = new[] { new Item { Name = "Widget", Total = 2 }, new Item { Name = "Gadget", Total = 3 } };
                var loaded = isAsync ? await s.LoadFromAsyncEnumerable(Stream(items), options) : s.LoadFromCollection(items, options);
                Assert.Equal("A5:B6", loaded.Range);
                package.Save();
            }
            using var reader = ExcelReader.Open(new MemoryStream(output.ToArray()));
            Assert.Equal(new object?[] { "Title", "Item", "Widget", "Gadget", "Footer" }, reader.ReadRows("Form").Select(r => r[0]));
        }
        Refuses<ArgumentOutOfRangeException>(s => { s.Row(3).WriteCell(1); s.LoadFromCollection(new[] { new Item() }, new LoadOptions { StartRow = 3 }); }, "below the last row");
    }
#endif

    // ------------------------------------------------------------------ values

    [Fact]
    public void AListIsNotTheValueOfACell()
    {
        Refuses<ArgumentException>(s => s.Row().WriteCells(new List<int> { 1, 2 }), "A1");
        Refuses<ArgumentException>(s => s.Row().WriteCell(1).WriteCell((object)new byte[] { 1 }), "B1");
        Refuses<ArgumentException>(s => s.Cells[1, 1].Value = new List<int>(), "one value");
        Sheet(s => s.Row().WriteCells("a", 1).WriteCells(null, new object?[] { 1, "b" }));
    }

    [Fact]
    public void CharAndUlong_AreWrittenAsTheyAre()
    {
        using var reader = ExcelReader.Open(new MemoryStream(Sheet(s => s.Row().WriteCell('x').WriteCell(7UL).WriteCell(ulong.MaxValue))));
        var row = reader.ReadRows("Data").Single();
        Assert.Equal("x", row[0]);
        Assert.Equal(7.0, row[1]);
        Assert.Equal((double)ulong.MaxValue, row[2]);
    }

    public class Event { public DateTime When { get; set; } }

    [Fact]
    public void DatesExcelHasNoNumberFor_AreText()
    {
        var file = Sheet(s => s.LoadFromCollection(new[] { new Event { When = new DateTime(1899, 12, 31) }, new Event { When = new DateTime(1856, 7, 10, 8, 30, 0) }, new Event { When = new DateTime(50, 1, 1) }, new Event { When = new DateTime(1900, 1, 1) } }));
        using var reader = ExcelReader.Open(new MemoryStream(file));
        Assert.Equal(new object?[] { "When", "1899-12-31", "1856-07-10 08:30:00", "0050-01-01", new DateTime(1900, 1, 1) }, reader.ReadRows("Data").Select(r => r[0]));
        Assert.Equal(new DateTime(1856, 7, 10, 8, 30, 0), reader.Read<Event>("Data").ElementAt(1).When);
    }

    [Fact]
    public void ADateWrittenAsText_IsTextForFormulasAndHeadersToo()
    {
        var old = new DateTime(1850, 5, 6);
        var file = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            s.CacheFormulaResults();
            s.Cells[1, 1].Value = old;
            s.Cells[2, 1].Value = 5;
            s.Cells[3, 1].Formula = "SUM(A1:A2)";
            s.Cells[4, 1].Formula = "A1+1";
            var t = wb.Worksheets.Add("Table");
            t.AddTable("T", "A1:B2");
            t.Row().WriteCell(old).WriteCell("b");
            t.Row().WriteCells(1, 2);
        });
        var xml = Part(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("SUM(A1:A2)</f><v>5</v>", xml); // SUM skips text.
        Assert.DoesNotContain("A1+1</f><v>", xml);
        Assert.Contains("name=\"1850-05-06\"", Part(file, "xl/tables/table1.xml"));
    }

    public class Newest : Middle { public new string Value { get; set; } = "new"; public int Extra { get; set; } }
    public class Middle : Oldest { public int Second { get; set; } public object? Value { get; set; } }
    public class Oldest { public int First { get; set; } }

    [Fact]
    public void InheritedColumns_ComeFirst_AndAHiddenOneIsLeftOut()
        => Sheet(s => Assert.Equal(new[] { "First", "Second", "Value", "Extra" }, s.LoadFromCollection(new[] { new Newest() }).Headers));
}
