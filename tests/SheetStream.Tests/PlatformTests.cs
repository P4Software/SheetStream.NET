using System.Globalization;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream.Tests;

/// <summary>Every choice an enumeration offers, every type a cell takes, Excel's own formula results, and what depends on the system.</summary>
public class PlatformTests
{
    /// <summary>Excel does not open a file whose extension says another kind than its content.</summary>
    [Theory]
    [InlineData("a.xlsx", "spreadsheetml.sheet.main+xml")]
    [InlineData("a.XLTX", "spreadsheetml.template.main+xml")]
    [InlineData("a.xlsm", "ms-excel.sheet.macroEnabled.main+xml")]
    [InlineData("a.xltm", "ms-excel.template.macroEnabled.main+xml")]
    [InlineData("a.tmp", "spreadsheetml.sheet.main+xml")]
    public void ANewFile_IsOfTheKindItsExtensionSays(string name, string type)
    {
        var folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "ss-" + Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            var path = Path.Combine(folder, name);
            using (var package = ExcelPackage.Create(path))
            {
                package.Workbook.Worksheets.Add("S").Row().WriteCell(1);
                package.Save();
            }
            using var zip = new ZipArchive(File.OpenRead(path));
            Assert.Contains(type, new StreamReader(zip.GetEntry("[Content_Types].xml")!.Open()).ReadToEnd());
        }
        finally { Directory.Delete(folder, true); }
    }

    // ----- Every choice of every feature ----------------------------------------------------------------------

    public static IEnumerable<object[]> Choices()
        => new[] { typeof(ConditionalOperator), typeof(IconSetType), typeof(ValidationOperator), typeof(ValidationErrorStyle), typeof(PivotFunction), typeof(ChartType),
                   typeof(LegendPosition), typeof(ChartDataLabels), typeof(PageOrientation), typeof(PaperSize), typeof(BorderStyle), typeof(HorizontalAlignment), typeof(VerticalAlignment) }
            .Select(t => new object[] { t });

    [Theory]
    [MemberData(nameof(Choices))]
    public void EveryChoice_WritesAValidWorkbook(Type type)
    {
        foreach (var choice in Enum.GetValues(type))
        {
            var bytes = ExcelPackage.CreateBytes(wb =>
            {
                var sheet = wb.Worksheets.Add("Data");
                if (choice is PageOrientation orientation) sheet.PageSetup.Orientation = orientation;
                if (choice is PaperSize paper) sheet.PageSetup.PaperSize = paper;
                var table = sheet.AddTable("Sales", "A1:B4");
                var style = wb.Styles.Create(o =>
                {
                    if (choice is BorderStyle border) o.Border.Top = border;
                    if (choice is HorizontalAlignment horizontal) o.HorizontalAlignment = horizontal;
                    if (choice is VerticalAlignment vertical) o.VerticalAlignment = vertical;
                });
                sheet.Row().WriteCells("Region", "Amount");
                for (var i = 1; i < 4; i++) sheet.Row().WriteCell("R" + i % 2, style).WriteCell(i * 1.5);
                var red = wb.Styles.CreateDifferential(o => o.Font.Color = "#FF0000");
                switch (choice)
                {
                    case ConditionalOperator op: sheet.AddConditionalFormatting("B2:B4").CellValue(op, "1", red, op.ToString().Contains("Between") ? "2" : null); break;
                    case IconSetType icons: sheet.AddConditionalFormatting("B2:B4").IconSet(icons); break;
                    case ValidationOperator op: sheet.AddDataValidation("B2:B4").WholeNumber(op, 1, op.ToString().Contains("Between") ? 2 : (long?)null); break;
                    case ValidationErrorStyle error: sheet.AddDataValidation("B2:B4").WholeNumber(ValidationOperator.Equal, 1).WithError("No", "Not this", error); break;
                    case PivotFunction function: wb.Worksheets.Add("Pivot").AddPivotTable("P", table, 1, 1).AddRowField("Region").AddDataField("Amount", function); break;
                    case ChartType or LegendPosition or ChartDataLabels:
                        var chart = sheet.AddChart(choice is ChartType t ? t : ChartType.Pie, "D2:K18");
                        chart.AddSeries("Data!$B$2:$B$4", "Data!$A$2:$A$4", "Amount");
                        if (choice is LegendPosition legend) chart.Legend = legend;
                        if (choice is ChartDataLabels labels) chart.DataLabels = labels;
                        break;
                }
            });
            PackageCheck.Open(bytes).Dispose();
        }
    }

    // ----- Every type a cell takes ----------------------------------------------------------------------------

    public enum Level { None, Low, High = 7 }

    public class Everything
    {
        public byte Byte { get; set; } = 200;
        public sbyte SByte { get; set; } = -100;
        public short Short { get; set; } = -30000;
        public ushort UShort { get; set; } = 60000;
        public int Int { get; set; } = int.MinValue;
        public uint UInt { get; set; } = uint.MaxValue;
        public long Long { get; set; } = 9007199254740992;
        public ulong ULong { get; set; } = 9007199254740992;
        public float Float { get; set; } = 1.5f;
        public double Double { get; set; } = 0.1 + 0.2;
        public decimal Decimal { get; set; } = 1234567.891m;
        public bool Bool { get; set; } = true;
        public char Char { get; set; } = 'ñ';
        public string String { get; set; } = "¿texto?";
        public DateTime Date { get; set; } = new DateTime(2026, 3, 4, 13, 30, 15);
        public TimeSpan Time { get; set; } = new TimeSpan(1, 2, 3, 4);
        public Guid Guid { get; set; } = new Guid("0f8fad5b-d9cb-469f-a165-70867728950e");
        public Level Enum { get; set; } = Level.High;
        public int? Nothing { get; set; }
        public DateTime? MaybeDate { get; set; } = new DateTime(2026, 3, 4);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EveryType_ComesBackAsItWasWritten(bool asText)
    {
        var item = new Everything();
        var properties = typeof(Everything).GetProperties();
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var sheet = wb.Worksheets.Add("S");
            if (!asText) { sheet.LoadFromCollection(new[] { item }); return; }
            // The same values as somebody would type them into text cells.
            sheet.Row().WriteCells(properties.Select(p => (object?)p.Name).ToArray());
            sheet.Row().WriteCells(properties.Select(p => p.GetValue(item) switch
            {
                DateTime d => d.ToString("s", CultureInfo.InvariantCulture),
                double d => d.ToString("R", CultureInfo.InvariantCulture),
                Level l => ((int)l).ToString(CultureInfo.InvariantCulture),
                var v => (object?)Convert.ToString(v, CultureInfo.InvariantCulture),
            }).ToArray());
        });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var back = reader.Read<Everything>("S").Single();
        foreach (var p in properties)
        {
            var (expected, actual) = (p.GetValue(item), p.GetValue(back));
            if (expected is TimeSpan time) Assert.InRange((time - (TimeSpan)actual!).Duration(), TimeSpan.Zero, TimeSpan.FromMilliseconds(1));
            else Assert.True(Equals(expected, actual), $"{p.Name}: {expected} came back as {actual}");
        }
    }

    [Fact]
    public void WriteCell_TakesEveryTypeAsObject()
    {
        var values = new object?[] { (short)-1, (byte)2, (sbyte)-3, (ushort)4, 5u, 6ul, 7L, 8f, 9.5m, TimeSpan.FromHours(12), new RichText("bold"), new Version(1, 2), null };
        var bytes = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("S").Row().WriteCells(values));
        PackageCheck.Open(bytes).Dispose();
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var row = reader.ReadRows("S").Single();
        Assert.Equal(new object?[] { -1d, 2d, -3d, 4d, 5d, 6d, 7d, 8d, 9.5 }, Enumerable.Range(0, 9).Select(i => row[i]));
        Assert.Equal(new object?[] { "bold", "1.2" }, new[] { row[10], row[11] });
    }

    // ----- Formula results as Excel calculates them -----------------------------------------------------------

    [Fact]
    public void CachedResults_AreExactlyThoseOfExcel()
    {
        // The rows and formulas of a workbook that Excel recalculated, with the value Excel gave each formula.
        using var stream = typeof(PlatformTests).Assembly.GetManifestResourceStream("ExcelFormulaResults.txt")!;
        var lines = new StreamReader(stream).ReadToEnd().Replace("\r", "").TrimEnd('\n').Split('\n');
        var gap = Array.IndexOf(lines, "");
        var formulas = lines.Skip(gap + 1).Select(l => l.Split('\t')).ToList();
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var sheet = wb.Worksheets.Add("S").CacheFormulaResults();
            foreach (var line in lines.Take(gap))
                sheet.Row().WriteCells(line.Split('\t').Select(t => t == "TRUE" ? true : t is "NaN" or "∞" or "Infinity" ? double.NaN
                    : double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? (object)d : t).ToArray());
            foreach (var f in formulas) sheet.Row().WriteFormula(f[0]);
        });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var results = reader.ReadRows("S").Skip(gap).Select(r => r.Values.Count == 0 ? null : r[0]).ToList();
        Assert.Equal(formulas.Count, results.Count);
        var cached = 0;
        for (var i = 0; i < results.Count; i++)
        {
            if (!(results[i] is double value)) continue; // Left to Excel, which is always right.
            cached++;
            Assert.True(formulas[i][1] != "error" && BitConverter.DoubleToInt64Bits(value) == BitConverter.DoubleToInt64Bits(double.Parse(formulas[i][1], CultureInfo.InvariantCulture)),
                $"{formulas[i][0]}: cached {value:R}, Excel says {formulas[i][1]}");
        }
        Assert.InRange(cached, 690, 764);
    }

    [Theory]
    [InlineData("SUM (A1:A2)")]
    [InlineData("SUM(A1:A3)")]         // A3 is #NUM!.
    [InlineData("AVERAGE(A3)")]
    [InlineData("MAX(A1,A3)")]
    [InlineData("A3")]
    [InlineData("123456789012345678+0")]
    public void ResultsExcelSeesDifferently_AreLeftToExcel(string formula)
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var sheet = wb.Worksheets.Add("S").CacheFormulaResults();
            sheet.Row().WriteCell(1);
            sheet.Row().WriteCell(2);
            sheet.Row().WriteCell(double.PositiveInfinity);
            sheet.Row().WriteFormula(formula).WriteFormula("COUNT(A1:A3)").WriteFormula("COUNTA(A1:A3)");
        });
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var part = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var cells = XDocument.Load(part).Descendants().Where(e => e.Name.LocalName == "f").Select(f => f.Parent!.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value).ToArray();
        Assert.Equal(new[] { null, "2", "3" }, cells);
    }

    [Fact]
    public void RunningTotals_StayFast_AndFormulasThatReadTooMuchAreLeftToExcel()
    {
        var watch = System.Diagnostics.Stopwatch.StartNew();
        using var package = new ExcelPackage(Stream.Null);
        var sheet = package.Workbook.Worksheets.Add("S").CacheFormulaResults();
        // 200,000 rows would read 20 billion cells one by one.
        for (var i = 1; i <= 200_000; i++) sheet.Row().WriteCell(1).WriteFormula($"SUM(A$1:A{i})");
        package.Save();
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(30), $"It took {watch.Elapsed.TotalSeconds:0} s.");
    }

    // ----- Files ----------------------------------------------------------------------------------------------

    [Fact]
    public void NamesThatDifferOnlyInCase_AreOneFileOrTwo_AsTheFolderSaysSo()
    {
        var folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "sheetstream-case-" + Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            string upper = Path.Combine(folder, "Budget.xlsx"), lower = Path.Combine(folder, "budget.xlsx");
            File.WriteAllBytes(upper, ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("S").Row().WriteCell("original")));
            var oneFile = File.Exists(lower);
            for (var round = 0; round < 2; round++) // The second time both exist.
            {
                using var package = ExcelPackage.Edit(upper, lower);
                package.Workbook.Worksheets.Edit("S").Cells["A1"].Value = "edited";
                package.Save();
            }
            Assert.Equal(oneFile ? 1 : 2, Directory.GetFiles(folder).Length);
            using (var reader = ExcelReader.Open(upper)) Assert.Equal(oneFile ? "edited" : "original", reader.ReadRows("S").Single()[0]);
            if (oneFile) Assert.Throws<ArgumentException>(() => ExcelPackage.OpenTemplate(upper, lower));
            else ExcelPackage.OpenTemplate(upper, lower).Dispose();
        }
        finally { Directory.Delete(folder, recursive: true); }
    }

    [Fact]
    public void Create_InAMissingFolder_NamesTheFile()
    {
        var path = Path.Combine(Path.GetTempPath(), "sheetstream-none-" + Guid.NewGuid().ToString("N"), "out.xlsx");
        Assert.Contains("out.xlsx", Assert.Throws<DirectoryNotFoundException>(() => ExcelPackage.Create(path)).Message);
    }

    [Fact]
    public void LongText_NamesTheCell_AndAFullSheetSaysSo()
    {
        using var package = new ExcelPackage(Stream.Null);
        var sheet = package.Workbook.Worksheets.Add("Notes");
        var row = sheet.Row(7).WriteCell(1);
        Assert.Contains("Cell B7 on sheet 'Notes'", Assert.Throws<ArgumentException>(() => row.WriteCell(new string('x', 40000))).Message);
        sheet.AutoFilter("A1:C500");
        Assert.Equal("Notes!$A$1:$C$1", "Notes!" + sheet.AutoFilterRange);
        sheet.Row(1048576).WriteCell(1);
        Assert.Contains("'Notes' is full", Assert.Throws<InvalidOperationException>(() => sheet.Row()).Message);
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void WorkbooksOnSharedSystems_AreReadableByTheirOwnerOnly()
    {
        if (OperatingSystem.IsWindows()) return; // There the temporary folder and the permissions belong to the user already.
        using (var file = SheetStream.Internal.TempFile.Create())
            Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite, File.GetUnixFileMode(file.Name));

        // A workbook that was private stays private when it is written again.
        var path = Path.Combine(Path.GetTempPath(), "sheetstream-mode-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            File.WriteAllBytes(path, ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("S").Row().WriteCell(1)));
            File.SetUnixFileMode(path, UnixFileMode.UserRead | UnixFileMode.UserWrite);
            using (var package = ExcelPackage.Edit(path)) { package.Workbook.Worksheets.Edit("S").Cells["A1"].Value = 2; package.Save(); }
            Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite, File.GetUnixFileMode(path));
        }
        finally { File.Delete(path); }
    }
#endif

    [Fact]
    public void Doubles_ReadBackAsTheSameNumber()
    {
        var random = new Random(11);
        var values = Enumerable.Range(1, 20_000).Select(i => i % 3 == 0 ? random.NextDouble() : i % 3 == 1 ? Math.Round(random.NextDouble() * 1000, 2) * 1.0725 : i / 7.0).ToList();
        values.Add(0.84551240822557006); // .NET Framework's own round-trip text gives the neighbour of this one.
        var bytes = ExcelPackage.CreateBytes(wb => { var s = wb.Worksheets.Add("S"); foreach (var v in values) s.Row().WriteCell(v); });
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var part = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var texts = XDocument.Load(part).Descendants().Where(e => e.Name.LocalName == "v").Select(e => e.Value).ToList();
        // XmlConvert parses exactly on every runtime for texts of seventeen digits.
        for (var i = 0; i < values.Count; i++) Assert.Equal(values[i], double.Parse(texts[i], CultureInfo.InvariantCulture));
    }
}
