using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using SheetStream.Reading;
using SheetStream.Styles;
using Xunit;

namespace SheetStream.Tests;

/// <summary>Read&lt;T&gt; gives the value the sheet holds or throws; it never changes a value silently.</summary>
public class TypedReadTests
{
    public enum Color { Red = 1, Green = 2, Blue = 4 }

    [Flags]
    public enum Sides { Left = 1, Right = 2 }

    public class One<T> { public T? V { get; set; } }

    private static byte[] Sheet(params object?[] rows) => ExcelPackage.CreateBytes(wb =>
    {
        var s = wb.Worksheets.Add("Data");
        s.Row().WriteCell("V");
        foreach (var value in rows) s.Row().WriteCell(value);
    });

    private static T? ReadOne<T>(object value, CultureInfo? culture = null)
    {
        var options = new ReaderOptions();
        if (culture != null) options.Culture = culture;
        using var reader = ExcelReader.Open(new MemoryStream(Sheet(value)), false, options);
        return reader.Read<One<T>>("Data").Single().V;
    }

    /// <summary>The same sheet with a workbook that counts from 1904, or with one cell format's id replaced.</summary>
    private static byte[] Patch(byte[] file, string part, Func<string, string> change)
    {
        var stream = new MemoryStream();
        stream.Write(file, 0, file.Length);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            string xml;
            using (var r = new StreamReader(zip.GetEntry(part)!.Open())) xml = r.ReadToEnd();
            var changed = change(xml);
            Assert.NotEqual(xml, changed);
            zip.GetEntry(part)!.Delete();
            using var w = new StreamWriter(zip.CreateEntry(part).Open());
            w.Write(changed);
        }
        return stream.ToArray();
    }

    [Theory]
    [InlineData("1,5")]
    [InlineData("12,50")]
    [InlineData("0,99")]
    [InlineData("1,2345")]
    [InlineData("1.234,5")]
    [InlineData("1,,234")]
    [InlineData(",123")]
    [InlineData("abc")]
    public void TextThatIsNotAnInvariantNumber_IsRefused(string text)
    {
        Assert.Contains("ReaderOptions.Culture", Assert.Throws<FormatException>(() => ReadOne<double>(text)).Message);
        Assert.Throws<FormatException>(() => ReadOne<decimal>(text));
        Assert.Throws<FormatException>(() => ReadOne<int>(text));
    }

    [Theory]
    [InlineData("1.5", 1.5)]
    [InlineData("1,234.5", 1234.5)]
    [InlineData("-12,345,678", -12345678)]
    [InlineData(" 7 ", 7)]
    [InlineData("1.5E+3", 1500)]
    public void InvariantNumberText_IsRead(string text, double expected)
    {
        Assert.Equal(expected, ReadOne<double>(text));
        Assert.Equal((decimal)expected, ReadOne<decimal>(text));
    }

    [Fact]
    public void ACulture_ReadsItsOwnNumbersAndDates()
    {
        var spanish = CultureInfo.GetCultureInfo("es-ES");
        Assert.Equal(1.5, ReadOne<double>("1,5", spanish));
        Assert.Equal(1234.5m, ReadOne<decimal>("1.234,5", spanish));
        Assert.Throws<FormatException>(() => ReadOne<double>("1.5", spanish));
        Assert.Equal(new DateTime(2026, 4, 3), ReadOne<DateTime>("03/04/2026", spanish));
        Assert.Equal(1.5, ReadOne<double>(1.5, spanish)); // A real number does not depend on it.
        Assert.Equal(1234.5, ReadOne<double>("1 234,5", CultureInfo.GetCultureInfo("fr-FR")));

        using var reader = ExcelReader.Open(new MemoryStream(Sheet("1,5", "31/12/2026")), false, new ReaderOptions { Culture = spanish });
        var rows = reader.ReadRows("Data").ToList();
        Assert.Equal(1.5, rows[1].GetDouble(0));
        Assert.Equal(new DateTime(2026, 12, 31), rows[2].GetDateTime(0));
    }

    [Theory]
    [InlineData(2.5)]
    [InlineData(3.5)]
    [InlineData(-0.5)]
    [InlineData(1e30)]
    public void AFractionOrTooLargeNumber_ForAnIntegerMember_IsRefused(double value)
    {
        Assert.Contains("Row 2, column A", Assert.Throws<FormatException>(() => ReadOne<int>(value)).Message);
        Assert.Throws<FormatException>(() => ReadOne<long?>(value));
    }

    [Fact]
    public void CalculationResidue_IsStillAnInteger()
    {
        Assert.Equal(3, ReadOne<int>(2.9999999999999996));
        Assert.Equal(3, ReadOne<int>(3.0000000000000004));
        Assert.Equal(9007199254740991L, ReadOne<long>(9007199254740991L));
        Assert.Equal(1234, ReadOne<int>("1,234"));
    }

    [Fact]
    public void AnEnum_AcceptsOnlyItsValues_UnlessFlags()
    {
        Assert.Equal(Color.Blue, ReadOne<Color>(4));
        Assert.Equal(Color.Green, ReadOne<Color>("green"));
        foreach (var wrong in new object[] { 99, 3, 1.6, "99", "Purple" })
            Assert.Throws<FormatException>(() => ReadOne<Color>(wrong));
        Assert.Equal(Sides.Left | Sides.Right, ReadOne<Sides>(3));
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void DatesAndTimes_SurviveTheRoundTrip()
    {
        var day = new DateOnly(2026, 4, 3);
        var time = new TimeOnly(13, 5, 6);
        Assert.Equal(day, ReadOne<DateOnly>(day));
        Assert.Equal(time, ReadOne<TimeOnly>(time));
        Assert.Equal(day, ReadOne<DateOnly>("2026-04-03"));
        Assert.Equal(time, ReadOne<TimeOnly>("13:05:06"));
        Assert.Equal(day, ReadOne<DateOnly>(new DateTime(2026, 4, 3, 10, 0, 0)));

        using var reader = ExcelReader.Open(new MemoryStream(Sheet(day, time)));
        var rows = reader.ReadRows("Data").ToList();
        Assert.Equal(new DateTime(2026, 4, 3), rows[1][0]);
        Assert.Equal(time.ToTimeSpan(), Assert.IsType<DateTime>(rows[2][0]).TimeOfDay);
    }
#endif

    [Fact]
    public void WholeSeconds_AreReadAsWholeSeconds()
    {
        var bytes = Sheet(Enumerable.Range(0, 100_000).Select(i => (object?)TimeSpan.FromSeconds(i)).ToArray());
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var i = 0;
        foreach (var item in reader.Read<One<TimeSpan>>("Data")) Assert.Equal(TimeSpan.FromSeconds(i++), item.V);
        Assert.Equal(100_000, i);
    }

    [Fact]
    public void AnOffset_DoesNotDependOnTheMachine()
    {
        Assert.Equal(new DateTimeOffset(2026, 6, 1, 12, 0, 0, TimeSpan.Zero), ReadOne<DateTimeOffset>(new DateTime(2026, 6, 1, 12, 0, 0)));
        Assert.Equal(TimeSpan.FromHours(9), ReadOne<DateTimeOffset>("2026-06-01T12:00:00+09:00").Offset);
    }

    [Fact]
    public void ADateForATextMember_IsIsoText()
        => Assert.Equal("2025-12-09 12:00:00", ReadOne<string>(new DateTime(2025, 12, 9, 12, 0, 0)));

    [Fact]
    public void UrisAndBlankCharacters_AreReadBack()
    {
        Assert.Equal(new Uri("https://example.com/x"), ReadOne<Uri>("https://example.com/x"));
        Assert.Equal(' ', ReadOne<char>(" "));
    }

    [Fact]
    public void APlainNumber_IsADateOfTheWorkbooksDateSystem()
    {
        var bytes = Patch(Sheet(100.0), "xl/workbook.xml", x => x.Contains("<workbookPr") ? x.Replace("<workbookPr", "<workbookPr date1904=\"1\"") : x.Replace("<sheets>", "<workbookPr date1904=\"1\"/><sheets>"));
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(new DateTime(1904, 4, 10), reader.Read<One<DateTime>>("Data").Single().V);
        Assert.Equal(new DateTime(1904, 4, 10), reader.ReadRows("Data").Last().GetDateTime(0));
    }

    [Theory]
    [InlineData(-657435)]
    [InlineData(2958465.999999999)]
    [InlineData(2958466)]
    public void ANumberAtTheEdgeOfTheDates_ReadsAsTheNumber(double serial)
    {
        var bytes = ExcelPackage.CreateBytes(wb =>
        {
            var date = wb.Styles.Create(o => o.NumberFormat = NumberFormats.Date);
            var s = wb.Worksheets.Add("Data");
            s.Row().WriteCell("V");
            s.Row().WriteCell(serial, date);
        });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        var row = reader.ReadRows("Data").Last();
        Assert.Equal(serial, row[0]);
        Assert.Throws<FormatException>(() => row.GetDateTime(0));
        Assert.Throws<FormatException>(() => reader.Read<One<DateTime>>("Data").ToList());
    }

    [Theory]
    [InlineData(31, typeof(DateTime))]
    [InlineData(57, typeof(DateTime))]
    [InlineData(71, typeof(DateTime))]
    [InlineData(79, typeof(TimeSpan))]
    [InlineData(60, typeof(double))]
    public void FormatsOfAsianLocales_AreRecognised(int id, Type expected)
    {
        var bytes = Patch(Sheet(new DateTime(2025, 12, 9)), "xl/styles.xml", x => x.Replace("numFmtId=\"14\"", $"numFmtId=\"{id}\""));
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.IsType(expected, reader.ReadRows("Data").Last()[0]);
    }

    public class Item { public string? Name { get; set; } public int Qty { get; set; } }

    private static byte[] Grid(params object?[][] rows) => ExcelPackage.CreateBytes(wb =>
    {
        var s = wb.Worksheets.Add("Data");
        foreach (var row in rows) s.Row().WriteCells(row);
    });

#if NET8_0_OR_GREATER
    [Fact]
    public async Task HeadersThatMatchNothing_AreReported()
    {
        var bytes = Grid(new object?[] { "Nombre", "Cantidad" }, new object?[] { "a", 1 });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Contains("'Nombre', 'Cantidad'", Assert.Throws<FormatException>(() => reader.Read<Item>("Data").ToList()).Message);
        await Assert.ThrowsAsync<FormatException>(async () => { await foreach (var _ in reader.ReadAsync<Item>("Data")) { } });
    }
#endif

    [Fact]
    public void EmptySheets_AndHeadersWithoutRows_GiveNoItems()
    {
        using (var reader = ExcelReader.Open(new MemoryStream(Grid()))) Assert.Empty(reader.Read<Item>("Data"));
        using (var reader = ExcelReader.Open(new MemoryStream(Grid(new object?[] { "Name" })))) Assert.Empty(reader.Read<Item>("Data"));
    }

    [Fact]
    public void BlankRowsAboveTheHeader_AreSkipped()
    {
        var bytes = Grid(new object?[] { "", " " }, new object?[] { "Name", "Qty" }, new object?[] { "a", 1 });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(1, reader.Read<Item>("Data").Single().Qty);
    }

    [Fact]
    public void OfTwoEqualHeaders_TheFirstIsRead()
    {
        var bytes = Grid(new object?[] { "Name", "Qty", "Name" }, new object?[] { "first", 1, "second" }, new object?[] { null, 2, "second" });
        using var reader = ExcelReader.Open(new MemoryStream(bytes));
        Assert.Equal(new[] { "first", null }, reader.Read<Item>("Data").Select(i => i.Name));
    }

    [Fact]
    public void AMessage_HoldsOneShortLineOfTheFile()
    {
        var message = Assert.Throws<FormatException>(() => ReadOne<int>("x\r\nFORGED" + new string('y', 20_000))).Message;
        Assert.DoesNotContain("\n", message);
        Assert.True(message.Length < 500);
    }

    [Fact]
    public void AFloat_IsWrittenWithItsOwnDigits()
    {
        foreach (var f in new[] { 19.99f, 0.1f, 1e-30f, 16777217f, float.MaxValue, float.Epsilon, 0f, -7.25f })
        {
            using var reader = ExcelReader.Open(new MemoryStream(Sheet(f)));
            var read = Assert.IsType<double>(reader.ReadRows("Data").Last()[0]);
            Assert.Equal(double.Parse(f.ToString("R", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture), read);
            Assert.Equal(f, (float)read);
        }
    }
}
