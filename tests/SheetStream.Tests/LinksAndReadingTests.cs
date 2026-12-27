using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using SheetStream.Reading;
using Xunit;

namespace SheetStream.Tests;

/// <summary>Links, pictures and rules that come from data, and what an import meets: other file kinds, empty rows, threads, a disposed reader.</summary>
public class LinksAndReadingTests
{
    private static byte[] Build(Action<Worksheet> fill) => ExcelPackage.CreateBytes(wb => fill(wb.Worksheets.Add("S")));

    private static ExcelReader Open(byte[] file, ReaderOptions? options = null) => ExcelReader.Open(new MemoryStream(file), false, options);

    private static string Part(byte[] file, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var r = new StreamReader(zip.GetEntry(name)!.Open());
        return r.ReadToEnd();
    }

    private static byte[] WithSheet(string rows)
    {
        var m = new MemoryStream();
        var file = Build(s => s.Row().WriteCell(1));
        m.Write(file, 0, file.Length);
        using (var zip = new ZipArchive(m, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            using var w = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
            w.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + rows + "</sheetData></worksheet>");
        }
        return m.ToArray();
    }

    // ------------------------------------------------------------------ links

    [Theory] // What Excel 16 stores when these are given to it, except that it writes %7b in lower case and paths without "file:".
    [InlineData("https://example.com/a b.pdf", "https://example.com/a%20b.pdf")]
    [InlineData("https://example.com/a%20b.pdf", "https://example.com/a%20b.pdf")]
    [InlineData("https://example.com/?q={id}&x=\"q\"", "https://example.com/?q=%7Bid%7D&x=%22q%22")]
    [InlineData("https://example.com/100%", "https://example.com/100%25")]
    [InlineData("https://example.com/a^b`<c>[1]", "https://example.com/a%5Eb%60%3Cc%3E%5B1%5D")]
    [InlineData("https://example.com/日本?q=ñ {a}", "https://example.com/日本?q=ñ%20%7Ba%7D")]
    [InlineData("https://[::1]/a b[1]", "https://[::1]/a%20b%5B1%5D")]
    [InlineData("mailto:a@b.com?subject=Hello World", "mailto:a@b.com?subject=Hello%20World")]
    [InlineData("tel:+1 555 0100", "tel:+1%20555%200100")]
    [InlineData("www.example.com/a b", "www.example.com/a%20b")]
    [InlineData("C:\\Reports\\q4 final #2 100%.pdf", "file:///C:/Reports/q4%20final%20%232%20100%25.pdf")]
    [InlineData("\\\\server\\share\\año\\q4.pdf", "file://server/share/año/q4.pdf")]
    [InlineData("..\\other book.xlsx", "../other%20book.xlsx")]
    [InlineData("año.pdf", "año.pdf")]
    [InlineData("report.pdf#page=2", "report.pdf#page=2")]
    [InlineData(" https://example.com/x ", "https://example.com/x")]
    public void LinksFromData_AreStoredAsExcelStoresThem(string link, string stored)
    {
        var file = Build(s => s.Row().WriteHyperlink("x", link));
        using var reader = Open(file);
        Assert.Equal(stored, Assert.Single(reader.ReadHyperlinks(0)).Url);
    }

    [Theory]
    [InlineData("http://")]
    [InlineData("http://[bad")]
    public void ALinkThatCannotBeStored_LeavesTheRowUsable(string link)
    {
        var file = Build(s =>
        {
            var row = s.Row().WriteCell("before");
            Assert.Contains(link, Assert.Throws<ArgumentException>(() => row.WriteHyperlink("x", link)).Message);
            row.WriteCell("text only");
        });
        using var reader = Open(file);
        Assert.Equal(new object?[] { "before", "text only" }, reader.ReadRows(0).Single().Values);
        Assert.Empty(reader.ReadHyperlinks(0));
    }

    [Fact]
    public void LinkLimits_AreThoseOfExcel()
    {
        var file = Build(s =>
        {
            var row = s.Row().WriteHyperlink("x", "https://example.com/" + new string('a', 8172), tooltip: new string('t', 300));
            Assert.Throws<ArgumentException>(() => row.WriteHyperlink("x", "https://example.com/" + new string('a', 8173)));
            row.WriteInternalLink("x", new string('a', 2084));
            Assert.Throws<ArgumentException>(() => row.WriteInternalLink("x", new string('a', 2085)));
        });
        using var reader = Open(file);
        Assert.Equal(255, reader.ReadHyperlinks(0)[0].Tooltip!.Length);
    }

    [Fact]
    public void ASecondLinkOnACell_ReplacesTheFirst()
    {
        var file = Build(s => { s.AddHyperlink(1, 1, "https://first.example/"); s.Row().WriteHyperlink("x", "https://second.example/"); });
        using var reader = Open(file);
        Assert.Equal("https://second.example/", Assert.Single(reader.ReadHyperlinks(0)).Url);
        Assert.DoesNotContain("first", Part(file, "xl/worksheets/_rels/sheet1.xml.rels"));
    }

    // ------------------------------------------------------------------ writing

    [Theory]
    [InlineData("ID_x0041\u0001")]
    [InlineData("_x000A\u0001b")]
    [InlineData("a_x0041\uFFFE")]
    [InlineData("_x0041_x0042\u0002")]
    public void TextThatMeetsAnEscape_ComesBackUnchanged(string text)
    {
        foreach (var storage in new[] { StringStorage.Shared, StringStorage.Inline })
        {
            var bytes = new MemoryStream();
            using (var package = new ExcelPackage(bytes, leaveOpen: true, new PackageOptions { StringStorage = storage }))
            {
                package.Workbook.Worksheets.Add("S").Row().WriteCell(text);
                package.Save();
            }
            using var reader = Open(bytes.ToArray());
            Assert.Equal(text, reader.ReadRows(0).Single()[0]);
        }
    }

    [Fact]
    public void ARefusedRow_CanBeStartedAgain()
    {
        var file = Build(s =>
        {
            s.Row(1).WriteCell(1);
            Assert.Throws<ArgumentOutOfRangeException>(() => s.Row(2, new RowOptions { Height = 500 }));
            Assert.Throws<ArgumentOutOfRangeException>(() => s.Row(2, new RowOptions { OutlineLevel = 9 }));
            Assert.Equal(1, s.CurrentRow);
            s.Row(2, new RowOptions { Height = 40 }).WriteCell(2);
        });
        using var reader = Open(file);
        Assert.Equal(new object?[] { 1.0, 2.0 }, reader.ReadRows(0).Select(r => r[0]));
    }

    [Fact]
    public void AMeasurerThatThrows_DoesNotCostTheNextCellItsColumn()
    {
        var file = Build(s =>
        {
            s.AutoFitColumns((text, bold) => text == "boom" ? throw new InvalidOperationException("measure") : text.Length);
            var row = s.Row().WriteCell("a");
            Assert.Throws<InvalidOperationException>(() => row.WriteCell("boom"));
            row.WriteCell("c");
        });
        using var reader = Open(file);
        Assert.Equal(new object?[] { "a", "boom", "c" }, reader.ReadRows(0).Single().Values);
    }

    [Fact]
    public void AnImageUsedManyTimes_IsStoredOnce()
    {
        var other = (byte[])FeatureTests.TinyPng.Clone();
        other[other.Length - 1] ^= 1;
        var file = ExcelPackage.CreateBytes(wb =>
        {
            foreach (var name in new[] { "A", "B" })
            {
                var s = wb.Worksheets.Add(name);
                for (var r = 1; r <= 20; r++) s.AddPicture((byte[])FeatureTests.TinyPng.Clone(), r, 1);
                s.AddPicture(other, 30, 1);
            }
        });
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(new MemoryStream(file), false);
        Assert.Equal(new[] { 21, 21 }, doc.WorkbookPart!.WorksheetParts.Select(p => p.DrawingsPart!.WorksheetDrawing!.ChildElements.Count));
        using var zip = new ZipArchive(new MemoryStream(file));
        Assert.Equal(2, zip.Entries.Count(e => e.FullName.StartsWith("xl/media/")));
    }

    [Fact]
    public void AJpegWithFillBytes_IsRecognised()
    {
        var jpeg = new byte[] { 0xFF, 0xD8, 0xFF, 0xFF, 0xFF, 0xC0, 0, 17, 8, 0, 20, 0, 30, 3, 1, 0, 0, 0, 0, 0, 0 };
        Build(s =>
        {
            var picture = s.AddPicture(jpeg, 1, 1);
            Assert.Equal((30, 20), (picture.WidthPixels, picture.HeightPixels));
        });
    }

    [Fact]
    public void RulesAndNames_ThatComeFromData()
    {
        var file = Build(s =>
        {
            s.Row().WriteCell(1).WriteCell(2);
            s.AddDataValidation("A1:A5").WithPrompt("Hint", "Type a name");
            Assert.Throws<ArgumentException>(() => s.AddDataValidation("B1").Decimal(ValidationOperator.Between, 0, double.NaN));
            Assert.Throws<ArgumentException>(() => s.AddDataValidation("B1").Date(ValidationOperator.GreaterThan, new DateTime(1800, 1, 1)));
            var chart = s.AddChart(ChartType.Column, "XEZ1048560:XFD1048576");
            chart.AddSeries("A1:B1", name: "=== Total ===");
            chart.AddSeries("A1:B1", name: "=A1");
        });
        var sheet = Part(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<dataValidations count=\"1\">", sheet);
        Assert.Contains("prompt=\"Type a name\" sqref=\"A1:A5\"", sheet);
        var chartXml = Part(file, "xl/charts/chart1.xml");
        Assert.Contains("<c:v>=== Total ===</c:v>", chartXml);
        Assert.Contains("<c:f>'S'!$A$1</c:f>", chartXml.Replace("<c:f>S!", "<c:f>'S'!"));
        var drawing = Part(file, "xl/drawings/drawing1.xml");
        Assert.Contains("<xdr:col>16383</xdr:col>", drawing);
        Assert.Contains("<xdr:row>1048575</xdr:row>", drawing);
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(new MemoryStream(file), false);
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(doc));
    }

    // ------------------------------------------------------------------ other kinds of file

    private static byte[] Ole(string entry)
    {
        var file = new byte[1536];
        new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 }.CopyTo(file, 0);
        file[30] = 9;  // Sectors of 512 bytes.
        file[48] = 1;  // The directory is in the second.
        Encoding.Unicode.GetBytes(entry).CopyTo(file, 1024 + 128);
        return file;
    }

    public static IEnumerable<object[]> OtherFiles() => new[]
    {
        new object[] { Array.Empty<byte>(), "empty" },
        new object[] { Encoding.UTF8.GetBytes("a;b;c\n1;2;3\n"), ".csv" },
        new object[] { Encoding.UTF8.GetBytes("a"), ".csv" },
        new object[] { Ole("EncryptedPackage"), "password" },
        new object[] { Ole("Workbook"), "(.xls), which is not supported" },
        new object[] { Ole("Something"), "(.xls), or a workbook protected" },
        new object[] { Ole("Workbook").Take(700).ToArray(), "(.xls), or a workbook protected" },
        new object[] { Build(s => s.Row().WriteCell(1)).Take(400).ToArray(), "incomplete" },
    };

#if NET8_0_OR_GREATER
    [Theory]
    [MemberData(nameof(OtherFiles))]
    public async Task AFileOfAnotherKind_IsNamed(byte[] file, string expected)
    {
        Assert.Contains(expected, Assert.Throws<InvalidDataException>(() => Open(file)).Message);
        Assert.Contains(expected, Assert.Throws<InvalidDataException>(() => ExcelPackage.Edit(new MemoryStream(file), new MemoryStream())).Message);
        var task = ExcelReader.OpenAsync(new MemoryStream(file)); // Never thrown at the call.
        Assert.Contains(expected, (await Assert.ThrowsAsync<InvalidDataException>(() => task)).Message);
    }
#endif

    // ------------------------------------------------------------------ reading

#if NET8_0_OR_GREATER
    [Fact]
    public async Task TheCellLimit_CountsCharactersAsExcelDoes()
    {
        var options = new ReaderOptions { MaxCellTextLength = 32_767 };
        string Cell(int letters, int returns) => "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>" + new string('a', letters) + string.Concat(Enumerable.Repeat("_x000D_", returns)) + "</t></is></c></row>";
        var fits = WithSheet(Cell(30_767, 2_000));
        using (var reader = Open(fits, options)) Assert.Equal(32_767, ((string)reader.ReadRows(0).Single()[0]!).Length);
        await using (var rows = Open(fits, options).ReadRowsAsync(0).GetAsyncEnumerator())
        {
            Assert.True(await rows.MoveNextAsync());
            Assert.Equal(32_767, ((string)rows.Current[0]!).Length);
        }
        foreach (var tooLong in new[] { Cell(30_768, 2_000), Cell(32_768, 0), Cell(300_000, 0), Cell(30_768, 2_000).Replace("inlineStr", "str").Replace("<is><t>", "<v>").Replace("</t></is>", "</v>") })
        {
            using var reader = Open(WithSheet(tooLong), options);
            Assert.Contains("32,767", Assert.Throws<InvalidDataException>(() => reader.ReadRows(0).ToList()).Message.Replace('.', ','));
        }
    }
#endif

#if NET8_0_OR_GREATER
    [Fact]
    public async Task RowsWithoutValues_AreNotRecordsOfATable()
    {
        const string rows = "<row r=\"1\" ht=\"20\"/><row r=\"2\"><c r=\"A2\" t=\"str\"><v>Name</v></c><c r=\"B2\" t=\"str\"><v>Qty</v></c></row>"
            + "<row r=\"3\"><c r=\"A3\" t=\"str\"><v>a</v></c><c r=\"B3\"><v>1</v></c></row><row r=\"5\" ht=\"20\"/><row r=\"6\"><c r=\"A6\" s=\"0\"/></row><row r=\"9\"><c r=\"B9\"><v>2</v></c></row>";
        using var reader = Open(WithSheet(rows));
        foreach (var table in new[] { reader.ReadDataTable("S"), reader.ReadDataTable(0), await reader.ReadDataTableAsync("S"), await reader.ReadDataTableAsync(0) })
        {
            Assert.Equal("S", table.TableName);
            Assert.Equal(new[] { "Name", "Qty" }, table.Columns.Cast<DataColumn>().Select(c => c.ColumnName));
            Assert.Equal(2, table.Rows.Count);
            Assert.Equal(DBNull.Value, table.Rows[1][0]);
        }
        Assert.Equal(3, reader.ReadDataTable(0, firstRowIsHeader: false).Rows.Count);
    }
#endif

    public class Item { public string? Name { get; set; } public int Qty { get; set; } }

#if NET8_0_OR_GREATER
    [Fact]
    public async Task SheetsCanBeReadByPosition_AndAWrongOneFailsAtTheCall()
    {
        var file = Build(s => { s.Row().WriteCells("Name", "Qty"); s.Row().WriteCells("a", 1); });
        using var reader = Open(file);
        Assert.Equal(1, reader.Read<Item>(0).Single().Qty);
        await foreach (var item in reader.ReadAsync<Item>(0)) Assert.Equal("a", item.Name);
        Assert.Throws<ArgumentException>(() => reader.Read<Item>("Nope"));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.Read<Item>(1));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.ReadAsync<Item>(1));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.ReadDataTable(-1));
    }
#endif

    private static byte[] FourSheets(int rows) => ExcelPackage.CreateBytes(wb =>
    {
        for (var s = 0; s < 4; s++)
        {
            var sheet = wb.Worksheets.Add("S" + s);
            for (var r = 1; r <= rows; r++) sheet.Row().WriteCell(s * 1_000_000 + r).WriteCell("text " + s);
        }
    });

    [Fact]
    public void ThreadsThatShareAReader_GetAClearErrorAndNeverWrongRows()
    {
        var file = FourSheets(5_000);
        var refused = 0;
        for (var round = 0; round < 10; round++)
        {
            using var reader = Open(file);
            using var start = new Barrier(4);
            var threads = Enumerable.Range(0, 4).Select(s => Task.Factory.StartNew(() =>
            {
                start.SignalAndWait();
                try
                {
                    var expected = s * 1_000_000;
                    foreach (var row in reader.ReadRows(s)) Assert.Equal((double)++expected, row[0]);
                    Assert.Equal(s * 1_000_000 + 5_000, expected);
                }
                catch (InvalidOperationException ex)
                {
                    Assert.Contains("one reader per thread", ex.Message);
                    Interlocked.Increment(ref refused);
                }
            }, TaskCreationOptions.LongRunning)).ToArray();
            Task.WaitAll(threads);
        }
        Assert.True(refused > 0 || Environment.ProcessorCount == 1);
    }

#if NET8_0_OR_GREATER
    [Fact]
    public async Task SheetsReadInTurn_OnOneReader_StillWork()
    {
        using var reader = Open(FourSheets(3_000));
        Assert.All(reader.ReadRows(0).Zip(reader.ReadRows(1)), p => Assert.Equal((double)p.First[0]! + 1_000_000, p.Second[0]));
        var n = 0;
        await foreach (var row in reader.ReadRowsAsync(2))
        {
            if (n++ % 500 == 0) Assert.Equal(3_000_001.0, reader.ReadRows(3).First()[0]);
            Assert.Equal(2_000_000.0 + n, row[0]);
        }
        Assert.Equal(3_000, n);
    }
#endif

#if NET8_0_OR_GREATER
    [Fact]
    public async Task ADisposedReader_SaysWhatWentWrong()
    {
        var file = FourSheets(3_000);
        IEnumerable<ExcelRow> Late() { using var r = Open(file); return r.ReadRows(0); }
        Assert.Contains("ToList()", Assert.Throws<ObjectDisposedException>(() => Late().Count()).Message);

        var reader = Open(file);
        using (var rows = reader.ReadRows(0).GetEnumerator())
        {
            Assert.True(rows.MoveNext());
            reader.Dispose();
            Assert.Throws<ObjectDisposedException>(() => rows.MoveNext());
        }
        await Assert.ThrowsAsync<ObjectDisposedException>(async () => { await foreach (var _ in reader.ReadRowsAsync(0)) { } });
        Assert.Throws<ObjectDisposedException>(() => reader.ReadHyperlinks(0));
        Assert.Throws<ObjectDisposedException>(() => reader.ReadDataTable(0));
    }
#endif
}
