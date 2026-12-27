using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading.Tasks;
using SheetStream.Reading;
using Xunit;

namespace SheetStream.Tests;

/// <summary>Workbooks that are damaged, crafted or saved by other programs: read right, or refused with a reason.</summary>
public class UnusualWorkbookTests
{
    private static byte[] Sample() => ExcelPackage.CreateBytes(wb =>
    {
        var s = wb.Worksheets.Add("Data");
        s.Row().WriteCells("Name", "When");
        s.Row().WriteCells("Widget", new DateTime(2025, 12, 9));
        wb.Worksheets.Add("Second").Row().WriteCell("x");
    }, new PackageOptions { StringStorage = StringStorage.Shared });

    private static byte[] Change(byte[] file, Action<ZipArchive> change)
    {
        var stream = new MemoryStream();
        stream.Write(file, 0, file.Length);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true)) change(zip);
        return stream.ToArray();
    }

    private static void Rewrite(ZipArchive zip, string part, Func<string, string> change, string? newName = null)
    {
        string xml;
        using (var r = new StreamReader(zip.GetEntry(part)!.Open())) xml = r.ReadToEnd();
        zip.GetEntry(part)!.Delete();
        using var w = new StreamWriter(zip.CreateEntry(newName ?? part).Open());
        w.Write(change(xml));
    }

    private static ExcelReader Open(byte[] file) => ExcelReader.Open(new MemoryStream(file));

    [Fact]
    public void SheetsThatShareAPartOrAName_AreRefused()
    {
        var onePart = Change(Sample(), z => Rewrite(z, "xl/_rels/workbook.xml.rels", x => x.Replace("sheet2.xml", "sheet1.xml")));
        Assert.Contains("same part", Assert.Throws<InvalidDataException>(() => Open(onePart)).Message);
        var oneName = Change(Sample(), z => Rewrite(z, "xl/workbook.xml", x => x.Replace("\"Second\"", "\"DATA\"")));
        Assert.Contains("more than one sheet", Assert.Throws<InvalidDataException>(() => Open(oneName)).Message);
    }

    [Fact]
    public void SheetNames_IsOneList()
    {
        using var reader = Open(Sample());
        Assert.Same(reader.SheetNames, reader.SheetNames);
        Assert.Equal(new[] { "Data", "Second" }, reader.SheetNames);
        Assert.Equal(2, reader.ReadRows("data").Count());
    }

    [Fact]
    public void AMissingSheet_IsReportedWithoutFloodingTheLog()
    {
        var name = "x&#10;FORGED" + new string('y', 50_000);
        var file = Change(Sample(), z => Rewrite(z, "xl/workbook.xml", x => x.Replace("\"Second\"", "\"" + name + "\"")));
        using var reader = Open(file);
        var message = Assert.Throws<ArgumentException>(() => reader.ReadRows("Products")).Message;
        Assert.True(message.Length < 300, message.Length.ToString());
        Assert.DoesNotContain("\nFORGED", message);
        using var package = ExcelPackage.Edit(new MemoryStream(file), new MemoryStream());
        Assert.True(Assert.Throws<ArgumentException>(() => package.Workbook.Worksheets.Edit("Products")).Message.Length < 300);
    }

#if NET8_0_OR_GREATER
    [Fact]
    public async Task AWideAndNearlyEmptyRow_ReadsAsBeforeWithoutAWideArray()
    {
        const int rows = 5_000;
        var file = ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            for (var i = 0; i < rows; i++) s.Row().WriteCell(i).Skip(16_382).WriteCell("end");
        });
        using var reader = Open(file);
        var before = GC.GetAllocatedBytesForCurrentThread();
        var n = 0;
        foreach (var row in reader.ReadRows("Data"))
        {
            Assert.Equal(16_384, row.Values.Count);
            Assert.Equal((double)n++, row[0]);
            Assert.Null(row[1]);
            Assert.Equal("end", row[16_383]);
            Assert.Null(row[16_384]);
        }
        Assert.Equal(rows, n);
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 50_000_000);
        var first = reader.ReadRows("Data").First().Values;
        Assert.Equal(16_384, first.ToArray().Length);
        Assert.Throws<ArgumentOutOfRangeException>(() => first[16_384]);
        await foreach (var row in reader.ReadRowsAsync("Data")) { Assert.Equal("end", row[16_383]); break; }
    }
#endif

#if NET8_0_OR_GREATER
    [Theory]
    [InlineData("0")]
    [InlineData("-7")]
    [InlineData("1048577")]
    [InlineData("2147483647")]
    public async Task ARowOutsideTheSheet_IsRefused(string number)
    {
        using var reader = Open(Change(Sample(), z => Rewrite(z, "xl/worksheets/sheet1.xml", x => x.Replace("<row r=\"2\"", $"<row r=\"{number}\""))));
        Assert.Throws<InvalidDataException>(() => reader.ReadRows("Data").Count());
        await Assert.ThrowsAsync<InvalidDataException>(async () => { await foreach (var _ in reader.ReadRowsAsync("Data")) { } });
    }
#endif

#if NET8_0_OR_GREATER
    [Fact]
    public async Task AnchorsOfFormControls_AreNotRows()
    {
        using var reader = Open(Change(Sample(), z => Rewrite(z, "xl/worksheets/sheet1.xml", x => x.Replace("</sheetData>",
            "</sheetData><controls><from><xdr:row xmlns:xdr=\"urn:x\">1</xdr:row></from></controls>"))));
        Assert.Equal(2, reader.ReadRows("Data").Count());
        var n = 0;
        await foreach (var _ in reader.ReadRowsAsync("Data")) n++;
        Assert.Equal(2, n);
    }
#endif

    [Fact]
    public void AStrictWorkbook_IsRead_AndRefusedForEditing()
    {
        static string Strict(string x) => x
            .Replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main")
            .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships");
        var file = Change(Sample(), z =>
        {
            foreach (var part in z.Entries.Select(e => e.FullName).ToList()) Rewrite(z, part, Strict);
        });
        using var reader = Open(file);
        Assert.Equal(new object?[] { "Widget", new DateTime(2025, 12, 9) }, reader.ReadRows("Data").Last().Values);
        Assert.Contains("Strict", Assert.Throws<InvalidDataException>(() => ExcelPackage.Edit(new MemoryStream(file), new MemoryStream())).Message);
    }

    [Theory]
    [InlineData("10:30:00.000", "1899-12-30T10:30:00")]
    [InlineData("2025-12-09", "2025-12-09T00:00:00")]
    [InlineData("2025-12-09T18:00:00+09:00", "2025-12-09T18:00:00")]
    [InlineData("2025-12-09T18:00:00Z", "2025-12-09T18:00:00")]
    public void AnIsoDateCell_KeepsItsClock(string stored, string expected)
    {
        using var reader = Open(Change(Sample(), z => Rewrite(z, "xl/worksheets/sheet2.xml", x => x.Replace("</row>", $"<c t=\"d\"><v>{stored}</v></c></row>"))));
        Assert.Equal(DateTime.Parse(expected, System.Globalization.CultureInfo.InvariantCulture), reader.ReadRows("Second").Single()[1]);
    }

    [Fact]
    public void AFileWithoutSheets_IsNotAWorkbook()
    {
        var file = Change(Sample(), z => Rewrite(z, "xl/workbook.xml", _ => "<w:document xmlns:w=\"urn:word\"/>"));
        Assert.Contains("no sheets", Assert.Throws<InvalidDataException>(() => Open(file)).Message);
        var lost = Change(Sample(), z => z.GetEntry("xl/_rels/workbook.xml.rels")!.Delete());
        Assert.Throws<InvalidDataException>(() => Open(lost));
    }

    [Fact]
    public void MissingTextsOrStyles_AreReported_AndPartNamesIgnoreCase()
    {
        using (var reader = Open(Change(Sample(), z => z.GetEntry("xl/sharedStrings.xml")!.Delete())))
            Assert.Contains("table of texts", Assert.Throws<InvalidDataException>(() => reader.ReadRows("Data").Count()).Message);
        Assert.Contains("styles part", Assert.Throws<InvalidDataException>(() => Open(Change(Sample(), z => z.GetEntry("xl/styles.xml")!.Delete()))).Message);

        var renamed = Change(Sample(), z =>
        {
            Rewrite(z, "xl/sharedStrings.xml", x => x, "xl/SharedStrings.xml");
            Rewrite(z, "xl/styles.xml", x => x, "xl/Styles.xml");
        });
        using (var reader = Open(renamed))
            Assert.Equal(new object?[] { "Widget", new DateTime(2025, 12, 9) }, reader.ReadRows("Data").Last().Values);
        var output = new MemoryStream();
        using (var package = ExcelPackage.Edit(new MemoryStream(renamed), output, leaveOpen: true))
        {
            package.Workbook.Worksheets.Edit("Data").Cells["A2"].Value = "Gadget";
            package.Save();
        }
        using (var reader = Open(output.ToArray())) Assert.Equal("Gadget", reader.ReadRows("Data").Last()[0]);
    }

    [Theory]
    [InlineData("Target=\"/xl/sharedStrings.xml\"", "Target=\"/xl/styles.xml\"")]
    [InlineData("Target=\"/xl/styles.xml\"", "Target=\"/xl/workbook.xml\"")]
    [InlineData("Target=\"sharedStrings.xml\"", "Target=\"styles.xml\"")]
    [InlineData("Target=\"styles.xml\"", "Target=\"workbook.xml\"")]
    public void OnePartWithTwoRoles_IsRefusedForEditing(string from, string to)
    {
        var applies = false;
        var file = Change(Sample(), z => Rewrite(z, "xl/_rels/workbook.xml.rels", x => { applies = x.Contains(from); return x.Replace(from, to); }));
        if (!applies) return; // Targets are written in one of the two forms.
        Assert.Contains("two purposes", Assert.Throws<InvalidDataException>(() => ExcelPackage.Edit(new MemoryStream(file), new MemoryStream())).Message);
    }
}
