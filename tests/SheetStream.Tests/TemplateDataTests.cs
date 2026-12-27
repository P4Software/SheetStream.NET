using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using SheetStream.Internal;
using SheetStream.Reading;
using Xunit;

namespace SheetStream.Tests;

/// <summary>
/// Filling and editing a workbook made by Excel (ExcelTemplate.xlsx). Sheet "Lines": title fields in rows 1 and 2, table Lines1 on
/// A4:D5, a dropdown on C5 fed from another sheet, a validation on B5, a data bar on D5, a rule on B1, the name Amounts, a print
/// area and a chart over the data. Sheet "Plain": C5:C20 filled down from C5. "Graph" is a chart sheet.
/// </summary>
public class TemplateDataTests
{
    private static byte[] Fixture()
    {
        using var s = typeof(TemplateDataTests).Assembly.GetManifestResourceStream("ExcelTemplate.xlsx")!;
        using var m = new MemoryStream();
        s.CopyTo(m);
        return m.ToArray();
    }

    private static string Part(byte[] file, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var r = new StreamReader(zip.GetEntry(name)!.Open());
        return r.ReadToEnd();
    }

    private static byte[] Change(byte[] file, string part, Func<string, string> change)
    {
        var m = new MemoryStream();
        m.Write(file, 0, file.Length);
        using (var zip = new ZipArchive(m, ZipArchiveMode.Update, leaveOpen: true))
        {
            string xml;
            using (var r = new StreamReader(zip.GetEntry(part)!.Open())) xml = r.ReadToEnd();
            zip.GetEntry(part)!.Delete();
            var changed = change(xml);
            Assert.NotEqual(xml, changed);
            using var w = new StreamWriter(zip.CreateEntry(part).Open());
            w.Write(changed);
        }
        return m.ToArray();
    }

    private static byte[] Fill(string sheet, Action<Worksheet> rows, byte[]? template = null)
    {
        var output = new MemoryStream();
        using var package = ExcelPackage.OpenTemplate(new MemoryStream(template ?? Fixture()), output, leaveOpen: true);
        rows(package.Workbook.Worksheets.Open(sheet));
        package.Save();
        return output.ToArray();
    }

    private static byte[] Edit(Action<Workbook> change, byte[]? file = null)
    {
        var output = new MemoryStream();
        using var package = ExcelPackage.Edit(new MemoryStream(file ?? Fixture()), output, leaveOpen: true);
        change(package.Workbook);
        package.Save();
        return output.ToArray();
    }

    private static void Lines(Worksheet s, int from = 5, int to = 14)
    {
        for (var r = from; r <= to; r++) s.Row(r).WriteCells("item", 1, "Paid", 100);
    }

    // ------------------------------------------------------------------ filled-down formulas

    [Fact]
    public void AFormulaMovesAsExcelMovesIt()
    {
        using var r = new StreamReader(typeof(TemplateDataTests).Assembly.GetManifestResourceStream("ExcelFilledFormulas.txt")!);
        int same = 0, unknown = 0;
        while (r.ReadLine() is string line)
        {
            if (line.StartsWith("#")) continue;
            var p = line.Split('\t');
            var moved = FormulaShift.TryShift(p[0].Substring(1), int.Parse(p[1]), int.Parse(p[2]));
            if (moved == null) { unknown++; continue; }
            Assert.Equal(p[3], "=" + moved);
            same++;
        }
        Assert.Equal(184, same);
        Assert.Equal(8, unknown); // References that leave the sheet, and SUM(abc:B5) where abc may be a name or a column.
    }

    [Theory]
    [InlineData("\"open")]
    [InlineData("'Sheet")]
    [InlineData("Sales[Qty")]
    [InlineData("#REF!A1")]
    [InlineData("$ABCD$1")]
    [InlineData("A1:B")]
    public void AFormulaThatIsNotUnderstood_IsNotMoved(string formula) => Assert.Null(FormulaShift.TryShift(formula, 1, 0));

    [Fact]
    public void ReplacingTheRowAFormulaWasFilledDownFrom_KeepsTheFormulasBelow()
    {
        var file = Fill("Plain", s => { for (var r = 5; r < 8; r++) s.Row(r).WriteCell(r).WriteCell(9.5).WriteFormula($"A{r}*B{r}"); });
        var xml = Part(file, "xl/worksheets/sheet3.xml");
        Assert.DoesNotContain("shared", xml);
        for (var r = 8; r <= 20; r++) Assert.Contains($"<f>A{r}*B{r}</f>", xml);
        Assert.Contains("<f>SUM(C5:C20)</f>", xml);

        // Rows below the first cell leave the file as compact as it was.
        Assert.Contains("si=\"0\"", Part(Fill("Plain", s => s.Row(6).WriteCell(1)), "xl/worksheets/sheet3.xml"));
    }

    [Fact]
    public void AFormulaThatCannotBeMoved_StopsTheFill()
    {
        var template = Change(Fixture(), "xl/worksheets/sheet3.xml", x => x.Replace(">A5*B5<", ">SUM(abc:B5)<"));
        var error = Assert.Throws<NotSupportedException>(() => Fill("Plain", s => s.Row(5).WriteCell(1), template));
        Assert.Contains("C6", error.Message);
        Edit(wb =>
        {
            var cells = wb.Worksheets.Edit("Plain").Cells;
            Assert.Null(cells["C6"].Formula);
            Assert.True(cells["C6"].HasFormula);
            Assert.Contains("C6", Assert.Throws<NotSupportedException>(() => cells["C5"].Value = 1).Message);
            Assert.Equal("SUM(abc:B5)", cells["C5"].Formula); // Nothing changed.
        }, template);
    }

    [Fact]
    public void EditingAFilledDownFormula_WorksInEveryCell()
    {
        var file = Edit(wb =>
        {
            var cells = wb.Worksheets.Edit("Plain").Cells;
            Assert.Equal("A20*B20", cells["C20"].Formula);
            cells["C7"].Value = 7;
            cells["C8"].Clear();
            cells["C5"].Formula = "A5*3";
            Assert.Equal("A6*B6", cells["C6"].Formula);
        });
        var xml = Part(file, "xl/worksheets/sheet3.xml");
        Assert.Contains("<f>A5*3</f>", xml);
        Assert.Contains("<f>A6*B6</f><v>12</v>", xml); // With the result it had.
        Assert.DoesNotContain("A7*B7", xml);
        Assert.DoesNotContain("A8*B8", xml);
        Assert.Contains("<f>A20*B20</f>", xml);
        Assert.DoesNotContain("shared", xml);
    }

    // ------------------------------------------------------------------ what grows with the data

    public static IEnumerable<object[]> Flows() => new[]
    {
        new object[] { "data only", (Action<Worksheet>)(s => Lines(s)) },
        new object[] { "fields, then data", (Action<Worksheet>)(s => { s.Row(1).WriteCells("Invoice", "INV"); s.Row(2).WriteCells("Status", "Draft"); Lines(s); }) },
        new object[] { "header row, then data", (Action<Worksheet>)(s => { s.Row(4).WriteCells("Item", "Qty", "State", "Amount"); Lines(s); }) },
        new object[] { "everything from row 1", (Action<Worksheet>)(s => { for (var r = 1; r < 4; r++) s.Row(r).WriteCells("x", "y"); s.Row(4).WriteCells("Item", "Qty", "State", "Amount"); Lines(s); }) },
        new object[] { "data, a gap, a footer", (Action<Worksheet>)(s => { Lines(s); s.Row(20).WriteCells("Total", 1, 2, 3); }) },
        new object[] { "a load", (Action<Worksheet>)(s => s.LoadFromCollection(Enumerable.Range(0, 10).Select(i => new { a = "x", b = i, c = "Paid", d = 1 }), new LoadOptions { StartRow = 5, PrintHeaders = false })) },
    };

    [Theory]
    [MemberData(nameof(Flows))]
#pragma warning disable xUnit1026 // The name is for the test list.
    public void WhateverElseIsWritten_TheDataRangesGrowToTheLastDataRow(string flow, Action<Worksheet> rows)
#pragma warning restore xUnit1026
    {
        var file = Fill("Lines", rows);
        var sheet = Part(file, "xl/worksheets/sheet1.xml");
        Assert.Equal(2, Regex.Matches(Part(file, "xl/tables/table1.xml"), "ref=\"A4:D14\"").Count); // The table and its filter.
        Assert.Matches("<dataValidation [^>]*sqref=\"B5:B14\"", sheet);
        Assert.Matches("<dataValidation [^>]*sqref=\"B1\"", sheet);
        Assert.Contains("<conditionalFormatting sqref=\"B5:B14\">", sheet);
        Assert.Contains("<conditionalFormatting sqref=\"D5:D14\">", sheet);
        Assert.Contains("<conditionalFormatting sqref=\"B1\">", sheet);
        Assert.Equal(new[] { "C5:C14", "D5:D14" }, Regex.Matches(sheet, "<xm:sqref>(.*?)</xm:sqref>").Cast<Match>().Select(m => m.Groups[1].Value).OrderBy(x => x));
        var book = Part(file, "xl/workbook.xml");
        Assert.Contains(">Lines!$D$5:$D$14</definedName>", book);
        Assert.Contains(">Lines!$A$1:$D$14</definedName>", book);
        Assert.Contains("<c:f>Lines!$D$5:$D$14</c:f>", Part(file, "xl/charts/chart2.xml") + Part(file, "xl/charts/chart1.xml"));
        Assert.Contains("<c:f>Lines!$D$4</c:f>", Part(file, "xl/charts/chart2.xml") + Part(file, "xl/charts/chart1.xml"));
    }

    [Fact]
    public void WithoutATable_TheFirstDataRowCanBeNamed()
    {
        static void Rows(Worksheet s) { for (var r = 1; r <= 30; r++) s.Row(r).WriteCells(r, 1, 1); }
        Assert.Contains("sqref=\"B5\"", Part(Fill("Plain", Rows), "xl/worksheets/sheet3.xml")); // Written from row 1: cannot be known.
        var xml = Part(Fill("Plain", s => { s.FirstDataRow = 5; Rows(s); }), "xl/worksheets/sheet3.xml");
        Assert.Contains("sqref=\"B5:B30\"", xml);
        Assert.Contains("sqref=\"A1\"", xml);
        ExcelPackage.CreateBytes(wb => Assert.Throws<InvalidOperationException>(() => wb.Worksheets.Add("New").FirstDataRow = 2));
    }

    [Theory]
    [InlineData("Lines!$D$5:$D$5", "Lines!$D$5:$D$14")]
    [InlineData("'Lines'!$A$5:$B$5,'Lines'!$D$5:$D$5", "'Lines'!$A$5:$B$14,'Lines'!$D$5:$D$14")]
    [InlineData("Lines!$D$5", "Lines!$D$5")]                 // A name for one cell means that cell.
    [InlineData("Other!$D$5:$D$5", "Other!$D$5:$D$5")]
    [InlineData("Lines!D5:D5", "Lines!D5:D5")]
    [InlineData("OFFSET(Lines!$A$5,0,0,3)", "OFFSET(Lines!$A$5,0,0,3)")]
    [InlineData("'It''s, me'!$A$5:$A$5", "'It''s, me'!$A$5:$A$14")]
    [InlineData("'open", "'open")]
    [InlineData("0.07", "0.07")]
    [InlineData("", "")]
    public void NamesFollowOnlyWhenTheyAreRangesOfTheData(string reference, string expected)
    {
        var stretch = new RangeStretch(new List<(int, int)> { (5, 14) }, null, null, null);
        Assert.Equal(expected, RangeStretch.References(reference, s => s == "Lines" || s == "It's, me" ? stretch : null, (s, r) => s.Rule(r), singleCells: false));
    }

    // ------------------------------------------------------------------ opening and editing sheets

    [Fact]
    public void SheetNames_ListsTheSheetsThatHaveCells()
    {
        Edit(wb =>
        {
            Assert.Equal(new[] { "Lines", "Lists", "Plain" }, wb.SheetNames);
            Assert.Contains("chart sheet", Assert.Throws<NotSupportedException>(() => wb.Worksheets.Edit("Graph")).Message);
            Assert.Contains("No sheet has been opened", Assert.Throws<ArgumentOutOfRangeException>(() => wb.Worksheets[0]).Message);
            Assert.Contains("has not been opened", Assert.Throws<ArgumentException>(() => wb.Worksheets["Lines"]).Message);
            Assert.Throws<ArgumentOutOfRangeException>(() => wb.Worksheets.Open(3));
            Assert.Equal("Plain", wb.Worksheets.Edit(2).Name);
            Assert.Equal("Lists", wb.Worksheets.Open(1).Name);
            Assert.Same(wb.Worksheets[0], wb.Worksheets["plain"]);
        });
        ExcelPackage.CreateBytes(wb => { wb.Worksheets.Add("One"); wb.Worksheets.Add("Two"); Assert.Equal(new[] { "One", "Two" }, wb.SheetNames); });
    }

    [Fact]
    public void SeveralSheets_CanBeEditedTogether()
    {
        var file = Edit(wb =>
        {
            var lines = wb.Worksheets.Edit("Lines");
            var plain = wb.Worksheets.Edit("Plain");
            lines.Cells["A6"].Value = plain.Cells["A20"].Value;
            plain.Cells["A1"].Value = lines.Cells["A1"].Value;
            wb.Worksheets.Edit("Lists").Cells["A4"].Value = "New";
            lines.Cells["B6"].Value = 2;
        });
        using var reader = ExcelReader.Open(new MemoryStream(file));
        Assert.Equal(20.0, reader.ReadRows("Lines").Single(r => r.Index == 6)[0]);
        Assert.Equal("Invoice", reader.ReadRows("Plain").First()[0]);
        Assert.Equal("New", reader.ReadRows("Lists").Last()[0]);
        Assert.Contains("ref=\"A4:D6\"", Part(file, "xl/tables/table1.xml"));
    }

    [Fact]
    public void SheetsFilledThroughCells_StayOpenWhileOthersAreAdded()
    {
        var file = ExcelPackage.CreateBytes(wb =>
        {
            var summary = wb.Worksheets.Add("Summary");
            var data = wb.Worksheets.Add("Data");
            var streamed = wb.Worksheets.Add("Streamed");
            summary.Cells["A1"].Value = "Total";
            streamed.Row().WriteCell("first");
            data.Cells["A1"].Value = 5;
            streamed.Row().WriteCell("second");
            summary.Cells["B1"].Value = data.Cells["A1"].Value;
            var last = wb.Worksheets.Add("Last");
            Assert.Throws<InvalidOperationException>(() => streamed.Row());
            last.Row().WriteCell("x");
            data.Cells["A2"].Value = 6;
        });
        using var reader = ExcelReader.Open(new MemoryStream(file));
        Assert.Equal(new[] { "Summary", "Data", "Streamed", "Last" }, reader.SheetNames);
        Assert.Equal(new object?[] { "Total", 5.0 }, reader.ReadRows("Summary").Single().Values);
        Assert.Equal(new object?[] { 5.0, 6.0 }, reader.ReadRows("Data").Select(r => r[0]));
        Assert.Equal(new object?[] { "first", "second" }, reader.ReadRows("Streamed").Select(r => r[0]));
    }

    [Fact]
    public void CellsOnASheetOpenedForStreaming_PointsToEdit()
    {
        Edit(wb => Assert.Contains("Worksheets.Edit(\"Plain\")", Assert.Throws<InvalidOperationException>(() => wb.Worksheets.Open("Plain").Cells).Message));
    }

    [Fact]
    public void PartOfAnArrayResult_CannotBeChanged_AndGoesWithItsFormula()
    {
        var source = Change(ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("S");
            for (var r = 1; r <= 3; r++) s.Row().WriteCell(r).WriteCell(r * 10);
        }), "xl/worksheets/sheet1.xml", x => x.Replace("<v>10</v>", "<f t=\"array\" ref=\"B1:B3\">A1:A3*10</f><v>10</v>"));
        Edit(wb =>
        {
            var cells = wb.Worksheets.Edit("S").Cells;
            Assert.Contains("B1:B3", Assert.Throws<InvalidOperationException>(() => cells["B2"].Value = 1).Message);
            Assert.Throws<InvalidOperationException>(() => cells["B3"].Clear());
            Assert.Equal(20.0, cells["B2"].Value);
            cells["B4"].Value = 1;
            cells["B1"].Value = 1;
            Assert.Null(cells["B2"].Value);
            Assert.Null(cells["B3"].Value);
            cells["B2"].Value = 2;
        }, source);
    }

    [Fact]
    public void AnEmptyRowBelowATable_DoesNotKeepItFromGrowing()
    {
        var source = Change(Fixture(), "xl/worksheets/sheet1.xml", x => x.Replace("</sheetData>", "<row r=\"6\" ht=\"30\" customHeight=\"1\"/></sheetData>"));
        var file = Edit(wb =>
        {
            var cells = wb.Worksheets.Edit("Lines").Cells;
            Assert.Equal(5, cells.Dimension.LastRow);
            cells["A6"].Value = "more";
        }, source);
        Assert.Contains("ref=\"A4:D6\"", Part(file, "xl/tables/table1.xml"));
    }

    [Fact]
    public void AWorkbookWithoutStyles_CanBeEdited()
    {
        var source = Change(Change(Change(ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("S").Row().WriteCell("x")),
            "xl/_rels/workbook.xml.rels", x => Regex.Replace(x, "<Relationship [^>]*styles[^>]*>", "")),
            "[Content_Types].xml", x => Regex.Replace(x, "<Override [^>]*styles[^>]*>", "")),
            "xl/styles.xml", x => "<unused/>");
        var file = Edit(wb =>
        {
            var cell = wb.Worksheets.Edit("S").Cells["B1"];
            cell.Value = 1.5;
            cell.Style = wb.Styles.Create(o => o.NumberFormat = "0.00");
        }, source);
        using var doc = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(new MemoryStream(file), false);
        Assert.NotNull(doc.WorkbookPart!.WorkbookStylesPart);
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(doc.WorkbookPart.WorkbookStylesPart!));
    }

    [Theory]
    [InlineData("<extLst><ext uri=\"{X}\" xmlns:x14=\"urn:a\"><x14:thing x14:flag=\"1\"/></ext></extLst>")]
    [InlineData("<extLst><ext uri=\"{X}\" xmlns:x14=\"urn:a\" x14:a=\"1\" x14:b=\"2\"/></extLst>")]
    [InlineData("<extLst><ext uri=\"{X}\" xmlns:p=\"urn:a\" xmlns:q=\"urn:b\"><p:t q:a=\"1\" p:b=\"2\" q:c=\"3\"/></ext></extLst>")]
    public void PrefixedMarkupInAnUntouchedCell_StaysWellFormed(string extension)
    {
        var source = Change(ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("S").Row().WriteCell(1).WriteCell(2)),
            "xl/worksheets/sheet1.xml", x => x.Replace("<v>1</v>", "<v>1</v>" + extension));
        var xml = Part(Edit(wb => wb.Worksheets.Edit("S").Cells["B1"].Value = 99, source), "xl/worksheets/sheet1.xml");
        Assert.Contains("=\"1\"", System.Xml.Linq.XDocument.Parse(xml).ToString());
    }

    [Fact]
    public void AFileChangedByAnotherEditor_IsNotOverwritten()
    {
        var path = Path.Combine(Path.GetTempPath(), "sheetstream-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            File.WriteAllBytes(path, Fixture());
            static void Set(ExcelPackage p, string cell, object value) => p.Workbook.Worksheets.Edit("Lists").Cells[cell].Value = value;
            using (var first = ExcelPackage.Edit(path))
            {
                Set(first, "B1", "first");
                using (var second = ExcelPackage.Edit(path)) { Set(second, "B2", "second, and longer"); second.Save(); }
                Assert.Contains("changed by someone else", Assert.Throws<IOException>(() => first.Save()).Message);
            }
            using (var reader = ExcelReader.Open(path)) Assert.Equal("second, and longer", reader.ReadRows("Lists").ElementAt(1)[1]);
            using (var force = ExcelPackage.Edit(path, new PackageOptions { OverwriteChangedFile = true }))
            {
                Set(force, "B1", "forced");
                File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(5));
                force.Save();
            }
            using (var output = new MemoryStream())
            using (var toStream = ExcelPackage.Edit(path, output, leaveOpen: true))
            {
                Assert.Equal("forced", toStream.Workbook.Worksheets.Edit("Lists").Cells["B1"].Value);
                toStream.Save();
                Assert.True(output.Length > 0);
            }
            Assert.Single(Directory.GetFiles(Path.GetDirectoryName(path)!, Path.GetFileName(path) + "*"));
        }
        finally { File.Delete(path); }
    }
}
