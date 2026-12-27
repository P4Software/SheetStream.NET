using System.Threading.Tasks;
using Xunit;

namespace SheetStream.Analyzers.Tests;

/// <summary>SS0005: a row writer used after the next row was started.</summary>
public class StaleRowWriterTests
{
    [Fact]
    public Task Two_rows_held_at_once_are_reported() => AnalyzerTest.Verify(@"
        var sheet = workbook.Worksheets.Add(""Orders"");
        var header = sheet.Row(1);
        var data = sheet.Row(2);
        {|SS0005:header|}.WriteCell(""Id"").WriteCell(""Name"");
        data.WriteCell(1);
    ");

    [Fact]
    public Task A_chained_row_and_a_load_count_too() => AnalyzerTest.Verify(@"
        var sheet = workbook.Worksheets.Add(""Orders"");
        var row = sheet.Row().WriteCell(1);
        row.WriteCell(2);
        sheet.LoadFromCollection(orders);
        {|SS0005:row|}.WriteCell(3);
    ");

    [Fact]
    public Task The_usual_ways_to_write_rows_are_silent() => AnalyzerTest.Verify(@"
        var sheet = workbook.Worksheets.Add(""Orders"");
        var other = workbook.Worksheets.Add(""Other"");
        var header = sheet.Row();
        other.Row().WriteCell(1);
        header.WriteCell(""Id"");
        for (var i = 2; i < 5; i++)
        {
            var row = sheet.Row(i);
            row.WriteCell(1);
            sheet.Row(i).WriteCell(2);
            row.WriteCell(3);
        }
        var next = sheet.Row(7);
        sheet.Row(7).WriteCell(1);
        next.WriteCell(2);
        next = sheet.Row(8);
        next.WriteCell(3);
        var index = next.RowIndex;
    ");
}
