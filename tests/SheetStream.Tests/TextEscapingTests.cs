using System.Text;
using SheetStream.Reading;
using Xunit;

namespace SheetStream.Tests;

/// <summary>
/// Text is turned into XML in several places, each written for its own speed. One table of awkward texts goes through all of
/// them and has to come back unchanged through a real XML parser. A new way of writing text belongs in <see cref="Ways"/>.
/// </summary>
public class TextEscapingTests
{
    private static readonly string[] Awkward =
    {
        "&", "<", ">", "\"", "'", "\r", "\n", "\t", "\r\n", "\0", "\u0001", "\u001F", "\u007F", "\u0085", "\u2028", "\uFFFE", "\uFFFF",
        "]]>", "&amp;", "&#xD;", "<!--", "_x000D_", "_x0041_", "_x000d_", "_", "_x", " ", "é", "日", "😀", "\uD83D", "\uDE00", "_x0041_\u0001",
    };

    private static readonly PackageOptions Shared = new() { StringStorage = StringStorage.Shared };
    private static readonly PackageOptions Inline = new() { StringStorage = StringStorage.Inline };

    private static byte[] Rows(IEnumerable<string> texts, PackageOptions options) => ExcelPackage.CreateBytes(wb =>
    {
        var sheet = wb.Worksheets.Add("S");
        foreach (var text in texts) sheet.Row().WriteCell(text);
    }, options);

    private static byte[] Edit(byte[] file, Action<Worksheet> change)
    {
        var output = new MemoryStream();
        using var package = ExcelPackage.Edit(new MemoryStream(file), output);
        change(package.Workbook.Worksheets.Edit("S"));
        package.Save();
        return output.ToArray();
    }

    private static readonly Dictionary<string, Func<string[], byte[]>> Ways = new()
    {
        ["shared"] = texts => Rows(texts, Shared),
        ["inline"] = texts => Rows(texts, Inline),
        ["cells in any order"] = texts => ExcelPackage.CreateBytes(wb =>
        {
            var sheet = wb.Worksheets.Add("S");
            for (var i = texts.Length; i > 0; i--) sheet.Cells[i, 1].Value = texts[i - 1];
        }),
        ["rich text"] = texts => ExcelPackage.CreateBytes(wb =>
        {
            var sheet = wb.Worksheets.Add("S");
            foreach (var text in texts) sheet.Row().WriteRichText(new RichText(text));
        }),
        ["set in an edit"] = texts => Edit(Rows(new[] { "x" }, Shared), sheet =>
        {
            for (var i = 0; i < texts.Length; i++) sheet.Cells[i + 1, 1].Value = texts[i];
        }),
        ["kept by an edit"] = texts => Edit(Rows(texts, Inline), sheet => sheet.Cells[1, 5].Value = 1),
        ["kept by a template"] = texts =>
        {
            var output = new MemoryStream();
            using var package = ExcelPackage.OpenTemplate(new MemoryStream(Rows(texts, Inline)), output);
            package.Workbook.Worksheets.Open("S").Row(texts.Length + 1).WriteCell(1);
            package.Save();
            return output.ToArray();
        },
    };

    public static IEnumerable<object[]> WayNames() => Ways.Keys.Select(name => new object[] { name });

    /// <summary>What XML cannot hold at all becomes the replacement character, whatever the way.</summary>
    private static string Expected(string text)
    {
        var result = new StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) result.Append(text[i]).Append(text[++i]);
            else result.Append(char.IsSurrogate(text[i]) ? '\uFFFD' : text[i]);
        }
        return result.ToString();
    }

    [Theory]
    [MemberData(nameof(WayNames))]
    public void EveryWayOfWritingText_KeepsIt(string way)
    {
        // At every distance from the start, because the fast paths look at blocks of 8 and 16 characters.
        var texts = (from special in Awkward
                     from before in new[] { 0, 1, 7, 8, 15, 16, 17, 33 }
                     from after in new[] { 0, 1, 16 }
                     select new string('a', before) + special + new string('b', after)).ToArray();

        using var reader = ExcelReader.Open(new MemoryStream(Ways[way](texts)));
        var read = reader.ReadRows("S").Take(texts.Length).Select(row => row[0] as string).ToArray();

        Assert.Equal(texts.Length, read.Length);
        for (var i = 0; i < texts.Length; i++)
            if (Expected(texts[i]) != read[i])
                Assert.Fail($"{way}: {Show(texts[i])} came back as {Show(read[i])}");
    }

    private static string Show(string? text) => text == null ? "nothing" : string.Concat(text.Select(c => c is >= ' ' and < '\u007F' ? c.ToString() : $"\\u{(int)c:X4}"));
}
