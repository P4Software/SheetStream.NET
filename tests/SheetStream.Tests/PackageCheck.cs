using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace SheetStream.Tests;

/// <summary>
/// What a workbook has to satisfy besides the schema. The Open XML validator looks at one part at a time and says nothing about
/// a table without a part, two comments on one cell or a style that does not exist, and Excel repairs or refuses each of those.
/// </summary>
internal static class PackageCheck
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>Opens the workbook after checking it against the schema and against this list.</summary>
    public static SpreadsheetDocument Open(byte[] bytes)
    {
        var problems = Problems(bytes);
        var document = SpreadsheetDocument.Open(new MemoryStream(bytes), false);
        problems.AddRange(new OpenXmlValidator(FileFormatVersions.Office2016).Validate(document).Select(e => $"{e.Part?.Uri} {e.Path?.XPath}: {e.Description}"));
        Assert.True(problems.Count == 0, string.Join("\n", problems));
        return document;
    }

    public static List<string> Problems(byte[] bytes)
    {
        var problems = new List<string>();
        using var zip = new ZipArchive(new MemoryStream(bytes));
        var parts = zip.Entries.Where(e => e.FullName.EndsWith(".xml") || e.FullName.EndsWith(".rels") || e.FullName.EndsWith(".vml")).ToDictionary(e => e.FullName, e =>
        {
            using var s = e.Open();
            try { return XDocument.Load(s); }
            catch (System.Xml.XmlException ex) { problems.Add($"{e.FullName}: {ex.Message}"); return new XDocument(new XElement("unreadable")); }
        }, StringComparer.OrdinalIgnoreCase);
        var types = parts["[Content_Types].xml"].Root!.Elements().ToList();
        var names = new HashSet<string>(zip.Entries.Select(e => e.FullName), StringComparer.OrdinalIgnoreCase);
        if (names.Count != zip.Entries.Count) problems.Add("Two parts have one name.");
        foreach (var e in zip.Entries)
        {
            if (e.Length == 0) problems.Add($"{e.FullName} is empty.");
            if (e.FullName != "[Content_Types].xml" && !types.Any(t => "/" + e.FullName == (string?)t.Attribute("PartName") || e.FullName.EndsWith("." + (string?)t.Attribute("Extension"), StringComparison.OrdinalIgnoreCase)))
                problems.Add($"{e.FullName} has no content type.");
        }

        Dictionary<string, string> Targets(string part)
        {
            var slash = part.LastIndexOf('/') + 1;
            var result = new Dictionary<string, string>();
            if (!parts.TryGetValue(part.Substring(0, slash) + "_rels/" + part.Substring(slash) + ".rels", out var rels)) return result;
            foreach (var r in rels.Root!.Elements(Rel + "Relationship"))
            {
                var target = (string)r.Attribute("Target")!;
                if ((string?)r.Attribute("TargetMode") != "External")
                {
                    target = new Uri(new Uri("http://p/" + part), target).AbsolutePath.TrimStart('/');
                    if (!names.Contains(Uri.UnescapeDataString(target))) problems.Add($"{part}: {(string?)r.Attribute("Id")} points at {target}, which is not there.");
                }
                result.Add((string)r.Attribute("Id")!, target);
            }
            return result;
        }

        var shared = parts.TryGetValue("xl/sharedStrings.xml", out var table) ? table.Root!.Elements(Main + "si").Select(Text).ToList() : new List<string>();
        parts.TryGetValue("xl/styles.xml", out var styles);
        var formats = styles?.Root!.Element(Main + "cellXfs")?.Elements().Count() ?? 1;
        var differential = styles?.Root!.Element(Main + "dxfs")?.Elements().Count() ?? 0;
        var sheetNames = parts["xl/workbook.xml"].Descendants(Main + "sheet").Select(e => (string)e.Attribute("name")!).ToList();
        if (sheetNames.Distinct(StringComparer.OrdinalIgnoreCase).Count() != sheetNames.Count) problems.Add("Two sheets have one name.");

        foreach (var pair in parts.Where(p => !p.Key.EndsWith(".rels")))
        {
            var root = pair.Value.Root!;
            var targets = Targets(pair.Key);
            foreach (var id in root.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == R))
                if (!targets.ContainsKey(id.Value)) problems.Add($"{pair.Key}: {id.Parent!.Name.LocalName} uses {id.Value}, which has no relationship.");

            void Once(IEnumerable<string?> values, string what)
            {
                foreach (var twice in values.GroupBy(v => v).Where(g => g.Count() > 1)) problems.Add($"{pair.Key}: {what} {twice.Key} appears {twice.Count()} times.");
            }

            if (root.Name == Main + "comments") Once(root.Descendants(Main + "comment").Select(c => (string?)c.Attribute("ref")), "a comment on");
            if (root.Name == Main + "pivotTableDefinition")
                Once(new[] { "rowFields", "colFields", "pageFields" }.SelectMany(a => root.Elements(Main + a).Elements()).Select(f => (string?)f.Attribute("x") ?? (string?)f.Attribute("fld")).Where(x => x != "-2"), "pivot field");
            if (root.Name != Main + "worksheet") continue;

            Once(root.Descendants(Main + "hyperlink").Select(h => (string?)h.Attribute("ref")), "a link on");
            Once(root.Descendants(Main + "row").Select(r => (string?)r.Attribute("r")).Where(r => r != null), "row");
            foreach (var s in root.Element(Main + "sheetData")!.Descendants().Attributes("s").Concat(root.Descendants(Main + "col").Attributes("style")))
                if ((int)s >= formats) problems.Add($"{pair.Key}: style {s.Value} of {formats}.");
            foreach (var d in root.Descendants(Main + "cfRule").Attributes("dxfId"))
                if ((int)d >= differential) problems.Add($"{pair.Key}: conditional style {d.Value} of {differential}.");

            foreach (var tablePart in root.Descendants(Main + "tablePart"))
            {
                if (!targets.TryGetValue((string?)tablePart.Attribute(R + "id") ?? "", out var name) || !parts.TryGetValue(name, out var definition)) continue;
                var range = ((string)definition.Root!.Attribute("ref")!).Split(':');
                var row = int.Parse(new string(range[0].Where(char.IsDigit).ToArray()));
                var column = ColumnOf(range[0]);
                if ((string?)definition.Root.Attribute("headerRowCount") == "0") continue;
                var cells = CellsOf(root, row);
                foreach (var header in definition.Root.Descendants(Main + "tableColumn"))
                {
                    var wanted = (string)header.Attribute("name")!;
                    cells.TryGetValue(column++, out var cell);
                    var text = cell == null ? null : (string?)cell.Attribute("t") switch
                    {
                        "s" => shared[(int)cell.Element(Main + "v")!],
                        "inlineStr" => Text(cell.Element(Main + "is")!),
                        "str" => (string?)cell.Element(Main + "v"),
                        _ => null,
                    };
                    // Excel keeps a line break in the name as _x000a_ and the validator's reader gives it back either way.
                    if (text == null || Plain(text) != Plain(wanted)) problems.Add($"{name}: column '{wanted}' has the header cell '{text ?? "(not text)"}'.");
                }
            }
        }
        return problems;
    }

    private static string Plain(string text) => System.Text.RegularExpressions.Regex.Replace(text, "_x000[aAdD]_", "\n").Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n\n", "\n");

    private static string Text(XElement element) => string.Concat(element.Descendants(Main + "t").Where(t => t.Parent!.Name != Main + "rPh").Select(t => t.Value));

    private static Dictionary<int, XElement> CellsOf(XElement sheet, int row)
    {
        var at = 0;
        foreach (var r in sheet.Element(Main + "sheetData")!.Elements(Main + "row"))
        {
            at = (int?)r.Attribute("r") ?? at + 1;
            if (at != row) continue;
            var column = 0;
            return r.Elements(Main + "c").ToDictionary(c => column = c.Attribute("r") is { } a ? ColumnOf(a.Value) : column + 1);
        }
        return new Dictionary<int, XElement>();
    }

    private static int ColumnOf(string address) => address.TakeWhile(char.IsLetter).Aggregate(0, (n, c) => n * 26 + (c - 'A' + 1));
}
