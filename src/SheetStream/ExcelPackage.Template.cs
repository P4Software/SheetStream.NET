using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml;
using SheetStream.Internal;

namespace SheetStream
{
    public sealed partial class ExcelPackage
    {
        /// <summary>
        /// Opens a template workbook (designed in Excel: logo, styled headers, formulas, charts) and writes a
        /// filled copy to <paramref name="outputPath"/>. Open sheets with <c>Workbook.Worksheets.Open(name)</c>
        /// and stream rows into them, or append a sheet with <c>Workbook.Worksheets.Add(name)</c>.
        /// Everything you do not touch is copied unchanged. The template may be an ordinary
        /// workbook (<c>.xlsx</c>, <c>.xlsm</c>) or an Excel template (<c>.xltx</c>, <c>.xltm</c>); the copy is of the type
        /// the extension of <paramref name="outputPath"/> says.
        /// </summary>
        /// <exception cref="ArgumentException">
        /// The output is the template itself, or the template holds macros and the output's extension is one that cannot (<c>.xlsx</c>, <c>.xltx</c>).
        /// </exception>
        /// <example>
        /// <code>
        /// using var package = ExcelPackage.OpenTemplate("invoice-template.xlsx", "invoice-42.xlsx");
        /// var sheet = package.Workbook.Worksheets.Open("Lines");
        /// var money = sheet.TemplateStyle("D5");
        /// var row = 5;
        /// foreach (var line in lines) sheet.Row(row++).WriteCell(line.Sku).WriteCell(line.Qty).Skip(1).WriteCell(line.Total, money);
        /// package.Save();
        /// </code>
        /// </example>
        public static ExcelPackage OpenTemplate(string templatePath, string outputPath, PackageOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(templatePath)) throw new ArgumentException("Template path cannot be empty.", nameof(templatePath));
            if (FilePaths.AreSame(templatePath, outputPath))
                throw new ArgumentException("The output must be a different file from the template, so the template is never overwritten.", nameof(outputPath));
            TemplateSource source;
            using (var input = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                source = TemplateSource.Load(input, (options ?? PackageOptions.Default).SourceLimits);
            var extension = Path.GetExtension(outputPath).ToLowerInvariant();
            if (source.HasMacros && (extension == ".xlsx" || extension == ".xltx"))
                throw new ArgumentException($"The workbook '{templatePath}' contains macros, which a {extension} file cannot hold; Excel would refuse to open it. Give the output the extension .xlsm.", nameof(outputPath));
            var package = ToFile(Path.GetFullPath(outputPath), options, source);
            package._workbookType = current => WorkbookTypeFor(extension) ?? AsWorkbookType(current);
            return package;
        }

        // What the workbook part of the copy is declared as, given what the source declares; null keeps it (editing in
        // place, or from stream to stream). Excel refuses a file whose declared type does not match its extension.
        private Func<string, string>? _workbookType;

        private const string WorkbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        private const string TemplateType = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";
        private const string MacroWorkbookType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
        private const string MacroTemplateType = "application/vnd.ms-excel.template.macroEnabled.main+xml";

        /// <summary>The workbook content type a file extension stands for, or null for an extension Excel does not define.</summary>
        private static string? WorkbookTypeFor(string extension)
        {
            switch (extension)
            {
                case ".xlsx": return WorkbookType;
                case ".xltx": return TemplateType;
                case ".xlsm": return MacroWorkbookType;
                case ".xltm": return MacroTemplateType;
                default: return null;
            }
        }

        /// <summary>The type of an ordinary workbook made from a file of this type: a template becomes a workbook, macros or not stays as it is.</summary>
        private static string AsWorkbookType(string contentType)
            => contentType == TemplateType ? WorkbookType : contentType == MacroTemplateType ? MacroWorkbookType : contentType;

        /// <summary>
        /// Opens a template from a stream and writes the filled copy to <paramref name="output"/>, which must be a
        /// different stream. The copy of an Excel template (<c>.xltx</c>, <c>.xltm</c>) is an ordinary workbook.
        /// </summary>
        /// <exception cref="ArgumentException"><paramref name="output"/> is the stream the template is read from.</exception>
        public static ExcelPackage OpenTemplate(Stream template, Stream output, bool leaveOpen = false, PackageOptions? options = null)
        {
            var package = OpenStreams(template, output, nameof(output), leaveOpen, options);
            package._workbookType = AsWorkbookType;
            return package;
        }

        /// <summary>
        /// Opens a template file and writes the filled copy to <paramref name="output"/>, such as a web response buffered in a
        /// <see cref="MemoryStream"/>. The copy of an Excel template (<c>.xltx</c>, <c>.xltm</c>) is an ordinary workbook.
        /// </summary>
        public static ExcelPackage OpenTemplate(string templatePath, Stream output, bool leaveOpen = false, PackageOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(templatePath)) throw new ArgumentException("Template path cannot be empty.", nameof(templatePath));
            if (output == null) throw new ArgumentNullException(nameof(output));
            using (var template = new FileStream(templatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                return OpenTemplate(template, output, leaveOpen, options);
        }

        /// <summary>Shared by <c>OpenTemplate</c> and <c>Edit</c> from stream to stream.</summary>
        private static ExcelPackage OpenStreams(Stream template, Stream output, string outputParameter, bool leaveOpen, PackageOptions? options)
        {
            if (output == null) throw new ArgumentNullException(outputParameter);
            // The new workbook would be written after the old one, which Excel cannot open. Clearing the stream first would
            // lose the original if the package is never saved. The stream is the caller's input too, so it stays open.
            if (ReferenceEquals(template, output))
                throw new ArgumentException("The input and the output are the same stream. Write to a new MemoryStream and copy it back after Save(), or use ExcelPackage.Edit(path) to edit a file in place.", outputParameter);
            try
            {
                var source = TemplateSource.Load(template, (options ?? PackageOptions.Default).SourceLimits);
                var package = new ExcelPackage(output, leaveOpen: true, options);
                package.Workbook.AttachTemplate(source);
                package._leaveOpen = leaveOpen;
                return package;
            }
            catch
            {
                // No package reaches the caller, so an output stream it handed over is released here.
                if (!leaveOpen) output.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Save path for template mode: seals the filled sheets, writes the merged shared strings and styles,
        /// rewrites the parts that filling makes stale (workbook calc settings, the calculation chain, table
        /// ranges) and copies every other part of the template byte for byte.
        /// </summary>
        private void SaveTemplate(TemplateSource template)
        {
            if (Workbook.DefinedNames.Count > 0 || Workbook.Protection != null)
                throw new NotSupportedException("Defined names and workbook protection cannot be added to a workbook that is opened with Edit or OpenTemplate. Add them to the file in Excel first.");

            Workbook.Worksheets.SealAll();

            var written = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var stretched = new Dictionary<string, RangeStretch>(StringComparer.OrdinalIgnoreCase);      // By sheet name.
            var stretchedTables = new Dictionary<string, RangeStretch>(StringComparer.OrdinalIgnoreCase); // By table part.
            var renamedTables = new Dictionary<string, TemplateTable>(StringComparer.OrdinalIgnoreCase);
            var columns = Workbook.TemplateColumns!;
            using (var archive = template.OpenArchive())
            {
                foreach (var sheet in Workbook.Worksheets)
                {
                    if (!sheet.IsTemplateSheet) continue;
                    written.Add(sheet.TemplatePart!);
                    if (sheet.Stretch is RangeStretch stretch)
                    {
                        stretched[sheet.Name] = stretch;
                        foreach (var rel in template.ReadRelationships(archive, sheet.TemplatePart!, "/table"))
                            stretchedTables[rel.Target] = stretch;
                    }
                    if (sheet.TemplateTables != null)
                        foreach (var table in sheet.TemplateTables)
                            if (table.Changed) renamedTables[table.Part] = table;
                }

                if (template.SharedStringsPart != null)
                {
                    using (var r = template.OpenRequiredXml(archive, template.SharedStringsPart))
                    using (var w = OpenPart(template.SharedStringsPart))
                        Workbook.SharedStrings.WriteTo(w, r);
                    written.Add(template.SharedStringsPart);
                }

                using (var r = template.OpenStyles(archive))
                using (var w = OpenPart(template.StylesPart))
                    Workbook.Styles.WriteMerged(r, w);
                written.Add(template.StylesPart);

                using (var r = template.OpenRequiredXml(archive, template.WorkbookPart))
                using (var w = OpenPart(template.WorkbookPart))
                    WriteTemplateWorkbook(r, w, (name, formula) => columns.Follow(StretchName(name, formula, stretched), "(defined name)"));
                written.Add(template.WorkbookPart);

                // The calculation chain lists formula cells in evaluation order; after filling it is stale, and a
                // stale chain makes Excel offer a repair. Drop it with its relationship and content type.
                var addParts = template.StylesMissing || Workbook.Worksheets.Appended.Count != 0;
                var workbookRels = TemplateSource.RelsPartOf(template.WorkbookPart);
                using (var r = template.OpenRequiredXml(archive, workbookRels))
                using (var w = OpenPart(workbookRels))
                    CopyWithout(r, w, x => x.LocalName == "Relationship" && (x.GetAttribute("Type") ?? "").EndsWith("/calcChain", StringComparison.Ordinal),
                        append: addParts ? AddTemplateRelationships : (Action<XmlWriter>?)null);
                written.Add(workbookRels);

                using (var r = template.OpenRequiredXml(archive, "[Content_Types].xml"))
                using (var w = OpenPart("[Content_Types].xml"))
                    CopyWithout(r, w, x => x.LocalName == "Override" && template.CalcChainPart != null
                        && string.Equals((x.GetAttribute("PartName") ?? "").TrimStart('/'), template.CalcChainPart, StringComparison.OrdinalIgnoreCase),
                        RewriteWorkbookType,
                        addParts ? AddTemplateTypes : (Action<XmlWriter>?)null);
                written.Add("[Content_Types].xml");
                if (template.CalcChainPart != null) written.Add(template.CalcChainPart);

                var tableParts = new HashSet<string>(stretchedTables.Keys, StringComparer.OrdinalIgnoreCase);
                tableParts.UnionWith(renamedTables.Keys);
                if (columns.HasRenames)
                {
                    // Sheets that were not opened, and the tables of every sheet, may hold formulas that use a renamed column.
                    foreach (var (sheetName, part) in template.Sheets)
                    {
                        foreach (var rel in template.ReadRelationships(archive, part, "/table"))
                            if (!tableParts.Contains(rel.Target) && UsesRenamedColumn(template, archive, rel.Target, columns))
                                tableParts.Add(rel.Target);
                        if (written.Contains(part) || !UsesRenamedColumn(template, archive, part, columns)) continue;
                        using (var r = template.OpenRequiredXml(archive, part))
                        using (var w = OpenPart(part))
                        {
                            w.WriteStartDocument(true);
                            XmlCopy.MoveToRoot(r);
                            XmlCopy.CopySubtree(r, w, formula: formula => columns.Follow(formula, sheetName));
                            w.WriteEndDocument();
                        }
                        written.Add(part);
                    }
                }

                // Tables and everything that is copied as it is share one limit, see below.
                var remaining = template.Limits.MaxStreamedPartBytes;
                foreach (var part in tableParts)
                {
                    remaining -= ZipDirectory.Find(archive, part)?.Length ?? 0;
                    if (remaining < 0) ThrowTooMuchCopied(part);
                    using (var r = template.OpenXml(archive, part))
                    {
                        if (r == null) continue;
                        renamedTables.TryGetValue(part, out var renamed);
                        using (var w = OpenPart(part))
                            CopyTable(r, w, stretchedTables.TryGetValue(part, out var stretch) ? stretch : null, renamed, formula => columns.Follow(formula, "(table)"));
                    }
                    written.Add(part);
                }

                // Everything else is copied as it is. The names come from a file this library did not write,
                // so each is checked before it goes into the output, and the copy as a whole is capped: a zip
                // directory can point thousands of names at one compressed block, which would otherwise make
                // a file of a few hundred kilobytes unpack and repack for hours.
                var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var charts = stretched.Count > 0 ? ChartParts(template, archive) : null;
                foreach (var entry in archive.Entries)
                {
                    var name = entry.FullName;
                    if (name.EndsWith("/", StringComparison.Ordinal)) continue; // A folder entry carries nothing.
                    if (!TemplateSource.IsWritablePartName(name))
                        throw new InvalidDataException($"The workbook contains a part whose name is not a valid part name ('{(name.Length > 60 ? name.Substring(0, 60) + "..." : name)}'). The file is damaged or not a genuine workbook.");
                    if (!names.Add(name))
                        throw new InvalidDataException($"The workbook contains more than one part named '{Reading.ReadContext.Describe(name)}'. The file is damaged or not a genuine workbook.");
                    if (written.Contains(name)) continue;
                    if (charts != null && charts.Contains(name))
                    {
                        remaining -= entry.Length;
                        if (remaining < 0) ThrowTooMuchCopied(name);
                        using (var r = template.OpenRequiredXml(archive, name))
                        using (var w = OpenPart(name))
                        {
                            w.WriteStartDocument(true);
                            XmlCopy.MoveToRoot(r);
                            XmlCopy.CopySubtree(r, w, formula: f => RangeStretch.References(f, sheet => stretched.TryGetValue(sheet, out var s) ? s : null, (s, range) => s.Rule(range), singleCells: true));
                            w.WriteEndDocument();
                        }
                        continue;
                    }
                    using (var source = entry.Open()) remaining -= WriteRawPart(name, source, remaining);
                }
            }

            _archive!.Dispose();
            _archive = null;
            _output.Flush();
        }

        /// <summary>
        /// Copies a part as raw bytes (images, printer settings, custom XML, untouched sheets). Nothing is
        /// held, but the copy takes as long as the part unpacks, so it is capped like any other streamed part.
        /// </summary>
        /// <returns>The number of bytes copied.</returns>
        private long WriteRawPart(string entryName, Stream source, long maxBytes)
        {
            if (_openPart != null) throw new InvalidOperationException($"Cannot write part '{entryName}' while another part is still being written.");
            var entry = CreateEntry(entryName, Options.CompressionLevel);
            using (var target = entry.Open())
            {
                var buffer = new byte[81920];
                long total = 0;
                int read;
                while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
                {
                    total += read;
                    if (total > maxBytes) ThrowTooMuchCopied(entryName);
                    target.Write(buffer, 0, read);
                }
                return total;
            }
        }

        private void ThrowTooMuchCopied(string part)
            => throw new InvalidDataException($"The parts of the workbook that are copied unchanged unpack to more than {Workbook.Template!.Limits.MaxStreamedPartBytes:N0} bytes in all (reached in '{Reading.ReadContext.Describe(part)}'). The file is damaged or was built to waste processing time. If it is genuine, raise ReaderOptions.MaxStreamedPartBytes.");

        /// <summary>The parts that hold charts, by the type the file declares for them.</summary>
        private static HashSet<string> ChartParts(TemplateSource template, ZipArchive archive)
        {
            var parts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var r = template.OpenRequiredXml(archive, "[Content_Types].xml"))
                while (r.Read())
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "Override"
                        && r.GetAttribute("ContentType") == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
                    {
                        var part = (r.GetAttribute("PartName") ?? "").TrimStart('/');
                        template.Budget.ChargeText(part);
                        parts.Add(part);
                    }
            return parts;
        }

        /// <summary>A defined name over the data of a filled sheet follows it down, and so do the print area and the range of a filter.</summary>
        private static string StretchName(string name, string reference, Dictionary<string, RangeStretch> stretched)
        {
            if (stretched.Count == 0) return reference;
            RangeStretch? Find(string sheet) => stretched.TryGetValue(sheet, out var s) ? s : null;
            return name == "_xlnm.Print_Area" || name == "_xlnm._FilterDatabase"
                ? RangeStretch.References(reference, Find, (s, range) => s.Table(range), singleCells: false)
                : name.StartsWith("_xlnm.", StringComparison.Ordinal) ? reference
                : RangeStretch.References(reference, Find, (s, range) => s.Rule(range), singleCells: false);
        }

        /// <summary>
        /// Copies <c>workbook.xml</c>, setting <c>fullCalcOnLoad</c> so template formulas that read the new rows
        /// (totals, lookups) show correct values the moment the file opens.
        /// </summary>
        private void WriteTemplateWorkbook(XmlReader r, XmlWriter w, Func<string, string, string> nameFormula)
        {
            // Elements that follow calcPr in CT_Workbook; a missing calcPr is inserted before the first of them.
            var afterCalc = new HashSet<string> { "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst" };
            w.WriteStartDocument(true);
            XmlCopy.MoveToRoot(r);
            if (r.IsEmptyElement) throw new InvalidDataException("The workbook part is empty: it lists no sheets. The file is damaged.");
            XmlCopy.CopyStartElement(r, w);
            r.Read();
            var wroteCalc = false;
            var appendSheets = Workbook.Worksheets.Appended.Count != 0;
            var names = NewDefinedNames();
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 0))
            {
                if (r.NodeType != XmlNodeType.Element || r.Depth != 1) { XmlCopy.CopyNode(r, w); r.Read(); continue; }
                if (appendSheets && r.LocalName == "sheets" && r.NamespaceURI == OpenXmlNamespaces.Main && !r.IsEmptyElement)
                {
                    XmlCopy.CopyStartElement(r, w);
                    r.Read();
                    while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 1)) XmlCopy.CopySubtree(r, w);
                    foreach (var added in Workbook.Worksheets.Appended)
                        WriteSheet(w, added.Sheet, added.Id, added.RelId);
                    w.WriteEndElement();
                    r.Read();
                    appendSheets = false;
                    continue;
                }

                // New filters and print settings belong in the original definedNames or just before calcPr.
                if (names.Count > 0 && (r.LocalName == "calcPr" || afterCalc.Contains(r.LocalName)))
                {
                    WriteDefinedNames(w, names);
                    names.Clear();
                }
                if (r.LocalName == "calcPr")
                {
                    w.WriteStartElement(r.Prefix, r.LocalName, r.NamespaceURI);
                    if (r.MoveToFirstAttribute())
                    {
                        do { if (r.LocalName != "fullCalcOnLoad") w.WriteAttributeString(r.Prefix, r.LocalName, r.NamespaceURI, r.Value); }
                        while (r.MoveToNextAttribute());
                        r.MoveToElement();
                    }
                    w.WriteAttributeString("fullCalcOnLoad", "1");
                    w.WriteEndElement();
                    r.Skip();
                    wroteCalc = true;
                    continue;
                }
                if (!wroteCalc && afterCalc.Contains(r.LocalName))
                {
                    WriteCalcPr(w);
                    wroteCalc = true;
                }
                if (r.LocalName == "definedNames" && (!r.IsEmptyElement || names.Count != 0))
                {
                    if (r.IsEmptyElement)
                    {
                        WriteDefinedNames(w, names);
                        names.Clear();
                        r.Read();
                        continue;
                    }
                    XmlCopy.CopyStartElement(r, w);
                    r.Read();
                    while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 1))
                    {
                        var name = r.NodeType == XmlNodeType.Element ? r.GetAttribute("name") ?? "" : "";
                        XmlCopy.CopySubtree(r, w, formula: formula => nameFormula(name, formula));
                    }
                    WriteDefinedNames(w, names, wrap: false);
                    names.Clear();
                    w.WriteEndElement();
                    r.Read();
                    continue;
                }
                XmlCopy.CopySubtree(r, w);
            }
            if (appendSheets) throw new InvalidDataException("The workbook has no sheet list. The file is damaged.");
            WriteDefinedNames(w, names);
            if (!wroteCalc) WriteCalcPr(w);
            w.WriteEndElement();
            w.WriteEndDocument();
        }

        private static void WriteCalcPr(XmlWriter w)
        {
            w.WriteStartElement("calcPr", OpenXmlNamespaces.Main);
            w.WriteAttributeString("fullCalcOnLoad", "1");
            w.WriteEndElement();
        }

        /// <summary>Declares the workbook part as the type the copy should have (see <see cref="_workbookType"/>); every other part keeps its type.</summary>
        private string? RewriteWorkbookType(string element, string attribute, string value)
            => _workbookType != null && attribute == "ContentType"
               && (value == WorkbookType || value == TemplateType || value == MacroWorkbookType || value == MacroTemplateType)
                ? _workbookType(value)
                : value;

        /// <summary>Copies a whole XML part, leaving out the elements <paramref name="drop"/> selects.</summary>
        private static void CopyWithout(XmlReader r, XmlWriter w, Func<XmlReader, bool> drop, XmlCopy.AttributeRewriter? rewrite = null, Action<XmlWriter>? append = null)
        {
            w.WriteStartDocument(true);
            XmlCopy.MoveToRoot(r);
            // The elements to drop are children. If the root itself matches, the part is not what its name
            // says it is, and copying "nothing" would leave a document without a root element.
            if (drop(r))
                throw new InvalidDataException($"A part of the workbook starts with a '{r.LocalName}' element where its container element belongs. The file is damaged.");
            if (append == null) XmlCopy.CopySubtree(r, w, rewrite, drop);
            else if (r.IsEmptyElement) throw new InvalidDataException($"A part of the workbook holds an empty '{r.LocalName}' element. The file is damaged.");
            else
            {
                XmlCopy.CopyStartElement(r, w, rewrite);
                r.Read();
                while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 0)) XmlCopy.CopySubtree(r, w, rewrite, drop);
                append(w);
                w.WriteEndElement();
            }
            w.WriteEndDocument();
        }

        private void AddTemplateRelationships(XmlWriter w)
        {
            var template = Workbook.Template!;
            if (template.StylesMissing)
                WriteRelationship(w, "sheetStreamStyles", OpenXmlNamespaces.RelStyles, "/" + template.StylesPart);
            foreach (var added in Workbook.Worksheets.Appended)
                WriteRelationship(w, added.RelId, OpenXmlNamespaces.RelWorksheet, "/" + added.Part);
        }

        private void AddTemplateTypes(XmlWriter w)
        {
            var template = Workbook.Template!;
            if (template.StylesMissing)
                WriteOverride(w, "/" + template.StylesPart, OpenXmlNamespaces.CtStyles);
            foreach (var added in Workbook.Worksheets.Appended)
                WriteOverride(w, "/" + added.Part, OpenXmlNamespaces.CtWorksheet);
        }

        /// <summary>True when a formula in the part uses a table column that got another name.</summary>
        private static bool UsesRenamedColumn(TemplateSource template, ZipArchive archive, string part, TableColumnUses columns)
        {
            using (var r = template.OpenXml(archive, part))
            {
                var inFormula = false;
                while (r != null && r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element) inFormula = !r.IsEmptyElement && XmlCopy.HoldsFormula(r.LocalName);
                    else if (r.NodeType == XmlNodeType.EndElement) inFormula = false;
                    else if (inFormula && r.NodeType == XmlNodeType.Text && !ReferenceEquals(columns.Follow(r.Value, part), r.Value)) return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Copies a table part, stretching its range and filter over the rows written below its header and giving the
        /// columns the names their header cells have now.
        /// </summary>
        private static void CopyTable(XmlReader r, XmlWriter w, RangeStretch? rows, TemplateTable? renamed, Func<string, string> formula)
        {
            w.WriteStartDocument(true);
            XmlCopy.MoveToRoot(r);
            // A totals row sits at the table's bottom; stretching would run the data over it, so leave such tables alone.
            var hasTotals = (TemplateSource.Int(r.GetAttribute("totalsRowCount")) ?? 0) > 0;
            var stretch = rows != null && !hasTotals;
            var column = 0;
            XmlCopy.CopySubtree(r, w, (element, attribute, value) =>
                stretch && attribute == "ref" && (element == "table" || element == "autoFilter") ? RangeStretch.Each(value, rows!.Table)
                : renamed != null && element == "tableColumn" && attribute == "name" ? XmlTextUtil.Sanitize(renamed.NameOf(column++))
                : value, formula: formula);
            w.WriteEndDocument();
        }
    }
}
