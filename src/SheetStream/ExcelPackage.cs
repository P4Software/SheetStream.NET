using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;
using SheetStream.Internal;

namespace SheetStream
{
    /// <summary>
    /// The .xlsx container. Owns the zip archive, streams each worksheet into it as the sheet is written,
    /// and on <see cref="Save"/> emits the trailing parts (shared strings, styles, workbook, relationships
    /// and content types) that can only be known once every sheet is complete.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The package writes straight to the destination stream and never holds a sheet in memory. The price
    /// of that design is forward-only access: a <see cref="ZipArchive"/> in create mode can hold a single
    /// entry open at a time, so adding a worksheet seals the previous one, and rows must be written in
    /// ascending order. Column widths and frozen panes must be declared before the first row because the
    /// schema places them ahead of the sheet data.
    /// </para>
    /// <para>
    /// Nothing is finished until <see cref="Save"/> is called. Disposing a package that was not saved writes
    /// no workbook: <c>Dispose</c> also runs when your code throws half-way through, and a file that looks
    /// complete but holds half the rows is worse than no file. A package that writes to a path
    /// (<see cref="Create"/>, <c>OpenTemplate</c>, <c>Edit</c>) works in a temporary file beside the target
    /// and puts it in place only when <see cref="Save"/> succeeds, so a failed export leaves an existing
    /// file as it was. The analyzer that ships in this package (SS0004) points out a package that is never
    /// saved. Not thread-safe.
    /// </para>
    /// </remarks>
    /// <example>
    /// <code>
    /// using var package = ExcelPackage.Create("report.xlsx");
    /// var sheet = package.Workbook.Worksheets.Add("Data");
    /// sheet.Row().WriteCell("Hello").WriteCell(42);
    /// package.Save();
    /// </code>
    /// </example>
    public sealed partial class ExcelPackage : IDisposable
    {
        private static readonly XmlWriterSettings WriterSettings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            CloseOutput = true,
            Indent = false,
            // Line feeds in element text stay as they are; Excel shows them as line breaks. In an attribute a raw line
            // break or tab is read back as a space by every XML parser (a table column name would then differ from its
            // header cell, which Excel repairs), so there it is written as a character reference.
            NewLineHandling = NewLineHandling.Entitize,
            OmitXmlDeclaration = false,
        };

        private readonly Stream _output;
        private bool _leaveOpen;
        private ZipArchive? _archive;
        private XmlWriter? _openPart;
        private bool _written;   // The archive is complete. For a package that writes to a path it may still sit in its temporary file.
        private bool _saved;     // The workbook is where the caller asked for it.
        private bool _failed;
        private Exception? _failure; // What failed, when it is known. Repeated by every later refusal.
        private bool _disposed;

        // Parts beyond the fixed set (tables, drawings, charts, comments) and extension defaults (png, vml...).
        private readonly List<(string Part, string ContentType)> _overrides = new List<(string, string)>();
        private readonly Dictionary<string, string> _defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Creates a package that writes to <paramref name="output"/>.
        /// </summary>
        /// <param name="output">Destination stream. It only needs to support forward writes.</param>
        /// <param name="leaveOpen">
        /// <c>true</c> to leave <paramref name="output"/> open after the package is saved, for example when
        /// writing into a <see cref="MemoryStream"/> you still need to read.
        /// </param>
        /// <param name="options">Optional tuning settings.</param>
        public ExcelPackage(Stream output, bool leaveOpen = false, PackageOptions? options = null)
        {
            _output = output ?? throw new ArgumentNullException(nameof(output));
            if (!output.CanWrite) throw new ArgumentException("The output stream must be writable.", nameof(output));
            _leaveOpen = leaveOpen;
            Options = options ?? PackageOptions.Default;
#if !NET8_0_OR_GREATER
            if (!output.CanSeek) output = new ForwardOnlyStream(output);
#endif
            _archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
            Workbook = new Workbook(this);
        }

        /// <summary>
        /// Creates a package that writes a workbook to <paramref name="path"/>. The workbook is built in a
        /// temporary file in the same folder and takes the place of any existing file at
        /// <paramref name="path"/> when <see cref="Save"/> completes. Until then, and if the package is
        /// disposed without saving, whatever was at <paramref name="path"/> is untouched. The extension decides the kind of
        /// file: with <c>.xltx</c> it is an Excel template.
        /// </summary>
        public static ExcelPackage Create(string path, PackageOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("Path cannot be empty.", nameof(path));
            var package = ToFile(Path.GetFullPath(path), options, null);
            var type = WorkbookTypeFor(Path.GetExtension(path).ToLowerInvariant());
            if (type != null) package._workbookType = _ => type;
            return package;
        }

        /// <summary>
        /// Opens a package that writes to a temporary file beside <paramref name="target"/> and moves it into
        /// place on save. Shared by <see cref="Create"/>, <c>OpenTemplate</c> and <c>Edit</c>, so every
        /// package that writes to a path is all-or-nothing in the same way.
        /// </summary>
        private static ExcelPackage ToFile(string target, PackageOptions? options, TemplateSource? template)
        {
            // The temporary file lives in the same folder so the final swap is a rename on the same volume. Its
            // name is short and does not build on the target's, so a target close to the path length limit
            // still works.
            var folder = Path.GetDirectoryName(target);
            if (!string.IsNullOrEmpty(folder) && !Directory.Exists(folder))
                throw new DirectoryNotFoundException($"The folder of '{target}' does not exist. Create it first.");
            var temp = Path.Combine(folder ?? "", "~ss" + Guid.NewGuid().ToString("N").Substring(0, 12) + ".tmp");
            var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 16);
            try
            {
                FilePaths.CopyPermissions(target, temp);
                var package = new ExcelPackage(stream, leaveOpen: false, options);
                package._pendingTarget = target;
                package._pendingTemp = temp;
                if (template != null) package.Workbook.AttachTemplate(template);
                return package;
            }
            catch
            {
                stream.Dispose();
                TryDelete(temp);
                throw;
            }
        }

        /// <summary>
        /// Builds a complete workbook in memory and returns its bytes. Convenient for web endpoints that
        /// return a download, mirroring EPPlus' <c>GetAsByteArray()</c>.
        /// </summary>
        public static byte[] CreateBytes(Action<Workbook> build, PackageOptions? options = null)
        {
            if (build == null) throw new ArgumentNullException(nameof(build));
            using (var ms = new MemoryStream())
            {
                using (var package = new ExcelPackage(ms, leaveOpen: true, options))
                {
                    build(package.Workbook);
                    package.Save();
                }
                return ms.ToArray();
            }
        }

        /// <summary>
        /// Catches an asynchronous builder passed to the synchronous method, <c>CreateBytes(async wb => ...)</c>. Without this
        /// overload it compiled as <c>async void</c>: the workbook was returned empty, and the rest of the builder then
        /// failed on another thread and ended the process.
        /// </summary>
        /// <exception cref="InvalidOperationException">The builder had not finished when it returned. Use <see cref="CreateBytesAsync"/>.</exception>
        [Obsolete("The builder is asynchronous. Use await ExcelPackage.CreateBytesAsync(...) instead.")]
        public static byte[] CreateBytes(Func<Workbook, System.Threading.Tasks.Task> build, PackageOptions? options = null)
        {
            if (build == null) throw new ArgumentNullException(nameof(build));
            return CreateBytes(
                (Workbook wb) =>
                {
                    var task = build(wb);
                    if (task == null) return;
                    if (!task.IsCompleted)
                        throw new InvalidOperationException("The builder passed to CreateBytes is asynchronous and had not finished when it returned, so the workbook would be incomplete. Use await ExcelPackage.CreateBytesAsync(...) instead.");
                    task.GetAwaiter().GetResult(); // Finished: this only rethrows its exception, if it has one.
                },
                options);
        }

        /// <summary>
        /// Like <see cref="CreateBytes(Action{Workbook}, PackageOptions?)"/>, but the builder can await between sheets (a query per sheet, say).
        /// The workbook itself is still written synchronously into memory, so there is no I/O to await after
        /// the builder returns; this exists so callers need not run every query first and build afterwards.
        /// </summary>
        /// <example>
        /// <code>
        /// var bytes = await ExcelPackage.CreateBytesAsync(async wb =>
        /// {
        ///     wb.Worksheets.Add("Orders").LoadFromCollection(await db.Orders.ToListAsync(ct));
        ///     wb.Worksheets.Add("Customers").LoadFromCollection(await db.Customers.ToListAsync(ct));
        /// });
        /// </code>
        /// </example>
        public static async System.Threading.Tasks.Task<byte[]> CreateBytesAsync(Func<Workbook, System.Threading.Tasks.Task> build, PackageOptions? options = null)
        {
            if (build == null) throw new ArgumentNullException(nameof(build));
            using (var ms = new MemoryStream())
            {
                using (var package = new ExcelPackage(ms, leaveOpen: true, options))
                {
                    await build(package.Workbook).ConfigureAwait(false);
                    package.Save();
                }
                return ms.ToArray();
            }
        }

        /// <summary>The single workbook of this package.</summary>
        public Workbook Workbook { get; }

        /// <summary>The options this package was created with.</summary>
        public PackageOptions Options { get; }

        /// <summary>
        /// True once <see cref="Save"/> has completed: the workbook is written and, for a package that writes
        /// to a path, in place at that path.
        /// </summary>
        public bool IsSaved => _saved;

        /// <summary>True once the workbook's content is final, whether or not it has reached its target yet.</summary>
        internal bool IsWritten => _written;

        /// <summary>
        /// Seals the current worksheet, writes the shared strings, styles, workbook, relationship and
        /// content-type parts, and closes the zip archive. Safe to call more than once; later calls do nothing.
        /// After saving, no further worksheets or rows can be written.
        /// </summary>
        public void Save()
        {
            if (_saved) return;
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelPackage));
            ThrowIfFailed("This package cannot be saved");
            if (!_written)
            {
                EnsureASheetIsVisible(); // Before anything is written, so the caller can put it right and save again.
                try
                {
                    SaveCore();
                }
                catch (Exception ex)
                {
                    // The archive is now in an unknown state; a second attempt could only write a broken file.
                    MarkFailed(ex);
                    throw;
                }
            }
            // Putting the finished file in place is a separate step that can fail for reasons that pass (the
            // target is open in Excel). The workbook stays in its temporary file, so Save can be called again.
            CompletePendingFile();
            _saved = true;
        }

        /// <summary>
        /// Marks the package as unsaveable after a failure that left the output incomplete: a source workbook that
        /// could not be read (a damaged template part, a sheet that could not be loaded for editing), or a sheet
        /// that could not be finished. A later <see cref="Save"/> is then refused instead of writing a broken workbook.
        /// </summary>
        internal void MarkFailed() => _failed = true;

        /// <summary>Like <see cref="MarkFailed()"/>, remembering the first failure so later refusals can say what it was.</summary>
        internal void MarkFailed(Exception cause)
        {
            _failure ??= cause;
            _failed = true;
        }

        internal void ThrowIfDisposed()
        {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelPackage));
        }

        /// <summary>Throws when an earlier failure left the package unusable. <paramref name="refusal"/> says what is refused.</summary>
        internal void ThrowIfFailed(string refusal)
        {
            if (!_failed) return;
            var reason = _failure == null
                ? "the source workbook could not be read, or a sheet could not be written. The exception thrown then says why."
                : _failure.Message;
            throw new InvalidOperationException($"{refusal}, because an earlier step failed: {reason} Nothing was written to the target. Start again with a new package.", _failure);
        }

        private void EnsureASheetIsVisible()
        {
            if (Workbook.Template != null || Workbook.Worksheets.Count == 0) return;
            foreach (var sheet in Workbook.Worksheets)
                if (sheet.Visibility == SheetVisibility.Visible) return;
            throw new InvalidOperationException("At least one worksheet must stay visible; Excel cannot open a workbook whose sheets are all hidden. Make one visible and call Save again.");
        }

        private void SaveCore()
        {
            if (Workbook.Template != null)
            {
                SaveTemplate(Workbook.Template);
                _written = true;
                return;
            }

            if (Workbook.Worksheets.Count == 0) Workbook.Worksheets.Add("Sheet1"); // Excel refuses a workbook without sheets.

            Workbook.Worksheets.SealAll();

            var savedUtc = DateTime.UtcNow;
            using (var w = OpenPart("docProps/core.xml")) Workbook.Properties.WriteCore(w, savedUtc);
            using (var w = OpenPart("docProps/app.xml")) Workbook.Properties.WriteApp(w);
            using (var w = OpenPart("xl/sharedStrings.xml")) Workbook.SharedStrings.WriteTo(w);
            using (var w = OpenPart("xl/styles.xml")) Workbook.Styles.WriteTo(w);
            using (var w = OpenPart("xl/workbook.xml")) WriteWorkbookPart(w);
            using (var w = OpenPart("xl/_rels/workbook.xml.rels")) WriteWorkbookRelationships(w);
            using (var w = OpenPart("_rels/.rels")) WriteRootRelationships(w);
            using (var w = OpenPart("[Content_Types].xml")) WriteContentTypes(w);

            _archive!.Dispose(); // Writes the zip central directory.
            _archive = null;
            _output.Flush();
            _written = true;
        }

        /// <summary>
        /// Releases the package. It does not save: a package that was not saved with <see cref="Save"/> is
        /// abandoned, its temporary file (for a package that writes to a path) is deleted and the target is
        /// left as it was. A package writing to a stream you supplied leaves that stream holding whatever was
        /// written so far, which is not a complete workbook; discard it. Never throws.
        /// </summary>
        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (!_written)
            {
                // Abandoned. Closing the archive would write its directory and make the partial content look
                // like a finished workbook, so it is dropped, not closed. The steps below release what holds a
                // file or a native handle; each may fail on a half-written part and none of that matters now.
                Quietly(() => Workbook.Worksheets.Abandon());
                Quietly(() => _openPart?.Dispose());
                _openPart = null;
                _archive = null;
            }
            else
            {
                _archive?.Dispose();
                _archive = null;
            }
            if (!_leaveOpen) Quietly(() => _output.Dispose());
            DiscardPendingFile(); // Only has something to do when the save did not complete.
        }

        private static void Quietly(Action action)
        {
            try { action(); }
            catch (Exception ex) when (!(ex is OutOfMemoryException)) { }
        }

        private readonly HashSet<string> _entryNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>Adds a part to the output. Every part goes through here, so none can be written twice.</summary>
        private ZipArchiveEntry CreateEntry(string name, CompressionLevel level)
        {
            if (!_entryNames.Add(name))
                throw new InvalidDataException($"Part '{Reading.ReadContext.Describe(name)}' would be written twice. The workbook this one is based on is damaged.");
            return _archive!.CreateEntry(name, level);
        }

        /// <summary>
        /// Creates a zip entry and returns an <see cref="XmlWriter"/> positioned at its start. Only one part
        /// may be open at a time; disposing the writer closes the entry.
        /// </summary>
        internal XmlWriter OpenPart(string entryName)
        {
            if (_archive == null) throw new ObjectDisposedException(nameof(ExcelPackage));
            if (_openPart != null) throw new InvalidOperationException($"Cannot open part '{entryName}' while another part is still being written.");

            var entry = CreateEntry(entryName, Options.CompressionLevel);
            // One buffer for every part: only one part is open at a time. See PartStream for why it is not a BufferedStream.
            _partBuffer ??= new byte[Math.Max(Options.BufferSize, MinPartBuffer)];
            var stream = new PartStream(entry.Open(), _partBuffer);
            var writer = XmlWriter.Create(stream, WriterSettings);
            _openStream = stream;
            _openPart = new PartWriter(writer, this);
            return _openPart;
        }

        // The write buffer shared by the streams of all parts, and the stream of the part that is open now (the row
        // writer composes a sheet's rows straight into it).
        private byte[]? _partBuffer;
        private PartStream? _openStream;

        /// <summary>
        /// The smallest write buffer. The row writer reserves room for the fixed text of a cell before writing it, so
        /// the buffer must never be smaller than that, whatever <see cref="PackageOptions.BufferSize"/> says.
        /// </summary>
        private const int MinPartBuffer = 4096;

        /// <summary>The stream under the open part's <see cref="XmlWriter"/>, or <c>null</c> when no part is open.</summary>
        internal PartStream? OpenPartStream => _openStream;

        private void PartClosed()
        {
            _openPart = null;
            _openStream = null;
        }

        /// <summary>Declares the content type of a part written outside the fixed set (path without leading slash).</summary>
        internal void RegisterPart(string partName, string contentType) => _overrides.Add(("/" + partName, contentType));

        /// <summary>Declares the content type for every part with a given file extension.</summary>
        internal void RegisterDefault(string extension, string contentType) => _defaults[extension] = contentType;

        /// <summary>
        /// Writes a complete binary (or pre-built text) part in one go. Images are already compressed, so they
        /// are stored without deflate to save time.
        /// </summary>
        internal void WriteBinaryPart(string entryName, byte[] data)
        {
            if (_archive == null) throw new ObjectDisposedException(nameof(ExcelPackage));
            if (_openPart != null) throw new InvalidOperationException($"Cannot write part '{entryName}' while another part is still being written.");
            var isImage = entryName.EndsWith(".png", StringComparison.OrdinalIgnoreCase) || entryName.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase) || entryName.EndsWith(".gif", StringComparison.OrdinalIgnoreCase);
            var entry = CreateEntry(entryName, isImage ? CompressionLevel.NoCompression : Options.CompressionLevel);
            using (var stream = entry.Open()) stream.Write(data, 0, data.Length);
        }

        /// <summary><c>xl/workbook.xml</c>: protection, views, the sheet list, defined names and calc settings.</summary>
        private void WriteWorkbookPart(XmlWriter w)
        {
            w.WriteStartDocument(true);
            w.WriteStartElement("workbook", OpenXmlNamespaces.Main);
            w.WriteAttributeString("xmlns", "r", null, OpenXmlNamespaces.Relationships);

            // CT_Workbook order: workbookProtection, bookViews, sheets, definedNames, calcPr.
            if (Workbook.Protection is var (hash, salt, structure, windows))
            {
                w.WriteStartElement("workbookProtection");
                if (hash != null)
                {
                    w.WriteAttributeString("workbookAlgorithmName", "SHA-512");
                    w.WriteAttributeString("workbookHashValue", hash);
                    w.WriteAttributeString("workbookSaltValue", salt);
                    w.WriteAttributeString("workbookSpinCount", PasswordHasher.SpinCount.ToString(CultureInfo.InvariantCulture));
                }
                if (structure) w.WriteAttributeString("lockStructure", "1");
                if (windows) w.WriteAttributeString("lockWindows", "1");
                w.WriteEndElement();
            }

            // The active tab must be a visible sheet, otherwise Excel opens on a hidden one.
            var activeTab = 0;
            foreach (var sheet in Workbook.Worksheets)
            {
                if (sheet.Visibility == SheetVisibility.Visible) { activeTab = sheet.Index - 1; break; }
            }
            w.WriteStartElement("bookViews");
            w.WriteStartElement("workbookView");
            if (activeTab > 0)
            {
                w.WriteAttributeString("firstSheet", activeTab.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("activeTab", activeTab.ToString(CultureInfo.InvariantCulture));
            }
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("sheets");
            foreach (var sheet in Workbook.Worksheets)
                WriteSheet(w, sheet, sheet.Index, SheetRelationshipId(sheet.Index));
            w.WriteEndElement();

            WriteDefinedNames(w, NewDefinedNames());

            // Formulas are written without cached values, so ask Excel to calculate everything on open.
            if (Workbook.HasFormulas)
            {
                w.WriteStartElement("calcPr");
                w.WriteAttributeString("fullCalcOnLoad", "1");
                w.WriteEndElement();
            }

            // CT_Workbook continues: oleSize, customWorkbookViews, pivotCaches. Each cache is a workbook-level
            // relationship; the cacheId here is what the pivot table definitions point at.
            if (Workbook.PivotCaches.Count > 0)
            {
                w.WriteStartElement("pivotCaches");
                for (var i = 0; i < Workbook.PivotCaches.Count; i++)
                {
                    w.WriteStartElement("pivotCache");
                    w.WriteAttributeString("cacheId", Workbook.PivotCaches[i].ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("id", OpenXmlNamespaces.Relationships, PivotCacheRelationshipId(i));
                    w.WriteEndElement();
                }
                w.WriteEndElement();
            }

            w.WriteEndElement();
            w.WriteEndDocument();
        }

        private static void WriteSheet(XmlWriter w, Worksheet sheet, int sheetId, string relationshipId)
        {
            w.WriteStartElement("sheet", OpenXmlNamespaces.Main);
            w.WriteAttributeString("name", sheet.Name);
            w.WriteAttributeString("sheetId", sheetId.ToString(CultureInfo.InvariantCulture));
            if (sheet.Visibility == SheetVisibility.Hidden) w.WriteAttributeString("state", "hidden");
            else if (sheet.Visibility == SheetVisibility.VeryHidden) w.WriteAttributeString("state", "veryHidden");
            w.WriteAttributeString("id", OpenXmlNamespaces.Relationships, relationshipId);
            w.WriteEndElement();
        }

        private List<(string Name, int? LocalSheet, bool Hidden, string Formula)> NewDefinedNames()
        {
            // Built-in names first. Excel registers each AutoFilter through a hidden _FilterDatabase name;
            // without it some versions report the file as needing repair.
            var names = new List<(string Name, int? LocalSheet, bool Hidden, string Formula)>();
            foreach (var sheet in Workbook.Worksheets)
            {
                if (sheet.IsTemplateSheet) continue;
                var local = sheet.Index - 1;
                if (sheet.AutoFilterRange != null)
                    names.Add(("_xlnm._FilterDatabase", local, true, RangeReference.QuoteSheetName(sheet.Name) + "!" + sheet.AutoFilterRange));
                if (sheet.PageSetup.PrintAreaFormula is string area) names.Add(("_xlnm.Print_Area", local, false, area));
                if (sheet.PageSetup.PrintTitlesFormula is string titles) names.Add(("_xlnm.Print_Titles", local, false, titles));
            }
            foreach (var dn in Workbook.DefinedNames)
                names.Add((dn.Name, dn.Scope == null ? (int?)null : dn.Scope.Index - 1, dn.Hidden, dn.Formula));
            return names;
        }

        private static void WriteDefinedNames(XmlWriter w, List<(string Name, int? LocalSheet, bool Hidden, string Formula)> names, bool wrap = true)
        {
            if (names.Count == 0) return;
            if (wrap) w.WriteStartElement("definedNames", OpenXmlNamespaces.Main);
            foreach (var (name, local, hidden, formula) in names)
            {
                w.WriteStartElement("definedName", OpenXmlNamespaces.Main);
                w.WriteAttributeString("name", name);
                if (local.HasValue) w.WriteAttributeString("localSheetId", local.Value.ToString(CultureInfo.InvariantCulture));
                if (hidden) w.WriteAttributeString("hidden", "1");
                w.WriteString(XmlTextUtil.Sanitize(formula));
                w.WriteEndElement();
            }
            if (wrap) w.WriteEndElement();
        }

        /// <summary>Relationship id of the i-th pivot cache: allocated after the sheets, styles and shared strings.</summary>
        private string PivotCacheRelationshipId(int index) => "rId" + (Workbook.Worksheets.Count + 3 + index).ToString(CultureInfo.InvariantCulture);

        /// <summary><c>xl/_rels/workbook.xml.rels</c>: one relationship per sheet, then styles, shared strings and pivot caches.</summary>
        private void WriteWorkbookRelationships(XmlWriter w)
        {
            w.WriteStartDocument(true);
            w.WriteStartElement("Relationships", OpenXmlNamespaces.PackageRelationships);
            foreach (var sheet in Workbook.Worksheets)
                WriteRelationship(w, SheetRelationshipId(sheet.Index), OpenXmlNamespaces.RelWorksheet, "worksheets/sheet" + sheet.Index.ToString(CultureInfo.InvariantCulture) + ".xml");
            var next = Workbook.Worksheets.Count + 1;
            WriteRelationship(w, "rId" + next.ToString(CultureInfo.InvariantCulture), OpenXmlNamespaces.RelStyles, "styles.xml");
            WriteRelationship(w, "rId" + (next + 1).ToString(CultureInfo.InvariantCulture), OpenXmlNamespaces.RelSharedStrings, "sharedStrings.xml");
            for (var i = 0; i < Workbook.PivotCaches.Count; i++)
                WriteRelationship(w, PivotCacheRelationshipId(i), OpenXmlNamespaces.RelPivotCacheDefinition, "pivotCache/pivotCacheDefinition" + Workbook.PivotCaches[i].ToString(CultureInfo.InvariantCulture) + ".xml");
            w.WriteEndElement();
            w.WriteEndDocument();
        }

        /// <summary><c>_rels/.rels</c>: points the package at the workbook part.</summary>
        private static void WriteRootRelationships(XmlWriter w)
        {
            w.WriteStartDocument(true);
            w.WriteStartElement("Relationships", OpenXmlNamespaces.PackageRelationships);
            WriteRelationship(w, "rId1", OpenXmlNamespaces.RelOfficeDocument, "xl/workbook.xml");
            WriteRelationship(w, "rId2", OpenXmlNamespaces.RelCoreProperties, "docProps/core.xml");
            WriteRelationship(w, "rId3", OpenXmlNamespaces.RelExtendedProperties, "docProps/app.xml");
            w.WriteEndElement();
            w.WriteEndDocument();
        }

        private static void WriteRelationship(XmlWriter w, string id, string type, string target)
        {
            w.WriteStartElement("Relationship", OpenXmlNamespaces.PackageRelationships);
            w.WriteAttributeString("Id", id);
            w.WriteAttributeString("Type", type);
            w.WriteAttributeString("Target", target);
            w.WriteEndElement();
        }

        /// <summary><c>[Content_Types].xml</c>: declares the media type of every part in the package.</summary>
        private void WriteContentTypes(XmlWriter w)
        {
            w.WriteStartDocument(true);
            w.WriteStartElement("Types", OpenXmlNamespaces.ContentTypes);

            w.WriteStartElement("Default");
            w.WriteAttributeString("Extension", "rels");
            w.WriteAttributeString("ContentType", OpenXmlNamespaces.CtRelationships);
            w.WriteEndElement();
            w.WriteStartElement("Default");
            w.WriteAttributeString("Extension", "xml");
            w.WriteAttributeString("ContentType", OpenXmlNamespaces.CtXml);
            w.WriteEndElement();
            foreach (var pair in _defaults)
            {
                w.WriteStartElement("Default");
                w.WriteAttributeString("Extension", pair.Key);
                w.WriteAttributeString("ContentType", pair.Value);
                w.WriteEndElement();
            }

            WriteOverride(w, "/xl/workbook.xml", _workbookType?.Invoke(OpenXmlNamespaces.CtWorkbook) ?? OpenXmlNamespaces.CtWorkbook);
            foreach (var sheet in Workbook.Worksheets)
                WriteOverride(w, "/xl/worksheets/sheet" + sheet.Index.ToString(CultureInfo.InvariantCulture) + ".xml", OpenXmlNamespaces.CtWorksheet);
            WriteOverride(w, "/xl/styles.xml", OpenXmlNamespaces.CtStyles);
            WriteOverride(w, "/xl/sharedStrings.xml", OpenXmlNamespaces.CtSharedStrings);
            WriteOverride(w, "/docProps/core.xml", OpenXmlNamespaces.CtCoreProperties);
            WriteOverride(w, "/docProps/app.xml", OpenXmlNamespaces.CtExtendedProperties);
            foreach (var (part, contentType) in _overrides) WriteOverride(w, part, contentType);

            w.WriteEndElement();
            w.WriteEndDocument();
        }

        private static void WriteOverride(XmlWriter w, string partName, string contentType)
        {
            w.WriteStartElement("Override", OpenXmlNamespaces.ContentTypes);
            w.WriteAttributeString("PartName", partName);
            w.WriteAttributeString("ContentType", contentType);
            w.WriteEndElement();
        }

        private static string SheetRelationshipId(int sheetIndex) => "rId" + sheetIndex.ToString(CultureInfo.InvariantCulture);

        /// <summary>
        /// Thin wrapper that forwards to the real writer and tells the package when the entry is closed, so
        /// the one-open-part invariant can be enforced without the sheets knowing about the archive.
        /// </summary>
        private sealed class PartWriter : XmlWriter
        {
            private readonly XmlWriter _inner;
            private readonly ExcelPackage _owner;
            private bool _closed;

            public PartWriter(XmlWriter inner, ExcelPackage owner)
            {
                _inner = inner;
                _owner = owner;
            }

            public override WriteState WriteState => _inner.WriteState;
            public override void Flush() => _inner.Flush();
            public override string? LookupPrefix(string ns) => _inner.LookupPrefix(ns);
            public override void WriteBase64(byte[] buffer, int index, int count) => _inner.WriteBase64(buffer, index, count);
            public override void WriteCData(string? text) => _inner.WriteCData(text);
            public override void WriteCharEntity(char ch) => _inner.WriteCharEntity(ch);
            public override void WriteChars(char[] buffer, int index, int count) => _inner.WriteChars(buffer, index, count);
            public override void WriteComment(string? text) => _inner.WriteComment(text);
            public override void WriteDocType(string name, string? pubid, string? sysid, string? subset) => _inner.WriteDocType(name, pubid, sysid, subset);
            public override void WriteEndAttribute() => _inner.WriteEndAttribute();
            public override void WriteEndDocument() => _inner.WriteEndDocument();
            public override void WriteEndElement() => _inner.WriteEndElement();
            public override void WriteEntityRef(string name) => _inner.WriteEntityRef(name);
            public override void WriteFullEndElement() => _inner.WriteFullEndElement();
            public override void WriteProcessingInstruction(string name, string? text) => _inner.WriteProcessingInstruction(name, text);
            public override void WriteRaw(char[] buffer, int index, int count) => _inner.WriteRaw(buffer, index, count);
            public override void WriteRaw(string data) => _inner.WriteRaw(data);
            public override void WriteStartAttribute(string? prefix, string localName, string? ns) => _inner.WriteStartAttribute(prefix, localName, ns);
            public override void WriteStartDocument() => _inner.WriteStartDocument();
            public override void WriteStartDocument(bool standalone) => _inner.WriteStartDocument(standalone);
            public override void WriteStartElement(string? prefix, string localName, string? ns) => _inner.WriteStartElement(prefix, localName, ns);
            public override void WriteString(string? text) => _inner.WriteString(text);
            public override void WriteSurrogateCharEntity(char lowChar, char highChar) => _inner.WriteSurrogateCharEntity(lowChar, highChar);
            public override void WriteWhitespace(string? ws) => _inner.WriteWhitespace(ws);
            public override void WriteValue(int value) => _inner.WriteValue(value);
            public override void WriteValue(long value) => _inner.WriteValue(value);
            public override void WriteValue(double value) => _inner.WriteValue(value);
            public override void WriteValue(float value) => _inner.WriteValue(value);
            public override void WriteValue(decimal value) => _inner.WriteValue(value);
            public override void WriteValue(bool value) => _inner.WriteValue(value);
            public override void WriteValue(string? value) => _inner.WriteValue(value);

            protected override void Dispose(bool disposing)
            {
                if (_closed) return;
                _closed = true;
                if (disposing)
                {
                    _inner.Dispose(); // CloseOutput=true: also closes the buffered stream and the zip entry.
                    _owner.PartClosed();
                }
                base.Dispose(disposing);
            }
        }
    }
}
