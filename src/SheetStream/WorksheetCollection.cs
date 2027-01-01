using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using SheetStream.Internal;

namespace SheetStream
{
    /// <summary>
    /// The worksheets of a workbook. Rows written with <c>Row()</c> or <c>LoadFrom...</c> go straight into the file, one sheet at
    /// a time, so adding a sheet or starting the rows of another one ends the sheet that was being written. Sheets filled through
    /// <c>Cells[...]</c> or opened with <c>Worksheets.Edit</c> are kept in memory and stay open until the package is saved.
    /// </summary>
    public sealed class WorksheetCollection : IReadOnlyList<Worksheet>
    {
        /// <summary>Characters Excel forbids in a sheet name.</summary>
        private static readonly char[] ForbiddenNameChars = { ':', '\\', '/', '?', '*', '[', ']' };

        private readonly Workbook _workbook;
        private readonly List<Worksheet> _sheets = new List<Worksheet>();
        private readonly HashSet<string> _names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // Only new sheets in an existing file need entries appended to the copied package parts.
        internal List<(Worksheet Sheet, int Id, string RelId, string Part)> Appended { get; }
            = new List<(Worksheet, int, string, string)>();

        internal WorksheetCollection(Workbook workbook)
        {
            _workbook = workbook;
        }

        /// <inheritdoc />
        public int Count => _sheets.Count;

        /// <inheritdoc />
        public Worksheet this[int index] => index >= 0 && index < _sheets.Count ? _sheets[index]
            : throw new ArgumentOutOfRangeException(nameof(index), index, _workbook.Template != null && _sheets.Count == 0
                ? "No sheet has been opened yet. Use Worksheets.Edit(index) or Worksheets.Open(index); Workbook.SheetNames lists the sheets of the file."
                : $"{_sheets.Count} sheet(s) have been added or opened. The index starts at 0.");

        /// <summary>A sheet that was added or opened, by its tab name (case-insensitive).</summary>
        /// <exception cref="ArgumentException">There is no such sheet yet.</exception>
        public Worksheet this[string name]
        {
            get
            {
                foreach (var sheet in _sheets)
                    if (string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)) return sheet;
                throw new ArgumentException(_workbook.Template != null
                    ? $"Sheet '{Reading.ReadContext.Describe(name ?? "")}' has not been opened. Use Worksheets.Edit(name) to change its cells or Worksheets.Open(name) to fill it."
                    : $"No sheet named '{Reading.ReadContext.Describe(name ?? "")}' has been added.", nameof(name));
            }
        }

        /// <summary>The sheet currently accepting rows, or <c>null</c> before the first sheet is added.</summary>
        public Worksheet? Current => _sheets.Count == 0 ? null : _sheets[_sheets.Count - 1];

        /// <summary>
        /// Adds a worksheet and makes it the current one. A sheet whose rows were being streamed is finished and can
        /// no longer change; one filled through <c>Cells[...]</c> stays open.
        /// In a workbook opened with <c>Edit</c> or <c>OpenTemplate</c> new sheets follow all the original tabs.
        /// Tables, pictures, charts, pivot tables and comments cannot be added in that mode.
        /// </summary>
        /// <param name="name">
        /// Tab name: 1 to 31 characters, unique within the workbook (case-insensitive), without any of
        /// <c>: \ / ? * [ ]</c>, and not starting or ending with an apostrophe.
        /// </param>
        public Worksheet Add(string name)
        {
            ValidateName(name);
            _workbook.Package.ThrowIfDisposed();
            if (_workbook.Package.IsWritten) throw new InvalidOperationException("Cannot add a worksheet after the package has been saved.");
            _workbook.Package.ThrowIfFailed("Cannot add a worksheet");

            var template = _workbook.Template;
            var added = template?.AllocateSheet();
            SealCurrent();

            var index = template == null ? _sheets.Count + 1 : template.Sheets.Count + template.OtherSheets.Count + Appended.Count + 1;
            var part = added?.Part ?? "xl/worksheets/sheet" + index.ToString(CultureInfo.InvariantCulture) + ".xml";
            var sheet = new Worksheet(_workbook, index, name, part);
            if (added.HasValue) Appended.Add((sheet, added.Value.Id, added.Value.RelId, part));
            _sheets.Add(sheet);
            _names.Add(name);
            return sheet;
        }

        /// <summary>
        /// Opens a sheet of the template for filling (template mode only) and makes it the current one; a sheet whose rows
        /// were being streamed is finished. Sheets you do not open are copied unchanged.
        /// </summary>
        /// <param name="name">The sheet's tab name in the template (case-insensitive).</param>
        public Worksheet Open(string name)
        {
            var template = _workbook.Template ?? throw new InvalidOperationException("Worksheets.Open is for workbooks created with ExcelPackage.OpenTemplate. Use Worksheets.Add to create sheets.");
            return OpenCore(template, FindTemplateSheet(template, name), edit: false);
        }

        /// <summary>Opens a sheet for filling by its zero-based position in <see cref="Workbook.SheetNames"/>. See <see cref="Open(string)"/>.</summary>
        public Worksheet Open(int index)
        {
            var template = _workbook.Template ?? throw new InvalidOperationException("Worksheets.Open is for workbooks created with ExcelPackage.OpenTemplate. Use Worksheets.Add to create sheets.");
            return OpenCore(template, CheckIndex(template, index), edit: false);
        }

        private static int CheckIndex(TemplateSource template, int index)
            => index >= 0 && index < template.Sheets.Count ? index : throw new ArgumentOutOfRangeException(nameof(index), index, $"The workbook has {template.Sheets.Count} sheet(s).");

        /// <summary>
        /// Opens a sheet of the workbook being edited with every existing cell loaded into <see cref="Worksheet.Cells"/>
        /// (edit mode), and makes it the current one. Several sheets can be open for editing at the same time. Read values with
        /// <c>sheet.Cells["B2"].Value</c>, change them, add rows below <c>sheet.Cells.Dimension.LastRow</c>, and
        /// <see cref="ExcelPackage.Save"/> writes the whole sheet back. Cells you do not touch are written exactly
        /// as they were; sheets you do not open are copied unchanged. Meant for small workbooks: a sheet with
        /// more than <see cref="PackageOptions.MaxEditableCells"/> cells is refused.
        /// </summary>
        /// <param name="name">The sheet's tab name (case-insensitive).</param>
        /// <example>
        /// <code>
        /// using var package = ExcelPackage.Edit("budget.xlsx");
        /// var sheet = package.Workbook.Worksheets.Edit("Q4");
        /// sheet.Cells["B4"].Value = 1250;
        /// package.Save();
        /// </code>
        /// </example>
        public Worksheet Edit(string name)
        {
            var template = _workbook.Template ?? throw new InvalidOperationException("Worksheets.Edit is for workbooks opened with ExcelPackage.Edit (or OpenTemplate). Use Worksheets.Add to create sheets.");
            return OpenCore(template, FindTemplateSheet(template, name), edit: true);
        }

        /// <summary>Opens a sheet for editing by its zero-based position in <see cref="Workbook.SheetNames"/>. See <see cref="Edit(string)"/>.</summary>
        public Worksheet Edit(int index)
        {
            var template = _workbook.Template ?? throw new InvalidOperationException("Worksheets.Edit is for workbooks opened with ExcelPackage.Edit (or OpenTemplate). Use Worksheets.Add to create sheets.");
            return OpenCore(template, CheckIndex(template, index), edit: true);
        }

        private static int FindTemplateSheet(TemplateSource template, string name)
        {
            var position = template.Sheets.FindIndex(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
            if (position >= 0) return position;
            if (template.OtherSheets.Exists(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase)))
                throw new NotSupportedException($"Sheet '{Reading.ReadContext.Describe(name)}' is a chart sheet or another sheet without cells. It is copied as it is; there is nothing in it to edit or fill.");
            var names = new List<string>();
            foreach (var s in template.Sheets) names.Add(s.Name);
            throw new ArgumentException($"The workbook has no sheet named '{Reading.ReadContext.Describe(name)}'. Sheets: {Reading.ReadContext.DescribeSheets(names)}.", nameof(name));
        }

        /// <summary>
        /// Opens template sheet <paramref name="position"/> for streaming (template mode) or, with
        /// <paramref name="edit"/>, with its cells loaded (edit mode). The size check runs before the current
        /// sheet is sealed so a refused sheet leaves the package exactly as it was.
        /// </summary>
        private Worksheet OpenCore(TemplateSource template, int position, bool edit)
        {
            _workbook.Package.ThrowIfDisposed();
            if (_workbook.Package.IsWritten) throw new InvalidOperationException("Cannot open a worksheet after the package has been saved.");
            _workbook.Package.ThrowIfFailed("Cannot open a worksheet");
            var (sheetName, part) = template.Sheets[position];
            if (_names.Contains(sheetName))
                throw new InvalidOperationException($"Sheet '{Reading.ReadContext.Describe(sheetName)}' has already been opened. Each sheet of the workbook can be opened once; Worksheets[\"name\"] returns it.");
            // Checked before the output is touched, so a sheet that cannot be opened leaves the package usable.
            if (!template.HasPart(part))
                throw new System.IO.InvalidDataException($"The workbook lists sheet '{Reading.ReadContext.Describe(sheetName)}' but has no part '{Reading.ReadContext.Describe(part)}' for it. The file is damaged.");
            if (edit) Worksheet.EnsureEditable(template, part, sheetName, _workbook.Package.Options.MaxEditableCells);
            var tables = TemplateTable.Load(template, part);
            _names.Add(sheetName);

            SealCurrent();
            var sheet = new Worksheet(_workbook, position + 1, sheetName, part);
            sheet.AttachTemplate(template, part, tables);
            _sheets.Add(sheet);
            if (edit)
            {
                // After a load failure (damaged XML) the package must refuse to save, or it would write a half-loaded sheet.
                try { sheet.LoadTemplateCells(); }
                catch (Exception ex) { _workbook.Package.MarkFailed(ex); throw; }
            }
            return sheet;
        }

        /// <summary>
        /// Finishes the sheet whose rows are being streamed before another one starts; sheets in memory stay open. A sheet that cannot be finished (a table whose header
        /// texts are missing or repeated, say) has left part of itself in the output, so the package can no longer be
        /// saved: a caller that catches the exception and goes on must not end up with a workbook Excel cannot open.
        /// </summary>
        private void SealCurrent()
        {
            var sheet = _writing;
            _writing = null;
            try { sheet?.Seal(); }
            catch (Exception ex) { _workbook.Package.MarkFailed(ex); throw; }
        }

        private Worksheet? _writing; // The sheet whose rows are going to the output now.

        /// <summary>
        /// Called before the first row of a sheet is written: the archive takes one sheet at a time, so the one before it ends here.
        /// In an edited workbook the headers of all tables are settled first, because formulas written from here on use the new names.
        /// </summary>
        internal void BeginWriting(Worksheet sheet)
        {
            if (_writing != null && _writing != sheet) SealCurrent();
            if (_workbook.Template != null)
                foreach (var other in _sheets) other.SettleEditedHeaders();
            _writing = sheet;
        }

        /// <summary>Writes every sheet that is still open. Called by the package before writing the trailing parts.</summary>
        internal void SealAll()
        {
            SealCurrent();
            foreach (var sheet in _sheets) sheet.Seal();
        }

        /// <summary>Releases what the sheets hold open when the package is disposed without having been saved.</summary>
        internal void Abandon()
        {
            foreach (var sheet in _sheets) sheet.Abandon();
        }

        private void ValidateName(string name)
        {
            if (name == null) throw new ArgumentNullException(nameof(name));
            if (name.Length == 0) throw new ArgumentException("Sheet name cannot be empty.", nameof(name));
            if (name.Length > 31) throw new ArgumentException($"Sheet name '{name}' is longer than Excel's limit of 31 characters.", nameof(name));
            if (name.IndexOfAny(ForbiddenNameChars) >= 0) throw new ArgumentException($"Sheet name '{name}' contains a forbidden character (: \\ / ? * [ ]).", nameof(name));
            XmlTextUtil.EnsureNoControlCharacters(name, "sheet name", nameof(name));
            if (name[0] == '\'' || name[name.Length - 1] == '\'') throw new ArgumentException($"Sheet name '{name}' cannot start or end with an apostrophe.", nameof(name));
            if (_names.Contains(name) || _workbook.Template?.HasSheetName(name) == true)
                throw new ArgumentException($"A sheet named '{name}' already exists (names are case-insensitive).", nameof(name));
        }

        /// <inheritdoc />
        public IEnumerator<Worksheet> GetEnumerator() => _sheets.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
