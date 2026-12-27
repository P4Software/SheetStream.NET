using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Xml;
using SheetStream.Internal;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream
{
    public sealed partial class Worksheet
    {
        // Edit mode: a template sheet whose rows were all loaded into the random-access buffer. Saving writes
        // the buffer in place of the original sheetData; everything around it is copied as in template mode.
        private bool _editMode;
        private int _editedLastRow;                                   // Last row of the original sheet that holds a cell.
        private List<(int Row, int Column, RangeReference Range)>? _resultRanges; // Ranges filled by one array formula, with the cell that holds it.
        private SortedDictionary<int, List<RawAttribute>>? _rowAttributes; // Original <row> attributes, by row.

        /// <summary>
        /// Counts the cells of a template sheet before it is opened for editing, so a sheet over
        /// <see cref="PackageOptions.MaxEditableCells"/> is refused before the package changes state.
        /// </summary>
        internal static void EnsureEditable(TemplateSource template, string part, string sheetName, int limit)
        {
            var count = 0;
            using (var archive = template.OpenArchive())
            using (var r = template.OpenXml(archive, part, held: true) ?? throw new System.IO.InvalidDataException($"The workbook lists sheet '{ReadContext.Describe(sheetName)}' but has no part '{ReadContext.Describe(part)}' for it. The file is damaged."))
            {
                // Cursor discipline: Skip leaves the reader on the node after the cell, so the loop must not
                // read again after it, or it would step into the next cell and count only every other one.
                r.Read();
                while (!r.EOF)
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "c")
                    {
                        if (++count > limit) ThrowTooLarge(sheetName, limit);
                        r.Skip(); // Nothing below a cell is a cell.
                        continue;
                    }
                    r.Read();
                }
            }
        }

        // InvalidDataException, like every other limit on a workbook this library did not write, so one catch
        // around an import or an edit covers them all.
        private static void ThrowTooLarge(string sheetName, int limit)
            => throw new System.IO.InvalidDataException($"Sheet '{ReadContext.Describe(sheetName)}' has more than {limit:N0} cells. Editing keeps the whole sheet in memory and is meant for small workbooks; for a sheet this size stream the rows into a copy with Worksheets.Open (template mode) or write it from scratch with Row(). The limit is PackageOptions.MaxEditableCells.");

        /// <summary>
        /// Loads every row and cell of the template sheet into the random-access buffer. Each cell keeps its
        /// original XML for a faithful round trip and gets a parsed value, style and formula for reading.
        /// Must run right after <see cref="AttachTemplate"/>, before anything is written.
        /// </summary>
        internal void LoadTemplateCells()
        {
            if (_templateSource == null) throw new InvalidOperationException("Only a template sheet can be loaded for editing.");
            _editMode = true;
            _buffer = new SortedDictionary<int, SortedDictionary<int, BufferedCell>>();
            _cells ??= new CellCollection(this);

            var limit = Workbook.Package.Options.MaxEditableCells;
            var context = new LoadContext(_templateSource.GetSharedStringTexts(), Workbook.Styles.CustomNumberFormatCodes(), _templateSource.Date1904, _templateSource.Limits, _templateSource.Budget);
            var count = 0;
            var lastRow = 0;
            using (var archive = _templateSource.OpenArchive())
            using (var r = _templateSource.OpenRequiredXml(archive, TemplatePart!, held: true))
            {
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "sheetData") break;
                    if (r.NodeType != XmlNodeType.Element || r.LocalName != "row") continue;
                    lastRow = LoadRow(r, lastRow, context, limit, ref count);
                }
            }
            _sharedFormulas = null;
            NoteFilledHeaders();
        }

        /// <summary>
        /// Settles the column names of the sheet's tables from the header cells as they are now, before any row is written:
        /// formulas above the table must already get the new names. A header cell set to a number or a date becomes text.
        /// </summary>
        internal void SettleEditedHeaders()
        {
            if (!_editMode || _headersSettled || _buffer == null || _templateTables == null) return;
            foreach (var table in _templateTables)
            {
                _buffer!.TryGetValue(table.Range.FromRow, out var cells);
                for (var column = table.Range.FromColumn; column <= table.Range.ToColumn; column++)
                {
                    if (cells == null || !cells.TryGetValue(column, out var cell) || cell.RawInner != null) continue; // Missing, or as it was.
                    if (cell.Formula != null)
                        throw new InvalidOperationException($"Cell {CellReference.ToA1(table.Range.FromRow, column)} on sheet '{Name}' is a header of table '{table.Name}' and must hold text, not a formula. Excel cannot open the workbook otherwise.");
                    if (cell.Value == null || cell.Value is DBNull || cell.Value is CellStyle) continue; // Nothing, or refused when it is written.
                    if (!(cell.Value is RichText) && !(cell.Value is RichText[]))
                        cell.Value = Workbook.Styles.HeaderText(cell.Value, cell.Style?.Id ?? 0, _templateSource!.Date1904);
                    table.HeaderWritten(column, CellText.PlainText(cell.Value));
                }
                // A header that was already empty in the file is not this edit's doing.
                table.Complete(Workbook.TemplateColumns!, Name, column =>
                    _filledHeaders!.Contains((table.Range.FromRow, column))
                    && (cells == null || !cells.TryGetValue(column, out var cell) || cell.RawInner == null));
            }
            _headersSettled = true;
        }

        private bool _headersSettled;

        private void RefuseSettledHeader(int row, int column)
        {
            foreach (var table in _templateTables!)
                if (table.Range.FromRow == row && column >= table.Range.FromColumn && column <= table.Range.ToColumn)
                    throw new InvalidOperationException($"Cell {CellReference.ToA1(row, column)} on sheet '{Name}' is a header of table '{table.Name}' and can no longer change, because rows of another sheet were written in the meantime and their formulas may use the column's name. Change the header before writing other sheets with Row().");
        }

        private HashSet<(int Row, int Column)>? _filledHeaders; // Table header cells that had content when the sheet was loaded.

        private void NoteFilledHeaders()
        {
            if (_templateTables == null) return;
            _filledHeaders = new HashSet<(int, int)>();
            foreach (var table in _templateTables)
                if (_buffer!.TryGetValue(table.Range.FromRow, out var cells))
                    for (var column = table.Range.FromColumn; column <= table.Range.ToColumn; column++)
                        if (cells.TryGetValue(column, out var cell) && cell.RawInner!.Length > 0) _filledHeaders.Add((table.Range.FromRow, column));
        }

        /// <summary>Puts the new names of table columns into the formula of a cell that is otherwise written as it was.</summary>
        private void FollowRenamedColumns(BufferedCell cell)
        {
            var formula = FollowTemplateFormula(cell.Formula!);
            if (ReferenceEquals(formula, cell.Formula)) return;
            // The first f element; attribute values cannot hold a bare '>', because the loader escaped them.
            var inner = cell.RawInner!;
            var start = inner.IndexOf("<f>", StringComparison.Ordinal);
            if (start < 0) start = inner.IndexOf("<f ", StringComparison.Ordinal);
            start = inner.IndexOf('>', start) + 1;
            var end = inner.IndexOf("</f>", start, StringComparison.Ordinal);
            var sb = new StringBuilder(inner.Length + 32).Append(inner, 0, start);
            AppendEscapedText(sb, formula);
            cell.RawInner = sb.Append(inner, end, inner.Length - end).ToString();
            cell.Formula = formula;
        }

        /// <summary>Everything the cell loader needs to turn stored text into typed values.</summary>
        private sealed class LoadContext
        {
            private readonly ReaderOptions _limits;
            private readonly MemoryBudget _budget;

            public LoadContext(IReadOnlyList<string> sharedStrings, Dictionary<int, string> numberFormatCodes, bool date1904, ReaderOptions limits, MemoryBudget budget)
            {
                SharedStrings = sharedStrings;
                NumberFormatCodes = numberFormatCodes;
                Date1904 = date1904;
                _limits = limits;
                _budget = budget;
            }

            public IReadOnlyList<string> SharedStrings { get; }
            public Dictionary<int, string> NumberFormatCodes { get; }
            public bool Date1904 { get; }
            public StringBuilder Inner { get; } = new StringBuilder();

            /// <summary>Whether each number format id seen so far is a date, an elapsed time or a plain number.</summary>
            public Dictionary<int, ExcelReader.CellKind> FormatKinds { get; } = new Dictionary<int, ExcelReader.CellKind>();

            /// <summary>
            /// Rejects a cell whose value, or whose XML as a whole, has grown past its limit. Called while the
            /// cell is being walked, so the cell is refused when it crosses the line and not after all of it
            /// has been collected. The part's size limit alone is not enough here: text inside a CDATA section
            /// grows fourfold when it is re-escaped, and a cell may hold any number of sections.
            /// </summary>
            public void CheckCell(StringBuilder inner, StringBuilder? value)
            {
                if (value != null && value.Length > _limits.MaxCellTextLength)
                    throw new System.IO.InvalidDataException($"A cell holds more than {_limits.MaxCellTextLength:N0} characters of text. The file is damaged or was built to exhaust memory. If it is genuine, raise ReaderOptions.MaxCellTextLength.");
                if (inner.Length > _limits.MaxTokenChars)
                    throw new System.IO.InvalidDataException($"A cell holds more than {_limits.MaxTokenChars:N0} characters of XML. The file is damaged or was built to exhaust memory. If it is genuine, raise ReaderOptions.MaxCellTextLength.");
            }

            /// <summary>
            /// Charges what a loaded cell or row keeps in memory to the workbook's budget
            /// (<see cref="ReaderOptions.MaxLoadedPartBytes"/>). An edited sheet is held in memory, and what it
            /// occupies there, not only its size in the file, is what the limit promises to bound.
            /// </summary>
            public void Hold(long chars) => _budget.Charge(chars * 2 + CellCost);

            /// <summary>
            /// What a loaded cell costs besides its text: the cell object, its node in the row's sorted
            /// dictionary and a share of the row's own dictionary. Measured at close to 290 bytes for a sheet of
            /// one-cell rows, the costliest shape per cell.
            /// </summary>
            private const int CellCost = 320;

            /// <summary>What a row that keeps attributes costs besides their text: two dictionary nodes, a list and the attribute objects.</summary>
            public const int RowCost = 448;
        }

        /// <summary>Loads one <c>row</c> element (reader on its start tag) and returns its row number.</summary>
        private int LoadRow(XmlReader r, int lastRow, LoadContext context, int limit, ref int count)
        {
            var rowIndex = TemplateSource.Int(r.GetAttribute("r")) ?? lastRow + 1;
            if (rowIndex < 1 || rowIndex > CellReference.MaxRows)
                throw new System.IO.InvalidDataException($"Sheet '{Name}' has a row numbered {rowIndex}, outside Excel's range. The file is damaged.");

            // Keep the row's own attributes (height, hidden, outline level, x14ac:dyDescent...) verbatim. The
            // number is rewritten by the row writer and spans is only a hint that the new cells may invalidate.
            List<RawAttribute>? attributes = null;
            if (r.MoveToFirstAttribute())
            {
                do
                {
                    if (r.Prefix == "xmlns" || (r.Prefix.Length == 0 && (r.LocalName == "xmlns" || r.LocalName == "r" || r.LocalName == "spans"))) continue;
                    (attributes ??= new List<RawAttribute>()).Add(new RawAttribute(r.Prefix, r.LocalName, r.NamespaceURI, r.Value));
                }
                while (r.MoveToNextAttribute());
                r.MoveToElement();
            }
            if (attributes != null)
            {
                long held = LoadContext.RowCost / 2;
                foreach (var attribute in attributes) held += attribute.Value.Length + 48;
                context.Hold(held);
                (_rowAttributes ??= new SortedDictionary<int, List<RawAttribute>>())[rowIndex] = attributes;
                if (!_buffer!.ContainsKey(rowIndex)) _buffer[rowIndex] = new SortedDictionary<int, BufferedCell>();
            }
            if (r.IsEmptyElement) return rowIndex;

            var depth = r.Depth;
            var nextColumn = 1;
            r.Read();
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == depth))
            {
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "c")
                {
                    if (++count > limit) ThrowTooLarge(Name, limit);
                    LoadCell(r, rowIndex, ref nextColumn, context); // Leaves the reader after the cell.
                    // A row without cells (only a height, say) is not the end of the data; Cells.Dimension skips it too.
                    if (rowIndex > _editedLastRow) _editedLastRow = rowIndex;
                    continue;
                }
                if (r.NodeType == XmlNodeType.Element) r.Skip(); else r.Read();
            }
            return rowIndex;
        }

        /// <summary>
        /// Loads one <c>c</c> element (reader on its start tag) into the buffer and leaves the reader on the
        /// node after it. The walk serialises the cell's inner XML and picks out the formula, cached value and
        /// inline text in the same pass, so a cell is parsed once.
        /// </summary>
        private void LoadCell(XmlReader r, int rowIndex, ref int nextColumn, LoadContext context)
        {
            var reference = r.GetAttribute("r");
            var column = reference != null ? ExcelReader.ColumnOf(reference) : ExcelReader.ImpliedColumn(nextColumn);
            nextColumn = column + 1;

            string? type = null;
            var styleIndex = 0;
            List<RawAttribute>? extra = null;
            if (r.MoveToFirstAttribute())
            {
                do
                {
                    if (r.Prefix == "xmlns" || (r.Prefix.Length == 0 && r.LocalName == "xmlns")) continue;
                    if (r.Prefix.Length == 0 && r.LocalName == "r") continue;
                    if (r.Prefix.Length == 0 && r.LocalName == "s") { styleIndex = TemplateSource.Int(r.Value) ?? 0; continue; }
                    if (r.Prefix.Length == 0 && r.LocalName == "t") { type = r.Value; continue; }
                    (extra ??= new List<RawAttribute>()).Add(new RawAttribute(r.Prefix, r.LocalName, r.NamespaceURI, r.Value));
                }
                while (r.MoveToNextAttribute());
                r.MoveToElement();
            }
            if (styleIndex < 0 || !Workbook.Styles.IsValidStyleId(styleIndex))
                throw new System.IO.InvalidDataException($"Cell {CellReference.ToA1(rowIndex, column)} on sheet '{Name}' uses style index {styleIndex}, which the workbook's styles part does not define. The file is damaged.");

            var cell = new BufferedCell
            {
                RawType = type,
                RawAttributes = extra,
                Style = styleIndex > 0 ? new CellStyle(Workbook.Styles, styleIndex) : null,
            };

            string? v = null;
            string? formula = null;
            string? inline = null;
            if (r.IsEmptyElement)
            {
                cell.RawInner = "";
                r.Read();
            }
            else
            {
                WalkCellContent(r, cell, context, out v, out formula, out inline);
            }

            long extraChars = 0;
            if (extra != null)
                foreach (var attribute in extra) extraChars += attribute.Value.Length + 32;
            context.Hold(cell.RawInner!.Length + (v?.Length ?? 0) + (formula?.Length ?? 0) + (inline?.Length ?? 0) + extraChars);

            cell.Formula = formula;
            if (cell.SharedIndex != null) JoinSharedFormula(cell, rowIndex, column);
            cell.Value = TypedValue(type, v, inline, styleIndex, context);

            if (cell.Results is RangeReference filled) (_resultRanges ??= new List<(int, int, RangeReference)>()).Add((rowIndex, column, filled));

            // Duplicate references in a damaged file: the later cell wins, as it does in Excel's repair.
            if (!_buffer!.TryGetValue(rowIndex, out var cols)) _buffer[rowIndex] = cols = new SortedDictionary<int, BufferedCell>();
            cols[column] = cell;
            NoteBufferedCell(rowIndex, column);
        }

        /// <summary>A formula that was filled down: the file has its text in one cell, and the others only point at it.</summary>
        internal sealed class SharedFormula
        {
            public SharedFormula(string text, int row, int column)
            {
                Text = text;
                Row = row;
                Column = column;
            }

            public string Text { get; }
            public int Row { get; }
            public int Column { get; }
            public List<(int Row, int Column)> Dependents { get; } = new List<(int, int)>();

            /// <summary>The formula as it reads in one of its cells, or null when that cannot be worked out.</summary>
            public string? At(int row, int column) => FormulaShift.TryShift(Text, row - Row, column - Column);
        }

        private Dictionary<string, SharedFormula>? _sharedFormulas; // By the number the file gives them; needed while loading only.

        private void JoinSharedFormula(BufferedCell cell, int row, int column)
        {
            _sharedFormulas ??= new Dictionary<string, SharedFormula>(StringComparer.Ordinal);
            if (cell.Formula != null)
            {
                // The cell with the text. A number may be used again further down for another formula.
                cell.Shared = _sharedFormulas[cell.SharedIndex!] = new SharedFormula(cell.Formula, row, column);
            }
            else if (_sharedFormulas.TryGetValue(cell.SharedIndex!, out var shared))
            {
                cell.Shared = shared;
                shared.Dependents.Add((row, column));
            }
            cell.SharedIndex = null;
        }

        /// <summary>
        /// Before the cell with the text of a shared formula changes: gives every cell that points at it the formula for its own place.
        /// When one of them cannot be worked out nothing is changed and the call is refused.
        /// </summary>
        private void WriteOutSharedFormula(SharedFormula shared)
        {
            var cells = new List<(BufferedCell Cell, string Text)>();
            foreach (var (row, column) in shared.Dependents)
            {
                if (!_buffer!.TryGetValue(row, out var cols) || !cols.TryGetValue(column, out var cell) || cell.Shared != shared) continue; // Changed since.
                cells.Add((cell, shared.At(row, column) ?? throw new NotSupportedException($"Cell {CellReference.ToA1(shared.Row, shared.Column)} on sheet '{Name}' holds a formula that was filled down to {CellReference.ToA1(row, column)} ({ReadContext.Describe(shared.Text)}), and SheetStream cannot work out how it reads there. Set or clear the formula of {CellReference.ToA1(row, column)} first, or make the change in Excel.")));
            }
            foreach (var (cell, text) in cells)
            {
                var inner = cell.RawInner!;
                var start = inner.IndexOf("<f ", StringComparison.Ordinal);
                var end = inner.IndexOf('>', start);
                if (inner[end - 1] != '/') end = inner.IndexOf("</f>", end, StringComparison.Ordinal) + 3;
                var sb = new StringBuilder(inner.Length + text.Length).Append(inner, 0, start).Append("<f>");
                AppendEscapedText(sb, text);
                cell.RawInner = sb.Append("</f>").Append(inner, end + 1, inner.Length - end - 1).ToString();
                cell.Formula = text;
                cell.Shared = null;
            }
            shared.Dependents.Clear();
        }

        /// <summary>
        /// Walks the children of a non-empty <c>c</c> element, copying them to the cell's raw XML and capturing
        /// <c>f</c>, <c>v</c> and inline <c>t</c> text. The reader ends on the node after the cell's end tag.
        /// </summary>
        private static void WalkCellContent(XmlReader r, BufferedCell cell, LoadContext context, out string? v, out string? formula, out string? inline)
        {
            var sb = context.Inner;
            sb.Clear();
            v = null;
            formula = null;
            inline = null;
            var vText = (StringBuilder?)null;
            var fText = (StringBuilder?)null;
            var inlineText = (StringBuilder?)null;

            var cellDepth = r.Depth;
            var childDepth = cellDepth + 1;
            var capture = (StringBuilder?)null; // Where text nodes go while inside f, v or an inline t.
            var captureDepth = -1;
            var inInline = false;
            var phoneticDepth = -1;              // Inside rPh: copied, but not part of the cell text.
            r.Read();
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == cellDepth))
            {
                context.CheckCell(sb, capture);
                switch (r.NodeType)
                {
                    case XmlNodeType.Element:
                    {
                        var local = r.LocalName;
                        var depth = r.Depth;
                        var empty = r.IsEmptyElement;
                        if (depth - cellDepth > XmlCopy.MaxDepth)
                            throw new System.IO.InvalidDataException($"A cell nests XML deeper than {XmlCopy.MaxDepth} levels, which no Excel file does. It is damaged or crafted.");
                        if (depth == childDepth && r.NamespaceURI == OpenXmlNamespaces.Main)
                        {
                            if (local == "f")
                            {
                                fText = new StringBuilder();
                                var kind = r.GetAttribute("t");
                                cell.HasFormula = true;
                                if (kind == "shared") cell.SharedIndex = r.GetAttribute("si") ?? "";
                                // An array formula or a data table fills a range with its results from this one cell.
                                if ((kind == "array" || kind == "dataTable") && RangeReference.TryParse(r.GetAttribute("ref") ?? "", out var results)
                                    && (results.FromRow != results.ToRow || results.FromColumn != results.ToColumn)) cell.Results = results;
                                // A shared dependent (<f t="shared" si="n"/>) has no text of its own; report no formula.
                                if (kind == "shared" && r.GetAttribute("ref") == null) fText = null;
                                if (!empty && fText != null) { capture = fText; captureDepth = depth; }
                            }
                            else if (local == "v")
                            {
                                vText = new StringBuilder();
                                if (!empty) { capture = vText; captureDepth = depth; }
                            }
                            else if (local == "is")
                            {
                                inlineText = new StringBuilder();
                                inInline = !empty;
                            }
                        }
                        else if (inInline && r.NamespaceURI == OpenXmlNamespaces.Main)
                        {
                            if (local == "rPh" && phoneticDepth < 0) phoneticDepth = depth;
                            else if (local == "t" && phoneticDepth < 0 && !empty) { capture = inlineText; captureDepth = depth; }
                        }
                        AppendStartTag(sb, r, empty);
                        r.Read();
                        continue;
                    }
                    case XmlNodeType.EndElement:
                        if (r.Depth == captureDepth) { capture = null; captureDepth = -1; }
                        if (r.Depth == phoneticDepth) phoneticDepth = -1;
                        if (r.Depth == childDepth && r.LocalName == "is") inInline = false;
                        sb.Append("</").Append(QualifiedName(r)).Append('>');
                        r.Read();
                        continue;
                    case XmlNodeType.Text:
                    case XmlNodeType.CDATA:
                    case XmlNodeType.Whitespace:
                    case XmlNodeType.SignificantWhitespace:
                        capture?.Append(r.Value);
                        AppendEscapedText(sb, r.Value);
                        r.Read();
                        continue;
                    case XmlNodeType.Comment:
                        sb.Append("<!--").Append(r.Value).Append("-->");
                        r.Read();
                        continue;
                    default:
                        r.Read(); // Processing instructions and the like have no business inside a cell.
                        continue;
                }
            }
            r.Read(); // Past </c>.

            context.CheckCell(sb, capture);
            cell.RawInner = sb.ToString();
            v = vText?.ToString();
            formula = fText?.ToString();
            inline = inlineText?.ToString();
        }

        /// <summary>
        /// Appends the start tag of the element the reader is on. Elements in the main namespace are written
        /// unprefixed, because the sheet writer declares that namespace as the default; anything else carries
        /// its own declaration so the fragment stays self-contained.
        /// </summary>
        private static void AppendStartTag(StringBuilder sb, XmlReader r, bool empty)
        {
            sb.Append('<').Append(QualifiedName(r));
            // Prefixes declared on this tag: declaring one twice is not XML. Few enough that a list does.
            List<string>? declared = null;
            if (r.NamespaceURI != OpenXmlNamespaces.Main && r.NamespaceURI.Length > 0)
            {
                sb.Append(r.Prefix.Length == 0 ? " xmlns=\"" : " xmlns:" + r.Prefix + "=\"");
                AppendEscapedAttribute(sb, r.NamespaceURI);
                sb.Append('"');
                if (r.Prefix.Length > 0) (declared = new List<string>()).Add(r.Prefix);
            }
            if (r.MoveToFirstAttribute())
            {
                do
                {
                    if (r.Prefix == "xmlns" || (r.Prefix.Length == 0 && r.LocalName == "xmlns")) continue; // Declared above as needed.
                    sb.Append(' ');
                    if (r.Prefix.Length > 0)
                    {
                        sb.Append(r.Prefix).Append(':');
                        // Any prefix other than the built-in xml: needs its namespace declared on this element.
                        if (r.Prefix != "xml" && (declared == null || !declared.Contains(r.Prefix)))
                        {
                            (declared ??= new List<string>()).Add(r.Prefix);
                            sb.Append(r.LocalName).Append("=\"");
                            AppendEscapedAttribute(sb, r.Value);
                            sb.Append("\" xmlns:").Append(r.Prefix).Append("=\"");
                            AppendEscapedAttribute(sb, r.NamespaceURI);
                            sb.Append('"');
                            continue;
                        }
                    }
                    sb.Append(r.LocalName).Append("=\"");
                    AppendEscapedAttribute(sb, r.Value);
                    sb.Append('"');
                }
                while (r.MoveToNextAttribute());
                r.MoveToElement();
            }
            sb.Append(empty ? "/>" : ">");
        }

        /// <summary>Element name as written: bare for the main namespace, prefixed otherwise.</summary>
        private static string QualifiedName(XmlReader r)
            => r.NamespaceURI == OpenXmlNamespaces.Main || r.Prefix.Length == 0 ? r.LocalName : r.Prefix + ":" + r.LocalName;

        private static void AppendEscapedText(StringBuilder sb, string s)
        {
            foreach (var c in s)
            {
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    // A raw CR in the file is read back as LF; the character reference keeps it (see XmlTextUtil.WriteText).
                    case '\r': sb.Append("&#xD;"); break;
                    default: sb.Append(c); break;
                }
            }
        }

        private static void AppendEscapedAttribute(StringBuilder sb, string s)
        {
            foreach (var c in s)
            {
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\t': sb.Append("&#9;"); break;
                    case '\n': sb.Append("&#10;"); break;
                    case '\r': sb.Append("&#13;"); break;
                    default: sb.Append(c); break;
                }
            }
        }

        /// <summary>
        /// Turns a cell's stored text into the value a caller expects, with the same rules as
        /// <see cref="ExcelReader"/>: shared and inline strings become text, numbers with a date format become
        /// <see cref="DateTime"/>, elapsed-time formats <see cref="TimeSpan"/>, errors <see cref="ExcelErrorValue"/>.
        /// </summary>
        private object? TypedValue(string? type, string? v, string? inline, int styleIndex, LoadContext context)
        {
            switch (type)
            {
                case "s":
                    if (string.IsNullOrEmpty(v)) return null;
                    var index = TemplateSource.Int(v);
                    if (index.HasValue && index.Value >= 0 && index.Value < context.SharedStrings.Count) return context.SharedStrings[index.Value];
                    throw new System.IO.InvalidDataException($"A cell on sheet '{ReadContext.Describe(Name)}' refers to text number '{ReadContext.Describe(v!)}', which the workbook's table of texts does not hold. The file is damaged.");
                case "inlineStr":
                    return inline == null ? null : ExcelReader.Decode(inline);
                case "str":
                    return v == null ? null : ExcelReader.Decode(v);
                case "b":
                    return v == null ? (object?)null : v == "1" || string.Equals(v, "true", StringComparison.OrdinalIgnoreCase);
                case "e":
                    return v == null ? null : new ExcelErrorValue(v);
                case "d":
                    return v == null ? null : ReadContext.IsoDate(v);
                default:
                    if (v == null || !double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)) return v;
                    if (double.IsNaN(number) || double.IsInfinity(number)) return v; // Same rule as ExcelReader: not a number a sheet can hold.
                    var kind = ExcelReader.Classify(Workbook.Styles.NumberFormatId(styleIndex), context.NumberFormatCodes, context.FormatKinds);
                    if (kind == ExcelReader.CellKind.Date)
                    {
                        if (ExcelDate.TryFromSerial(number, context.Date1904, out var date)) return date;
                    }
                    else if (kind == ExcelReader.CellKind.Duration && ExcelDate.TryDuration(number, out var duration))
                    {
                        return duration;
                    }
                    return number;
            }
        }
    }
}
