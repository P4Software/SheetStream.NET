using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using SheetStream.Internal;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream
{
    public sealed partial class Worksheet
    {
        // Template mode: the sheet streams the template's XML around the rows the caller writes.
        private TemplateSource? _templateSource;
        private ZipArchive? _templateArchive;
        private XmlReader? _templateReader;
        private bool _templateInSheetData;
        private int? _templateRowAhead;       // Row number of the template <row> the reader is parked on.
        private int _templateLastRow;         // For template rows written without an r attribute.
        private int _firstWrittenRow;         // First row written by the caller (0 = none).

        /// <summary>The template part this sheet fills, or null for a sheet written from scratch.</summary>
        internal string? TemplatePart { get; private set; }

        /// <summary>True when this sheet fills a sheet of a template workbook.</summary>
        public bool IsTemplateSheet => _templateSource != null;

        /// <summary>
        /// Number of template rows holding values or formulas that were replaced because a row with the same
        /// number was written (formatted but empty rows do not count).
        /// Lets callers detect a template footer that the data overran.
        /// </summary>
        public int ReplacedTemplateRows { get; private set; }

        // Blocks of rows the caller wrote without a gap, and where the data starts in them.
        private List<(int First, int Last)>? _writtenRuns;
        private List<int>? _loadedFrom;
        private int? _firstDataRow;

        /// <summary>
        /// On a sheet of a template: the first row of the data, when SheetStream cannot tell. Validations, conditional formats and
        /// named ranges that cover this row are stretched down to the last row you write. Needed only for a sheet without a table where
        /// title rows, headers and data are written one directly below the other; a table, a gap or a <c>LoadFrom...</c> call show where the data starts.
        /// </summary>
        /// <example><code>sheet.FirstDataRow = 5;</code></example>
        public int? FirstDataRow
        {
            get => _firstDataRow;
            set
            {
                EnsureNotSealed();
                if (_templateSource == null || _editMode) throw new InvalidOperationException("FirstDataRow is for sheets of a template, opened with Worksheets.Open.");
                if (value.HasValue) ValidateRow(value.Value, nameof(value));
                _firstDataRow = value;
            }
        }

        /// <summary>Notes the first data row of a loaded collection.</summary>
        private void NoteDataStart(int row)
        {
            if (_templateSource == null) return;
            _loadedFrom ??= new List<int>();
            if (_loadedFrom.Count == 0 || row != CurrentRow + 1) _loadedFrom.Add(row); // The next batch of the same data starts nothing.
        }

        private void NoteWrittenRow(int row)
        {
            _writtenRuns ??= new List<(int, int)>();
            var last = _writtenRuns.Count - 1;
            if (last >= 0 && _writtenRuns[last].Last == row - 1) _writtenRuns[last] = (_writtenRuns[last].First, row);
            else _writtenRuns.Add((row, row));
        }

        /// <summary>
        /// How the ranges of the sheet follow the rows that were written, or null when none do. An edited sheet rewrites every row, so
        /// there only the rows appended below the original last row count: a table that ended on the last row grows over them.
        /// </summary>
        internal RangeStretch? Stretch
        {
            get
            {
                if (_stretch != null) return _stretch;
                if (_editMode)
                {
                    if (_editedLastRow == 0 || CurrentRow <= _editedLastRow) return null;
                    return _stretch = new RangeStretch(new List<(int, int)> { (_editedLastRow + 1, CurrentRow) }, null, null, null);
                }
                return _writtenRuns == null ? null : _stretch = new RangeStretch(_writtenRuns, _firstDataRow, _loadedFrom, _templateTables);
            }
        }

        private RangeStretch? _stretch; // Asked for only once the last row is written.

        /// <summary>
        /// Releases the AutoFit spill file and the template reader of a sheet that will never be sealed,
        /// because its package was disposed without being saved. Without this the spill file would stay on
        /// disk until the garbage collector got round to its handle.
        /// </summary>
        internal void Abandon()
        {
            try { _spill?.Dispose(); } catch (System.IO.IOException) { }
            _spill = null;
            try { _templateReader?.Dispose(); } catch (System.Xml.XmlException) { } catch (System.IO.IOException) { }
            _templateReader = null;
            _templateArchive?.Dispose();
            _templateArchive = null;
        }

        // The sheet's tables, or null when it has none. Their column names follow what is written into the header rows.
        private List<TemplateTable>? _templateTables;
        private int _templateHeadersDone; // Last row whose table headers are settled.

        internal IReadOnlyList<TemplateTable>? TemplateTables => _templateTables;

        /// <summary>
        /// After the caller's row: when it replaced the header row of a table, settles the column names. An edited sheet
        /// does this before its first row is written (see <see cref="SettleEditedHeaders"/>).
        /// </summary>
        private void CompleteTemplateHeaders()
        {
            if (_templateTables == null || _editMode || CurrentRow == 0 || CurrentRow == _templateHeadersDone) return;
            _templateHeadersDone = CurrentRow;
            foreach (var table in _templateTables)
                if (table.Range.FromRow == CurrentRow) table.Complete(Workbook.TemplateColumns!, Name, _ => true);
        }

        // A formula of the template on its way to the output: columns that got a new name are renamed in it.
        private string FollowTemplateFormula(string formula) => Workbook.TemplateColumns!.Follow(formula, Name);

        internal void AttachTemplate(TemplateSource source, string part, List<TemplateTable>? tables)
        {
            _templateSource = source;
            _templateTables = tables;
            TemplatePart = part;
            _templateArchive = source.OpenArchive();
            _templateReader = source.OpenXml(_templateArchive, part)
                ?? throw new System.IO.InvalidDataException($"The workbook lists sheet '{ReadContext.Describe(Name)}' but has no part '{ReadContext.Describe(part)}' for it. The file is damaged.");
        }

        /// <summary>
        /// Returns the style of a cell in the template (for example the formatted first data row), so new
        /// rows can look exactly like the designer intended. Returns the default style when the cell has none.
        /// </summary>
        /// <example><code>var money = sheet.TemplateStyle("D5");</code></example>
        /// <remarks>
        /// Call it once per cell, before the row loop, and keep the result. The first question about a cell
        /// reads the template sheet from the top down to that cell's row; the answer is then remembered, so
        /// asking again costs nothing.
        /// </remarks>
        public CellStyle TemplateStyle(string cell)
        {
            if (_templateSource == null) throw new InvalidOperationException("TemplateStyle is only available on sheets opened from a template.");
            var (row, column) = RangeReference.ParseCell(cell);
            var wanted = CellReference.ToA1(row, column);
            if (_templateStyles != null && _templateStyles.TryGetValue(wanted, out var known)) return known;
            var found = FindTemplateStyle(row, column, wanted);
            (_templateStyles ??= new Dictionary<string, CellStyle>(StringComparer.Ordinal))[wanted] = found;
            return found;
        }

        // Answers already given by TemplateStyle, by cell address. A caller that asks inside its row loop
        // would otherwise re-read the sheet for every row it writes.
        private Dictionary<string, CellStyle>? _templateStyles;

        private CellStyle FindTemplateStyle(int row, int column, string wanted)
        {
            if (_templateSource == null) throw new InvalidOperationException("TemplateStyle is only available on sheets opened from a template.");
            using (var archive = _templateSource.OpenArchive())
            using (var r = _templateSource.OpenRequiredXml(archive, TemplatePart!))
            {
                // Cells and rows may omit their r attribute (SheetStream itself does for consecutive cells); the
                // position is then the row after the previous one, and the column after the previous cell.
                var currentRow = 0;
                var nextColumn = 1;
                while (r.Read())
                {
                    if (r.NodeType != XmlNodeType.Element) continue;
                    if (r.LocalName == "row")
                    {
                        // Rows are in ascending order; once past the wanted row, use the row's own style if any.
                        currentRow = TemplateSource.Int(r.GetAttribute("r")) ?? currentRow + 1;
                        nextColumn = 1;
                        if (currentRow > row) break;
                        continue;
                    }
                    if (r.LocalName == "c")
                    {
                        var reference = r.GetAttribute("r");
                        bool isWanted;
                        if (reference != null)
                        {
                            isWanted = string.Equals(reference, wanted, StringComparison.OrdinalIgnoreCase);
                            // Keep counting after a referenced cell, so a following unreferenced one lands right.
                            // A reference this method cannot read is not the wanted cell, and not a place to resume from.
                            if (RangeReference.TryParse(reference, out var parsed)) nextColumn = parsed.FromColumn + 1;
                        }
                        else
                        {
                            isWanted = currentRow == row && nextColumn == column;
                            nextColumn++;
                        }
                        if (isWanted)
                        {
                            var s = TemplateSource.Int(r.GetAttribute("s")) ?? 0;
                            return s == 0 ? Workbook.Styles.Default : new CellStyle(Workbook.Styles, s);
                        }
                    }
                }
            }
            return Workbook.Styles.Default;
        }

        /// <summary>
        /// Copies the template sheet's start: the root element and everything before <c>sheetData</c>
        /// (sheet properties, views, column widths), dropping the stale <c>dimension</c> hint.
        /// </summary>
        private void CopyTemplateHeader()
        {
            var r = _templateReader!;
            _part.WriteStartDocument(true);
            XmlCopy.MoveToRoot(r);
            var rootEmpty = r.IsEmptyElement;
            _part.WriteStartElement(r.Prefix, r.LocalName, r.NamespaceURI);
            if (r.MoveToFirstAttribute())
            {
                do
                {
                    if (r.Prefix.Length == 0 && r.LocalName == "xmlns") continue; // Re-declared below.
                    _part.WriteAttributeString(r.Prefix, r.LocalName, r.NamespaceURI, r.Value);
                }
                while (r.MoveToNextAttribute());
                r.MoveToElement();
            }
            // Rows and cells are written without a prefix, so the main namespace must be the default one.
            _part.WriteAttributeString("xmlns", OpenXmlNamespaces.Main);
            if (rootEmpty) throw new System.IO.InvalidDataException($"Template sheet '{Name}' is empty.");
            r.Read();

            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 0))
            {
                if (r.NodeType != XmlNodeType.Element) { XmlCopy.CopyNode(r, _part); r.Read(); continue; }
                if (r.LocalName == "dimension") { r.Skip(); continue; }
                if (r.LocalName == "sheetData")
                {
                    var empty = r.IsEmptyElement;
                    _part.WriteStartElement(r.Prefix, r.LocalName, r.NamespaceURI);
                    r.Read();
                    _templateInSheetData = !empty;
                    if (_templateInSheetData) ParkOnNextTemplateRow();
                    // An edited sheet already holds every original row in its buffer and writes them from
                    // there, so the reader skips the whole sheetData instead of merging row by row.
                    if (_editMode) SkipAllTemplateRows();
                    return;
                }
                XmlCopy.CopySubtree(r, _part);
            }
            // A worksheet without sheetData is malformed; add one so the rows have somewhere to go.
            _part.WriteStartElement("sheetData", OpenXmlNamespaces.Main);
        }

        /// <summary>Moves the template reader to the next row of sheetData, or out of sheetData when there is none.</summary>
        private void ParkOnNextTemplateRow()
        {
            var r = _templateReader!;
            _templateRowAhead = null;
            while (_templateInSheetData)
            {
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "row")
                {
                    var number = TemplateSource.Int(r.GetAttribute("r")) ?? _templateLastRow + 1;
                    // The number indexes per-row bookkeeping further on, so one outside Excel's range must stop here.
                    if (number < 1 || number > CellReference.MaxRows)
                        throw new System.IO.InvalidDataException($"Template sheet '{Name}' has a row numbered {number}, outside Excel's range. The file is damaged.");
                    _templateRowAhead = number;
                    return;
                }
                if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "sheetData")
                {
                    r.Read();
                    _templateInSheetData = false;
                    return;
                }
                if (!r.Read()) { _templateInSheetData = false; return; }
            }
        }

        /// <summary>Skips every remaining template row; afterwards the reader is parked after sheetData.</summary>
        private void SkipAllTemplateRows()
        {
            var r = _templateReader!;
            while (_templateRowAhead.HasValue)
            {
                r.Skip();
                ParkOnNextTemplateRow();
            }
        }

        /// <summary>
        /// Before the caller starts row <paramref name="index"/>: copies template rows above it and drops the
        /// template row with the same number (the caller's row replaces it).
        /// </summary>
        private void MergeTemplateRowsBefore(int index)
        {
            if (_firstWrittenRow == 0) _firstWrittenRow = index;
            if (!_editMode) NoteWrittenRow(index);
            while (_templateRowAhead.HasValue && _templateRowAhead.Value <= index)
            {
                var r = _templateReader!;
                _templateLastRow = _templateRowAhead.Value;
                if (_templateRowAhead.Value < index)
                {
                    // Copied as XML without looking at its cells, so formulas must not treat it as known.
                    RecordUnknownRow(_templateRowAhead.Value);
                    CopyTemplateRow(r);
                }
                else if (SkipTemplateRow(r)) ReplacedTemplateRows++;
                ParkOnNextTemplateRow();
            }
        }

        /// <summary>
        /// Skips the template row the reader is on and reports whether it held any value or formula. Formatted
        /// but empty rows (the styled first data row of a typical template) are expected to be replaced.
        /// </summary>
        private bool SkipTemplateRow(XmlReader r)
        {
            if (r.IsEmptyElement)
            {
                r.Read();
                return false;
            }
            var hasContent = false;
            using (var sub = r.ReadSubtree())
            {
                var column = 0;
                (string Index, int LastRow)? shared = null;
                while (sub.Read())
                {
                    if (sub.NodeType == XmlNodeType.Text && shared is (string, int) formula)
                    {
                        // The cells below that share this formula need it written out, see CopyTemplateRow.
                        var text = sub.Value;
                        _templateSource!.Budget.ChargeText(text);
                        _lostFormulas ??= new Dictionary<string, (string, int, int, int)>(StringComparer.Ordinal);
                        _lostFormulas[formula.Index] = (text, _templateRowAhead!.Value, column, formula.LastRow);
                    }
                    shared = null;
                    if (sub.NodeType != XmlNodeType.Element) continue;
                    if (sub.LocalName == "c") column = ColumnOfTemplateCell(sub, column);
                    else if (sub.LocalName == "v" || sub.LocalName == "f" || sub.LocalName == "is") hasContent = true;
                    if (sub.LocalName == "f" && sub.GetAttribute("t") == "shared" && RangeReference.TryParse(sub.GetAttribute("ref"), out var range)
                        && range.ToRow > _templateRowAhead!.Value) shared = (sub.GetAttribute("si") ?? "", range.ToRow);
                }
            }
            r.Read(); // ReadSubtree leaves the parent on the row's end tag.
            return hasContent;
        }

        private static int ColumnOfTemplateCell(XmlReader r, int previous)
            => RangeReference.TryParse(r.GetAttribute("r"), out var cell) ? cell.FromColumn : previous + 1;

        // Formulas that were filled down from a cell the caller's row replaced: text and cell by shared index, and the last row that uses them.
        private Dictionary<string, (string Text, int Row, int Column, int LastRow)>? _lostFormulas;

        /// <summary>
        /// Copies a template row that is kept. Its cells may share a formula whose text was in a row that is replaced by now;
        /// without the text Excel cannot open the file, so each of them gets the formula written out for its own place.
        /// </summary>
        private void CopyTemplateRow(XmlReader r)
        {
            if (_lostFormulas != null)
            {
                var last = 0;
                foreach (var formula in _lostFormulas.Values) if (formula.LastRow > last) last = formula.LastRow;
                if (last < _templateRowAhead!.Value) _lostFormulas = null;
            }
            if (_lostFormulas == null || r.IsEmptyElement)
            {
                XmlCopy.CopySubtree(r, _part, formula: FollowTemplateFormula);
                return;
            }

            var row = _templateRowAhead!.Value;
            var rowDepth = r.Depth;
            var column = 0;
            XmlCopy.CopyStartElement(r, _part);
            r.Read();
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == rowDepth))
            {
                if (r.NodeType != XmlNodeType.Element || r.LocalName != "c") { XmlCopy.CopySubtree(r, _part, formula: FollowTemplateFormula); continue; }
                column = ColumnOfTemplateCell(r, column);
                if (XmlCopy.CopyStartElement(r, _part)) { r.Read(); continue; }
                r.Read();
                while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == rowDepth + 1))
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "f" && r.GetAttribute("t") == "shared")
                    {
                        var index = r.GetAttribute("si") ?? "";
                        if (r.GetAttribute("ref") != null) _lostFormulas.Remove(index); // The number is used again for another formula.
                        else if (_lostFormulas.TryGetValue(index, out var lost))
                        {
                            var text = FormulaShift.TryShift(lost.Text, row - lost.Row, column - lost.Column)
                                ?? throw new NotSupportedException($"Row {lost.Row} on sheet '{Name}' was replaced, and its cell {CellReference.ToA1(lost.Row, lost.Column)} holds the formula that {CellReference.ToA1(row, column)} was filled down from ({ReadContext.Describe(lost.Text)}). SheetStream cannot work out how it reads there. Write row {row} as well, or enter the formula in the template cell by cell.");
                            _part.WriteStartElement("f", OpenXmlNamespaces.Main);
                            XmlTextUtil.WriteText(_part, FollowTemplateFormula(text));
                            _part.WriteEndElement();
                            r.Skip();
                            continue;
                        }
                    }
                    XmlCopy.CopySubtree(r, _part, formula: FollowTemplateFormula);
                }
                _part.WriteEndElement();
                r.Read();
            }
            _part.WriteEndElement();
            r.Read();
        }

        /// <summary>
        /// After the caller's last row: copies the remaining template rows below it, closes sheetData, then
        /// copies the rest of the template sheet (merges, rules, validations, drawings, tables), extending
        /// filters, conditional formats and validations that cover the first data row down to the last one.
        /// </summary>
        private void FinishTemplateSheet()
        {
            if (_tables.Count + _pictures.Count + _charts.Count + _comments.Count + _validations.Count + _conditionalFormats.Count + _hyperlinks.Count + _merges.Count > 0
                || _protection != null || _autoFilterRelative != null)
                throw new NotSupportedException($"Tables, rules, validations, links, comments, merges and protection cannot be added to sheet '{Name}', because it was opened from an existing file and keeps the ones it has. Add them to the file in Excel first.");

            var r = _templateReader!;
            while (_templateRowAhead.HasValue)
            {
                _templateLastRow = _templateRowAhead.Value;
                if (_templateRowAhead.Value > CurrentRow) CopyTemplateRow(r);
                else r.Skip(); // Unreachable in practice: rows at or above CurrentRow were merged already.
                ParkOnNextTemplateRow();
            }
            _part.WriteEndElement(); // sheetData

            var stretch = Stretch;
            XmlCopy.AttributeRewriter? extend = null;
            Func<string, string>? sqref = null;
            if (stretch != null)
            {
                sqref = text => RangeStretch.Each(text, stretch.Rule);
                extend = (element, attribute, value) =>
                    element == "autoFilter" && attribute == "ref" ? RangeStretch.Each(value, stretch.Table)
                    : (element == "conditionalFormatting" || element == "dataValidation") && attribute == "sqref" ? sqref(value)
                    : value;
            }
            while (!r.EOF && !(r.NodeType == XmlNodeType.EndElement && r.Depth == 0))
            {
                if (r.NodeType == XmlNodeType.Element) XmlCopy.CopySubtree(r, _part, extend, formula: FollowTemplateFormula, sqref: sqref);
                else { XmlCopy.CopyNode(r, _part); r.Read(); }
            }
            _part.WriteEndElement(); // worksheet
            _part.WriteEndDocument();
            _templateReader!.Dispose();
            _templateArchive!.Dispose();
        }
    }
}
