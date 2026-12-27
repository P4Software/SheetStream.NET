using System;
using System.Collections.Generic;
using SheetStream.Internal;
using SheetStream.Reading;
using SheetStream.Styles;

namespace SheetStream
{
    public sealed partial class Worksheet
    {
        private SortedDictionary<int, SortedDictionary<int, BufferedCell>>? _buffer;
        private CellCollection? _cells;
        private bool _streamedRows;

        /// <summary>A cell held in memory until the sheet is saved (random-access mode).</summary>
        internal sealed class BufferedCell
        {
            public object? Value;
            public CellStyle? Style;
            public string? Formula;

            // Edit mode: a cell loaded from the workbook keeps its original XML so it is written back exactly as
            // it was (cached formula results, rich inline text, metadata attributes) unless the caller changes
            // its content. RawInner is null for cells created or changed by the caller.
            public string? RawInner;
            public string? RawType;
            public List<RawAttribute>? RawAttributes;

            /// <summary>The filled-down formula this cell takes part in, either as the cell with its text or as one that points at it.</summary>
            public SharedFormula? Shared;

            /// <summary>The number of that formula in the file, while the cell is being loaded.</summary>
            public string? SharedIndex;

            /// <summary>True for a loaded cell with a formula, also when the text is not known.</summary>
            public bool HasFormula;

            /// <summary>The range an array formula in this cell fills with its results, when that is more than the cell itself.</summary>
            public RangeReference? Results;

            /// <summary>Forgets the original XML because the caller is replacing the cell's content.</summary>
            public void DiscardRaw()
            {
                RawInner = null;
                RawType = null;
                RawAttributes = null;
                Shared = null;
                HasFormula = false;
                Results = null;
            }
        }

        /// <summary>
        /// Random-access cells, EPPlus style: <c>sheet.Cells[3, 2].Value = 42</c>, in any order. Using it puts
        /// the sheet in random-access mode: cells are kept in memory and written in order when the sheet is
        /// saved, so memory grows with the cell count. Use <see cref="Row()"/> streaming for large exports;
        /// a sheet uses one mode or the other. A sheet opened with <c>Worksheets.Edit</c> starts in this mode
        /// with every existing cell loaded.
        /// </summary>
        public CellCollection Cells
        {
            get
            {
                if (_streamedRows)
                    throw new InvalidOperationException($"Worksheet '{Name}' already streams rows through Row(). A sheet uses either Row() streaming or Cells[...] random access, not both.");
                EnsureNotSealed();
                if (_templateSource != null && !_editMode)
                    throw new InvalidOperationException($"Worksheet '{Name}' was opened with Worksheets.Open, which streams whole rows: each row written with Row() replaces the row of the workbook. To read or change single cells, open the sheet with Worksheets.Edit(\"{Name}\") instead.");
                _buffer ??= new SortedDictionary<int, SortedDictionary<int, BufferedCell>>();
                return _cells ??= new CellCollection(this);
            }
        }

        internal BufferedCell GetBufferedCell(int row, int column, bool create)
        {
            EnsureNotSealed();
            if (!_buffer!.TryGetValue(row, out var cols))
            {
                if (!create) return null!;
                cols = new SortedDictionary<int, BufferedCell>();
                _buffer[row] = cols;
            }
            if (!cols.TryGetValue(column, out var cell))
            {
                if (!create) return null!;
                cell = new BufferedCell();
                cols[column] = cell;
                NoteBufferedCell(row, column);
            }
            return cell;
        }

        // The last row and column that hold a cell, kept current as cells are added so that the usual
        // "append below the data" loop (Cells[Dimension.LastRow + 1, 1]) does not walk the whole sheet for
        // every row it adds. Removing a cell may shrink them, which only a recount can tell.
        private bool _dimensionKnown;
        private int _dimensionRow;
        private int _dimensionColumn;

        /// <summary>Records that a cell now exists at this position.</summary>
        internal void NoteBufferedCell(int row, int column)
        {
            if (!_dimensionKnown) return;
            if (row > _dimensionRow) _dimensionRow = row;
            if (column > _dimensionColumn) _dimensionColumn = column;
        }

        /// <summary>
        /// Returns the cell for a content change (value or formula), creating it if needed. A loaded cell drops
        /// its original XML, since the caller's content replaces it. When it holds the text of a formula that was filled
        /// down, the cells that share it get the formula themselves first.
        /// </summary>
        internal BufferedCell GetBufferedCellForContentChange(int row, int column)
        {
            if (_headersSettled) RefuseSettledHeader(row, column);
            if (_resultRanges != null) LeaveResultRange(row, column);
            var cell = GetBufferedCell(row, column, true);
            if (cell.Shared != null && cell.Formula != null) WriteOutSharedFormula(cell.Shared);
            cell.DiscardRaw();
            return cell;
        }

        /// <summary>
        /// Before a cell's content changes: refuses one that only shows part of an array formula's result, because Excel
        /// would put the result back, and empties those cells when the formula itself goes, because nothing fills them any more.
        /// </summary>
        private void LeaveResultRange(int row, int column)
        {
            for (var i = _resultRanges!.Count - 1; i >= 0; i--)
            {
                var (formulaRow, formulaColumn, range) = _resultRanges[i];
                if (row < range.FromRow || row > range.ToRow || column < range.FromColumn || column > range.ToColumn) continue;
                if (row != formulaRow || column != formulaColumn)
                    throw new InvalidOperationException($"Cell {CellReference.ToA1(row, column)} on sheet '{Name}' shows part of the result of the array formula in {CellReference.ToA1(formulaRow, formulaColumn)}, which fills {range}. Excel would overwrite the change. Change {CellReference.ToA1(formulaRow, formulaColumn)} instead; that empties the rest of the range.");
                _resultRanges.RemoveAt(i);
                foreach (var rowPair in _buffer!)
                {
                    if (rowPair.Key < range.FromRow) continue;
                    if (rowPair.Key > range.ToRow) break;
                    foreach (var cellPair in rowPair.Value)
                    {
                        if (cellPair.Key < range.FromColumn || cellPair.Key > range.ToColumn || (rowPair.Key == row && cellPair.Key == column)) continue;
                        cellPair.Value.DiscardRaw();
                        cellPair.Value.Value = null;
                        cellPair.Value.Formula = null;
                    }
                }
            }
        }

        /// <summary>Removes a cell from the buffer entirely (no value, no style, no formula).</summary>
        internal void RemoveBufferedCell(int row, int column)
        {
            EnsureNotSealed();
            if (_buffer == null || !_buffer.TryGetValue(row, out var cols) || !cols.TryGetValue(column, out var cell)) return;
            if (_headersSettled) RefuseSettledHeader(row, column);
            if (_resultRanges != null) LeaveResultRange(row, column);
            if (cell.Shared != null && cell.Formula != null) WriteOutSharedFormula(cell.Shared);
            cols.Remove(column);
            _dimensionKnown = false;
            // Keep the row entry when it carries original row attributes (height, hidden): an empty <row> still
            // needs to be written for them. Otherwise an empty row would only add noise to the file.
            if (cols.Count == 0 && (_rowAttributes == null || !_rowAttributes.ContainsKey(row))) _buffer.Remove(row);
        }

        /// <summary>Snapshot of the buffered cells in row then column order, as handles.</summary>
        internal List<ExcelCell> SnapshotBufferedCells()
        {
            var list = new List<ExcelCell>();
            if (_buffer == null) return list;
            foreach (var rowPair in _buffer)
                foreach (var cellPair in rowPair.Value)
                    list.Add(new ExcelCell(this, rowPair.Key, cellPair.Key));
            return list;
        }

        /// <summary>Last row and column that hold a buffered cell, or (0, 0) when there is none.</summary>
        internal (int LastRow, int LastColumn) BufferDimension()
        {
            if (_buffer == null) return (0, 0);
            if (_dimensionKnown) return (_dimensionRow, _dimensionColumn);
            var lastRow = 0;
            var lastColumn = 0;
            foreach (var rowPair in _buffer)
            {
                if (rowPair.Value.Count == 0) continue;
                lastRow = rowPair.Key;
                foreach (var column in rowPair.Value.Keys)
                    if (column > lastColumn) lastColumn = column;
            }
            _dimensionRow = lastRow;
            _dimensionColumn = lastColumn;
            _dimensionKnown = true;
            return (lastRow, lastColumn);
        }

        /// <summary>Writes the buffered cells through the streaming writer, in row and column order.</summary>
        private void FlushBuffer()
        {
            if (_buffer == null) return;
            foreach (var rowPair in _buffer)
            {
                List<RawAttribute>? rowAttributes = null;
                _rowAttributes?.TryGetValue(rowPair.Key, out rowAttributes);
                var writer = RowCore(rowPair.Key, null, rowAttributes);
                foreach (var cellPair in rowPair.Value)
                {
                    writer.Skip(cellPair.Key - writer.NextColumn);
                    var cell = cellPair.Value;
                    if (cell.RawInner != null)
                    {
                        if (cell.Formula != null) FollowRenamedColumns(cell);
                        writer.WriteRawCell(cell.RawType, cell.RawAttributes, cell.RawInner, cell.Style);
                        RecordLoadedCell(rowPair.Key, cellPair.Key, cell);
                    }
                    else if (cell.Formula != null) WriteBufferedFormula(writer, cell);
                    else if (cell.Value == null && cell.Style != null) writer.WriteEmpty(cell.Style);
                    else WriteBufferedValue(writer, cell);
                }
            }
            _buffer = null;
        }

        /// <summary>
        /// Writes a formula cell; a loaded cell whose style changed still carries its cached result, which is
        /// kept so readers that do not calculate (ExcelReader, viewers) see the same value as before.
        /// </summary>
        private static void WriteBufferedFormula(RowWriter writer, BufferedCell cell)
        {
            switch (cell.Value)
            {
                case double d: writer.WriteFormula(cell.Formula!, d, cell.Style); break;
                case string s: writer.WriteFormula(cell.Formula!, s, cell.Style); break;
                case bool b: writer.WriteFormula(cell.Formula!, b, cell.Style); break;
                default: writer.WriteFormula(cell.Formula!, cell.Style); break;
            }
        }

        /// <summary>Writes a value cell, covering the types a loaded workbook can yield beyond the ordinary ones.</summary>
        private void WriteBufferedValue(RowWriter writer, BufferedCell cell)
        {
            switch (cell.Value)
            {
                case ExcelErrorValue error:
                    writer.WriteErrorValue(error.Code, cell.Style);
                    break;
                default:
                    writer.WriteCell(cell.Value, cell.Style);
                    break;
            }
        }
    }

    /// <summary>Indexer over a sheet's cells for random access. See <see cref="Worksheet.Cells"/>.</summary>
    public sealed class CellCollection
    {
        private readonly Worksheet _sheet;

        internal CellCollection(Worksheet sheet)
        {
            _sheet = sheet;
        }

        /// <summary>The cell at a 1-based row and column.</summary>
        public ExcelCell this[int row, int column]
        {
            get
            {
                if (row < 1 || row > CellReference.MaxRows) throw new ArgumentOutOfRangeException(nameof(row), row, "Row index must be between 1 and 1048576.");
                CellReference.ColumnLetters(column);
                return new ExcelCell(_sheet, row, column);
            }
        }

        /// <summary>The cell at an A1 address such as "B7".</summary>
        public ExcelCell this[string address]
        {
            get
            {
                var (row, column) = RangeReference.ParseCell(address);
                return new ExcelCell(_sheet, row, column);
            }
        }

        /// <summary>
        /// The cells that currently exist on the sheet (loaded from the workbook being edited or set through
        /// this collection), in row then column order. The list is a snapshot, so cells may be changed or
        /// cleared while iterating.
        /// </summary>
        /// <example><code>var lastRow = sheet.Cells.Existing.Select(c => c.Row).DefaultIfEmpty(0).Max();</code></example>
        public IEnumerable<ExcelCell> Existing => _sheet.SnapshotBufferedCells();

        /// <summary>The last row and last column that hold a cell, or (0, 0) on an empty sheet. Handy for appending.</summary>
        /// <example><code>var next = sheet.Cells.Dimension.LastRow + 1;</code></example>
        public (int LastRow, int LastColumn) Dimension => _sheet.BufferDimension();
    }

    /// <summary>One cell in random-access mode.</summary>
    public sealed class ExcelCell
    {
        private readonly Worksheet _sheet;

        internal ExcelCell(Worksheet sheet, int row, int column)
        {
            _sheet = sheet;
            Row = row;
            Column = column;
        }

        /// <summary>1-based row.</summary>
        public int Row { get; }

        /// <summary>1-based column.</summary>
        public int Column { get; }

        /// <summary>A1 address.</summary>
        public string Address => CellReference.ToA1(Row, Column);

        /// <summary>
        /// The value: string, number, bool, DateTime, TimeSpan, RichText[], <see cref="ExcelErrorValue"/> or
        /// null. On an edited workbook, loaded cells report their stored value (a formula cell its cached
        /// result; a number with a date format a <see cref="DateTime"/>). Setting it clears any formula;
        /// setting null empties the cell but keeps its style, see <see cref="Clear"/> to remove it.
        /// </summary>
        public object? Value
        {
            get => _sheet.GetBufferedCell(Row, Column, false)?.Value;
            set
            {
                // Refused here, not when the sheet is sealed: by then the caller is long gone. The cell is left as it was.
                CellText.EnsureFits(value, nameof(value));
                var c = _sheet.GetBufferedCellForContentChange(Row, Column);
                c.Value = value;
                c.Formula = null;
            }
        }

        /// <summary>
        /// The cell style, or null for the default. On an edited workbook, the style index the cell had in the
        /// file, which stays valid in the saved copy. Changing only the style keeps the content as it was.
        /// </summary>
        public CellStyle? Style
        {
            get => _sheet.GetBufferedCell(Row, Column, false)?.Style;
            set
            {
                _sheet.Workbook.Styles.RequireOwn(value, nameof(value));
                _sheet.GetBufferedCell(Row, Column, true).Style = value;
            }
        }

        /// <summary>
        /// A formula such as "SUM(A1:A10)" (leading "=" optional). Setting it clears the value. On an edited
        /// workbook, the formula of the file; a cell whose formula was filled down from another reports it as it reads
        /// in its own place, as Excel shows it. It is null for a cell without a formula, and in the rare case that
        /// the text is not known, see <see cref="HasFormula"/>.
        /// </summary>
        public string? Formula
        {
            get => _sheet.GetBufferedCell(Row, Column, false) is Worksheet.BufferedCell cell ? cell.Formula ?? cell.Shared?.At(Row, Column) : null;
            set
            {
                if (value != null) FormulaText.EnsureWellFormed(value, nameof(value));
                var c = _sheet.GetBufferedCellForContentChange(Row, Column);
                c.Formula = value;
                c.Value = null;
            }
        }

        /// <summary>
        /// True when the cell holds a formula. Ask this before you overwrite numbers in a workbook you did not make:
        /// <see cref="Value"/> of such a cell is only the result Excel stored last.
        /// </summary>
        public bool HasFormula => _sheet.GetBufferedCell(Row, Column, false) is Worksheet.BufferedCell cell && (cell.Formula != null || cell.HasFormula);

        /// <summary>Removes the cell altogether: value, formula and style. Nothing is written for it.</summary>
        public void Clear() => _sheet.RemoveBufferedCell(Row, Column);
    }
}
