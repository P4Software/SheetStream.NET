using System;
using System.Collections.Generic;

namespace SheetStream.Internal
{
    /// <summary>What a recorded cell holds, as far as the formula evaluator is concerned.</summary>
    internal enum FormulaCellState
    {
        /// <summary>Nothing was written to the cell (or only a style).</summary>
        Empty,

        /// <summary>A number, date, time span or a formula whose numeric result is known.</summary>
        Number,

        /// <summary>Text, a boolean or a formula with a text/boolean result: present but not a number.</summary>
        Text,

        /// <summary>An error value, which SUM, AVERAGE, MIN and MAX pass on instead of skipping.</summary>
        Error,

        /// <summary>Content whose value is not known (a formula without a cached result, a template cell).</summary>
        Unknown,
    }

    /// <summary>
    /// Compact record of the values written to a worksheet so far, kept only when the sheet caches formula
    /// results. Each column is a set of fixed-size pages of <c>double</c> allocated on demand, so a numeric
    /// cell in a dense export costs 8 bytes, while a single cell at row 1,000,000 costs one page (8 KB)
    /// rather than an 8 MB array. That bound matters in edit mode, where the rows come from a file the
    /// application did not write. The non-numeric states are stored in the same slot as NaN values
    /// with distinct payloads, which is why no second array is needed: a real NaN is never recorded because
    /// the writer turns NaN and infinities into <c>#NUM!</c> error cells.
    /// </summary>
    internal sealed class FormulaValueStore
    {
        // NaN payloads for the non-numeric states. Compared by bit pattern since NaN != NaN.
        private const long EmptyBits = unchecked((long)0x7FF8000000000001UL);
        private const long TextBits = unchecked((long)0x7FF8000000000002UL);
        private const long UnknownBits = unchecked((long)0x7FF8000000000003UL);
        private const long ErrorBits = unchecked((long)0x7FF8000000000004UL);
        private static readonly double EmptyValue = BitConverter.Int64BitsToDouble(EmptyBits);
        private static readonly double TextValue = BitConverter.Int64BitsToDouble(TextBits);
        private static readonly double UnknownValue = BitConverter.Int64BitsToDouble(UnknownBits);
        private static readonly double ErrorValue = BitConverter.Int64BitsToDouble(ErrorBits);

        // 1,024 rows per page: 8 KB, small enough that a stray far-away cell is cheap and large enough that a
        // dense column of a million rows needs only ~1,000 page references.
        private const int PageShift = 10;
        private const int PageSize = 1 << PageShift;
        private const int PageMask = PageSize - 1;

        // Column -> pages of that column -> values. Both outer levels grow by doubling, capped at the sheet limits.
        private double[]?[]?[] _columns = new double[]?[]?[32];

        // Rows whose content came from somewhere the writer did not see (copied template rows). A bit per row.
        private ulong[] _unknownRows = new ulong[0];

        /// <summary>
        /// Most memory the store will take, in bytes: enough for about 32 million numeric cells written
        /// densely. Past it the store gives up, see <see cref="_exhausted"/>.
        /// </summary>
        internal const long MaxBytes = 256L * 1024 * 1024;

        private long _bytes;

        // Set when the ceiling was reached. A page costs 8 KB whether it holds one value or a thousand, so
        // cells scattered one per page (which only a sheet loaded from a file can do in bulk) cost a thousand
        // times what dense ones do. From then on nothing more is recorded and every cell reads as unknown,
        // which makes formulas go uncached: no value rather than a wrong one, and no more memory.
        private bool _exhausted;

        private double _discard;   // Where writes go once the store is exhausted.

        /// <summary>Records a numeric value (numbers, dates and durations as serials, cached formula results).</summary>
        public void SetNumber(int row, int column, double value) => Slot(row, column) = value;

        /// <summary>Records that the cell holds something that is not a number (text, boolean).</summary>
        public void SetText(int row, int column) => Slot(row, column) = TextValue;

        /// <summary>Records an error value.</summary>
        public void SetError(int row, int column) => Slot(row, column) = ErrorValue;

        /// <summary>Records that the cell has content whose value cannot be known here.</summary>
        public void SetUnknown(int row, int column) => Slot(row, column) = UnknownValue;

        /// <summary>Returns the state of a cell and, for <see cref="FormulaCellState.Number"/>, its value.</summary>
        public FormulaCellState Get(int row, int column, out double value)
        {
            value = 0;
            if (_exhausted || IsRowUnknown(row)) return FormulaCellState.Unknown;
            if (column >= _columns.Length) return FormulaCellState.Empty;
            var pages = _columns[column];
            var pageIndex = row >> PageShift;
            if (pages == null || pageIndex >= pages.Length) return FormulaCellState.Empty;
            var page = pages[pageIndex];
            if (page == null) return FormulaCellState.Empty;
            var v = page[row & PageMask];
            if (!double.IsNaN(v))
            {
                value = v;
                return FormulaCellState.Number;
            }
            var bits = BitConverter.DoubleToInt64Bits(v);
            return bits == TextBits ? FormulaCellState.Text : bits == UnknownBits ? FormulaCellState.Unknown : bits == ErrorBits ? FormulaCellState.Error : FormulaCellState.Empty;
        }

        /// <summary>The last column anything was recorded in, or one beyond it: everything to the right is empty.</summary>
        public int LastColumn => _exhausted ? CellReference.MaxColumns : _columns.Length - 1;

        /// <summary>
        /// The totals of a range from its first row down, kept so that a longer range with the same start only adds its new
        /// rows. A running total, <c>SUM(A$1:A500)</c> on row 500, would otherwise read the whole column again on every row.
        /// </summary>
        internal struct RangeTotals
        {
            public int ToRow;
            public double Sum, Min, Max;
            public int Numbers, Others, Errors;
        }

        private const int MaxTotals = 1024;
        private readonly Dictionary<(int Row, int From, int To), RangeTotals> _totals = new Dictionary<(int, int, int), RangeTotals>();

        /// <summary>
        /// Cells that may still be read to work out results: about five seconds of it. A sheet can hold a million formulas that
        /// each read a million cells. When it is used up the formulas are written without a result, and Excel calculates them.
        /// </summary>
        private long _reads = 1_000_000_000;

        /// <summary>
        /// Adds a range of cells that were all written already to <paramref name="sum"/>. Excel adds the cells of all arguments one by
        /// one, so the second range has to continue from the sum of the first for the last digit to agree. False when one of them has an unknown value or the sheet has used
        /// up its reads.
        /// </summary>
        public bool TryTotal(in RangeReference range, double sum, out RangeTotals totals)
        {
            var key = (range.FromRow, range.FromColumn, range.ToColumn);
            if (_exhausted) { totals = default; return false; }
            totals = default;
            if (sum != 0 || !_totals.TryGetValue(key, out totals) || totals.ToRow > range.ToRow)
                totals = new RangeTotals { Sum = sum, ToRow = range.FromRow - 1, Min = double.MaxValue, Max = double.MinValue };
            var lastColumn = Math.Min(range.ToColumn, LastColumn);
            for (var r = totals.ToRow + 1; r <= range.ToRow; r++)
            {
                if ((_reads -= Math.Max(1, lastColumn - range.FromColumn + 1)) < 0 || IsRowUnknown(r)) return false;
                for (var c = range.FromColumn; c <= lastColumn; c++)
                {
                    switch (Get(r, c, out var v))
                    {
                        case FormulaCellState.Unknown: return false;
                        case FormulaCellState.Empty: break;
                        case FormulaCellState.Text: totals.Others++; break;
                        case FormulaCellState.Error: totals.Errors++; break;
                        default:
                            totals.Numbers++;
                            totals.Sum += v;
                            if (v < totals.Min) totals.Min = v;
                            if (v > totals.Max) totals.Max = v;
                            break;
                    }
                }
            }
            if (sum != 0) return true;
            totals.ToRow = range.ToRow;
            if (_totals.Count >= MaxTotals && !_totals.ContainsKey(key)) _totals.Clear();
            _totals[key] = totals;
            return true;
        }

        /// <summary>Marks a whole row as opaque: a template row copied as XML, whose cells were never seen.</summary>
        public void MarkRowUnknown(int row)
        {
            var word = row >> 6;
            if (word >= _unknownRows.Length)
            {
                var grown = new ulong[Math.Max(word + 1, _unknownRows.Length * 2)];
                Array.Copy(_unknownRows, grown, _unknownRows.Length);
                _unknownRows = grown;
            }
            _unknownRows[word] |= 1UL << (row & 63);
        }

        /// <summary>True when <see cref="MarkRowUnknown"/> was called for the row.</summary>
        public bool IsRowUnknown(int row)
        {
            var word = row >> 6;
            return word < _unknownRows.Length && (_unknownRows[word] & (1UL << (row & 63))) != 0;
        }

        /// <summary>Counts an allocation against <see cref="MaxBytes"/>; false, and the store is given up, when it does not fit.</summary>
        private bool Take(long bytes)
        {
            _bytes += bytes;
            if (_bytes <= MaxBytes) return true;
            _exhausted = true;
            _columns = new double[]?[]?[0]; // Let go of what was collected; none of it will be read again.
            return false;
        }

        /// <summary>Returns the slot for a cell, growing the column list, the column's page list and the page as needed.</summary>
        private ref double Slot(int row, int column)
        {
            if (_exhausted) return ref _discard;
            if (column >= _columns.Length)
            {
                var grown = new double[]?[]?[Math.Min(CellReference.MaxColumns + 1, Math.Max(column + 1, _columns.Length * 2))];
                Array.Copy(_columns, grown, _columns.Length);
                _columns = grown;
            }

            var pages = _columns[column];
            var pageIndex = row >> PageShift;
            if (pages == null || pageIndex >= pages.Length)
            {
                var oldLength = pages?.Length ?? 0;
                var grown = new double[]?[Math.Min((CellReference.MaxRows >> PageShift) + 1, Math.Max(pageIndex + 1, Math.Max(oldLength * 2, 4)))];
                if (!Take(8L * grown.Length)) return ref _discard;
                if (pages != null) Array.Copy(pages, grown, oldLength);
                _columns[column] = pages = grown;
            }

            var page = pages[pageIndex];
            if (page == null)
            {
                if (!Take(8L * PageSize)) return ref _discard;
                // A fresh page is filled with the Empty sentinel because a default 0.0 would read as a legitimate number.
                page = new double[PageSize];
                for (var i = 0; i < page.Length; i++) page[i] = EmptyValue;
                pages[pageIndex] = page;
            }
            return ref page[row & PageMask];
        }
    }
}
