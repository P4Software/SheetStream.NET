using System;
using System.Collections;
using System.Collections.Generic;

namespace SheetStream.Reading
{
    /// <summary>
    /// Collects the cells of the row being read. A row is handed out as an array up to its last cell, except when it is
    /// wide and nearly empty: a sheet with one cell per row in column XFD would otherwise cost an array of 16,384 entries for
    /// every forty bytes of file.
    /// </summary>
    internal sealed class RowBuffer
    {
        /// <summary>Up to this width an array is always the cheaper form.</summary>
        private const int AlwaysDense = 64;

        private readonly List<int> _columns = new List<int>();
        private readonly List<object?> _values = new List<object?>();
        private bool _ordered = true;

        public void Clear()
        {
            _columns.Clear();
            _values.Clear();
            _ordered = true;
        }

        /// <summary>Adds a cell at a zero-based column. A second cell at one column replaces the first.</summary>
        public void Add(int column, object value)
        {
            if (_columns.Count > 0 && column <= _columns[_columns.Count - 1]) _ordered = false;
            _columns.Add(column);
            _values.Add(value);
        }

        public IReadOnlyList<object?> ToRow()
        {
            if (_columns.Count == 0) return Array.Empty<object?>();
            if (!_ordered) Sort();
            var width = _columns[_columns.Count - 1] + 1;
            if (width == _columns.Count) return _values.ToArray();
            if (width > AlwaysDense && _columns.Count < width / 8) return new SparseRow(_columns.ToArray(), _values.ToArray(), width);
            var row = new object?[width];
            for (var i = 0; i < _columns.Count; i++) row[_columns[i]] = _values[i];
            return row;
        }

        private void Sort()
        {
            var sorted = new SortedDictionary<int, object?>();
            for (var i = 0; i < _columns.Count; i++) sorted[_columns[i]] = _values[i];
            Clear();
            foreach (var pair in sorted)
            {
                _columns.Add(pair.Key);
                _values.Add(pair.Value);
            }
        }

        private sealed class SparseRow : IReadOnlyList<object?>
        {
            private readonly int[] _columns;
            private readonly object?[] _values;

            public SparseRow(int[] columns, object?[] values, int count)
            {
                _columns = columns;
                _values = values;
                Count = count;
            }

            public int Count { get; }

            public object? this[int index]
            {
                get
                {
                    if (index < 0 || index >= Count) throw new ArgumentOutOfRangeException(nameof(index));
                    var at = Array.BinarySearch(_columns, index);
                    return at < 0 ? null : _values[at];
                }
            }

            public IEnumerator<object?> GetEnumerator()
            {
                var next = 0;
                for (var i = 0; i < Count; i++)
                    yield return next < _columns.Length && _columns[next] == i ? _values[next++] : null;
            }

            IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        }
    }
}
