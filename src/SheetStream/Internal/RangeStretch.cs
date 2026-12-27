using System;
using System.Collections.Generic;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>
    /// Decides how far the ranges of a filled sheet reach once the data is in. A table grows over the rows written through or
    /// directly below its last row; a rule grows when it covers the first or the last row of the data. Decided for each range on
    /// its own, because a report has header fields, lines and totals, and only the lines are the data.
    /// </summary>
    internal sealed class RangeStretch
    {
        private readonly List<(int First, int Last)> _runs;  // Rows written without a gap between them.
        private readonly List<int> _starts;                  // First rows of the data, as far as they are known or can be guessed.
        private readonly List<(RangeReference Range, int Last)> _tables = new List<(RangeReference, int)>(); // Tables that grow, and to which row.

        /// <param name="runs">The blocks of rows written without a gap.</param>
        /// <param name="firstRow">The first data row, when the caller named it.</param>
        /// <param name="loads">First data rows of the collections that were loaded.</param>
        /// <param name="tables">The sheet's tables as they are in the file.</param>
        public RangeStretch(List<(int First, int Last)> runs, int? firstRow, List<int>? loads, List<TemplateTable>? tables)
        {
            _runs = runs;
            if (tables != null)
                foreach (var table in tables)
                {
                    if (table.HasTotals) continue; // The data would run over the totals row.
                    var last = LastRowThrough(table.Range.ToRow);
                    if (last > table.Range.ToRow) _tables.Add((table.Range, last));
                }

            _starts = new List<int>();
            if (firstRow.HasValue) { _starts.Add(firstRow.Value); return; }
            if (loads != null) _starts.AddRange(loads);
            // Nobody said where the data starts. It is the longest block, unless a table or a load in that block tells better.
            var longest = -1;
            for (var i = 0; i < runs.Count; i++)
                if (longest < 0 || runs[i].Last - runs[i].First >= runs[longest].Last - runs[longest].First) longest = i;
            if (longest < 0) return;
            var (first, end) = runs[longest];
            foreach (var start in _starts) if (start >= first && start <= end) return;
            foreach (var (range, _) in _tables) if (range.FromRow >= first && range.FromRow <= end) return;
            _starts.Add(first);
        }

        // The last row of the block that goes through this row or starts right below it; the row itself when there is none.
        private int LastRowThrough(int row)
        {
            foreach (var (first, last) in _runs)
                if (first <= row + 1 && last > row) return last;
            return row;
        }

        private static RangeReference To(RangeReference range, int last)
            => last > range.ToRow ? new RangeReference(range.FromRow, range.FromColumn, last, range.ToColumn) : range;

        /// <summary>For a table, its filter and the print area: they end where the data ends.</summary>
        public RangeReference Table(RangeReference range) => To(range, LastRowThrough(range.ToRow));

        /// <summary>For a validation, a conditional format, a named range or a chart series: only those that belong to the data grow.</summary>
        public RangeReference Rule(RangeReference range)
        {
            foreach (var (table, last) in _tables)
                if (range.FromRow <= table.ToRow && range.ToRow > table.FromRow
                    && (range.ToRow >= table.ToRow || range.FromRow <= table.FromRow + 1)) range = To(range, last);
            foreach (var start in _starts)
            {
                if (range.FromRow > start || range.ToRow < start) continue;
                foreach (var (first, last) in _runs)
                    if (first <= start && last >= start) range = To(range, last);
            }
            return range;
        }

        /// <summary>Applies one of the rules to every range of a list ("C5 E5:F5"); what is no plain range stays as it is.</summary>
        public static string Each(string list, Func<RangeReference, RangeReference> rule)
        {
            var sb = new StringBuilder();
            foreach (var part in list.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (sb.Length > 0) sb.Append(' ');
                sb.Append(RangeReference.TryParse(part, out var range) ? rule(range).ToString() : part);
            }
            return sb.ToString();
        }

        /// <summary>
        /// The same for a reference as names and charts hold it: <c>'My sheet'!$A$1:$B$5</c>, or several with commas. Anything
        /// else (a formula, a name, a relative reference) comes back as it is.
        /// </summary>
        /// <param name="reference">The text of the reference.</param>
        /// <param name="sheets">Finds the stretched ranges of a sheet by its name, or null.</param>
        /// <param name="rule">The rule to apply.</param>
        /// <param name="singleCells">False to leave one cell alone: a name for one cell means that cell.</param>
        public static string References(string reference, Func<string, RangeStretch?> sheets, Func<RangeStretch, RangeReference, RangeReference> rule, bool singleCells)
        {
            StringBuilder? sb = null;
            var start = 0;
            var quoted = false;
            var bang = -1;
            var copied = 0;
            for (var i = 0; i <= reference.Length; i++)
            {
                var c = i < reference.Length ? reference[i] : ',';
                if (c == '\'') quoted = !quoted;
                else if (quoted) { if (i == reference.Length) return reference; }
                else if (c == '!') bang = i;
                else if (c == ',')
                {
                    if (bang < 0) return reference;
                    var sheet = reference.Substring(start, bang - start);
                    if (sheet.Length > 1 && sheet[0] == '\'') sheet = sheet.Substring(1, sheet.Length - 2).Replace("''", "'");
                    var text = reference.Substring(bang + 1, i - bang - 1);
                    if (text.IndexOf('$') != 0 || !RangeReference.TryParse(text, out var range)) return reference;
                    if ((singleCells || text.IndexOf(':') > 0) && sheets(sheet) is RangeStretch stretch)
                    {
                        var grown = rule(stretch, range);
                        if (grown.ToRow != range.ToRow)
                        {
                            (sb ??= new StringBuilder()).Append(reference, copied, bang + 1 - copied).Append(grown.ToAbsolute());
                            copied = i;
                        }
                    }
                    start = i + 1;
                    bang = -1;
                }
            }
            return sb == null ? reference : sb.Append(reference, copied, reference.Length - copied).ToString();
        }
    }
}
