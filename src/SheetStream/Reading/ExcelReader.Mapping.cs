using System;
using System.Collections.Generic;
using SheetStream.Internal;

namespace SheetStream.Reading
{
    /// <summary>Reading rows into objects through a compile-time <see cref="ISheetRowMapper{T}"/>.</summary>
    public sealed partial class ExcelReader
    {
        /// <summary>
        /// Maps rows to objects through an explicit <see cref="ISheetRowMapper{T}"/> (for example
        /// <c>Order.SheetMapper</c> generated for a <c>[SheetRow]</c> type). Behaves like
        /// <see cref="Read{T}(string)"/>: the first row that holds a value is the header, headers are matched case-insensitively,
        /// values are converted to the member type and a failed conversion throws a <see cref="FormatException"/>
        /// naming the row and column. No reflection is used, so this overload is safe for trimmed and
        /// Native AOT applications.
        /// </summary>
        public IEnumerable<T> Read<T>(string sheetName, ISheetRowMapper<T> mapper)
        {
            if (mapper == null) throw new ArgumentNullException(nameof(mapper));
            return Read(FindSheet(sheetName), mapper);
        }

        /// <summary>Maps the rows of a sheet by zero-based position through a mapper; see <see cref="Read{T}(string, ISheetRowMapper{T})"/>.</summary>
        public IEnumerable<T> Read<T>(int sheetIndex, ISheetRowMapper<T> mapper)
        {
            if (mapper == null) throw new ArgumentNullException(nameof(mapper));
            if (!mapper.CanRead) throw new NotSupportedException($"The mapper for {typeof(T).Name} cannot create instances (the type has no parameterless constructor, is abstract or has required members), so it can only be used for writing.");
            return ReadMapped(ReadRows(sheetIndex), mapper); // A wrong sheet fails here, not when the first row is asked for.
        }

        private IEnumerable<T> ReadMapped<T>(IEnumerable<ExcelRow> rows, ISheetRowMapper<T> mapper)
        {
            // Sheet column -> mapper column, resolved once from the header row; -1 for columns nobody wants.
            int[]? columns = null;
            foreach (var row in rows)
            {
                if (columns == null)
                {
                    if (IsBlank(row)) continue;
                    columns = BindColumns(mapper, row);
                    continue;
                }

                // Blank rows are skipped, the same rule the reflection reader applies.
                if (MapRow(row, columns, mapper, out var item)) yield return item;
            }
        }

        /// <summary>
        /// Fills a mapper-created <typeparamref name="T"/> from one data row. Returns false for a blank row (no
        /// mapped column has a value). Shared by the sync and async readers.
        /// </summary>
        private bool MapRow<T>(ExcelRow row, int[] columns, ISheetRowMapper<T> mapper, out T item)
        {
            item = mapper.Create();
            var any = false;
            for (var sheetColumn = 0; sheetColumn < columns.Length; sheetColumn++)
            {
                var column = columns[sheetColumn];
                if (column < 0) continue;
                var raw = row[sheetColumn];
                if (raw == null) continue;
                any = true;
                object? converted;
                try { converted = Context.Convert(raw, mapper.MemberType(column)); }
                catch (Exception ex) when (ex is FormatException || ex is InvalidCastException || ex is OverflowException || ex is ArgumentException)
                {
                    throw new FormatException($"Row {row.Index}, column {CellReference.ColumnLetters(sheetColumn + 1)} ('{mapper.Headers[column]}'): cannot convert '{ReadContext.Describe(raw)}' to {TypeName(mapper.MemberType(column))}. {ex.Message}", ex);
                }
                mapper.SetValue(ref item, column, converted);
            }
            return any;
        }

        private static int[] BindColumns<T>(ISheetRowMapper<T> mapper, ExcelRow header)
        {
            var columns = new int[header.Values.Count];
            var bound = new HashSet<int>();
            for (var i = 0; i < columns.Length; i++)
            {
                var text = header.GetString(i)?.Trim();
                columns[i] = string.IsNullOrEmpty(text) ? -1 : mapper.FindColumn(text!);
                if (columns[i] >= 0 && !mapper.CanSet(columns[i])) columns[i] = -1;
                if (columns[i] >= 0 && !bound.Add(columns[i])) columns[i] = -1; // The first of two equal headers counts.
            }
            if (bound.Count == 0) throw NoHeaderMatches(typeof(T), header);
            return columns;
        }
    }
}
