using System;
using System.Collections.Generic;
using SheetStream.Styles;

namespace SheetStream
{
    /// <summary>
    /// Options for <see cref="Worksheet.LoadFromCollection{T}(IEnumerable{T}, LoadOptions?)"/>,
    /// <see cref="Worksheet.LoadFromDataTable"/> and <see cref="Worksheet.LoadFromDataReader"/>.
    /// </summary>
    public sealed class LoadOptions
    {
        /// <summary>Write a header row with the column names. Default true.</summary>
        public bool PrintHeaders { get; set; } = true;

        /// <summary>Style of the header cells, or null.</summary>
        public CellStyle? HeaderStyle { get; set; }

        /// <summary>
        /// First row to write to (1-based), or null for the row after the last one written. It must lie below the rows already
        /// written. In a template, the rows above it stay as they are designed: with a title in row 1 and the
        /// headers in row 4, use <c>StartRow = 5</c> and <c>PrintHeaders = false</c>.
        /// </summary>
        public int? StartRow { get; set; }

        /// <summary>First column to write to (1-based). Default 1.</summary>
        public int StartColumn { get; set; } = 1;

        /// <summary>
        /// Creates an Excel table with this name over the loaded range (header included). Requires
        /// <see cref="PrintHeaders"/>.
        /// </summary>
        public string? TableName { get; set; }

        /// <summary>Table style when <see cref="TableName"/> is set. Default "TableStyleMedium2".</summary>
        public string TableStyle { get; set; } = "TableStyleMedium2";

        /// <summary>Adds AutoFilter drop-downs to the header row (ignored when a table is created, which has its own).</summary>
        public bool AutoFilter { get; set; }

        /// <summary>
        /// Per-column styles, keyed by the header text and ignoring case: the name in <see cref="SheetColumnAttribute"/> or
        /// <c>DisplayName</c>, or the property name when it has neither; the caption of a <c>DataTable</c> column, or its name
        /// when it has none. A key that is no header is ignored, so one set of options can serve several loads.
        /// </summary>
        public IDictionary<string, CellStyle> ColumnStyles { get; } = new Dictionary<string, CellStyle>(StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Controls how a property is exported by <see cref="Worksheet.LoadFromCollection{T}(IEnumerable{T}, LoadOptions?)"/>
    /// and matched by <c>ExcelReader.Read&lt;T&gt;</c>.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
    public sealed class SheetColumnAttribute : Attribute
    {
        /// <summary>Creates the attribute without a header override.</summary>
        public SheetColumnAttribute()
        {
        }

        /// <summary>Creates the attribute with a header text.</summary>
        public SheetColumnAttribute(string name)
        {
            Name = name;
        }

        /// <summary>Header text; defaults to the property name (or its [DisplayName]).</summary>
        public string? Name { get; set; }

        /// <summary>Sort key; columns without an order keep declaration order after the ordered ones.</summary>
        public int Order { get; set; } = int.MaxValue;

        /// <summary>Excel number format for the column, e.g. "#,##0.00".</summary>
        public string? NumberFormat { get; set; }

        /// <summary>Skip this member.</summary>
        public bool Ignore { get; set; }
    }

    /// <summary>The cells a load call wrote, for follow-up formatting such as charts or totals.</summary>
    public readonly struct LoadResult
    {
        private readonly string[]? _headers;

        internal LoadResult(int firstRow, int lastRow, int firstColumn, int lastColumn, int dataRows, string[]? headers = null, ExcelTable? table = null)
        {
            FirstRow = firstRow;
            LastRow = lastRow;
            FirstColumn = firstColumn;
            LastColumn = lastColumn;
            DataRows = dataRows;
            _headers = headers;
            Table = table;
        }

        /// <summary>The Excel table created over the data when <see cref="LoadOptions.TableName"/> was set, otherwise null.</summary>
        public ExcelTable? Table { get; }

        /// <summary>First row written (the header row when headers are printed).</summary>
        public int FirstRow { get; }

        /// <summary>Last row written.</summary>
        public int LastRow { get; }

        /// <summary>First column written.</summary>
        public int FirstColumn { get; }

        /// <summary>Last column written.</summary>
        public int LastColumn { get; }

        /// <summary>Number of data rows (excluding the header).</summary>
        public int DataRows { get; }

        /// <summary>
        /// The column header texts in column order (empty when nothing was loaded). Pass them to
        /// <see cref="Worksheet.AddPivotTable(string, string, string, int, int, IReadOnlyList{string})"/> on a later
        /// sheet: the source rows have already been streamed out, so the pivot cannot read them back.
        /// </summary>
        public IReadOnlyList<string> Headers => _headers ?? Array.Empty<string>();

        /// <summary>The loaded block as an A1 range including the header row, e.g. "A2:F62"; the pivot source range.</summary>
        public string Range => LastColumn < FirstColumn
            ? Internal.CellReference.ToA1(FirstRow, FirstColumn)
            : Internal.CellReference.ToRange(FirstRow, FirstColumn, LastRow < FirstRow ? FirstRow : LastRow, LastColumn);
    }
}
