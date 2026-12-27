using System;
using System.Collections.Generic;
using System.Globalization;
using System.Xml;
using SheetStream.Internal;

namespace SheetStream
{
    /// <summary>
    /// An Excel table (ListObject): a named, styled range with filter buttons and banded rows that formulas
    /// can address by name (<c>Sales[Revenue]</c>). Create with <see cref="Worksheet.AddTable(string, string, System.Collections.Generic.IReadOnlyList{string})"/>.
    /// </summary>
    /// <remarks>
    /// Excel requires each table column name to equal the text of its header cell. SheetStream captures that
    /// text while the header row is written, so add the table before writing its header row, or pass the
    /// column names explicitly. Header cells are always text: a number, date or boolean written in the header row is
    /// stored as the text it shows, which is what Excel does when a range becomes a table.
    /// </remarks>
    public sealed class ExcelTable
    {
        private readonly string?[] _columnNames;

        internal ExcelTable(Worksheet sheet, int id, string name, RangeReference range, IReadOnlyList<string>? columnNames)
        {
            Sheet = sheet;
            Id = id;
            Name = name;
            Range = range;
            _columnNames = new string?[range.ColumnCount];
            if (columnNames != null)
            {
                if (columnNames.Count != range.ColumnCount)
                    throw new ArgumentException($"Table '{name}' spans {range.ColumnCount} columns but {columnNames.Count} column names were given.", nameof(columnNames));
                for (var i = 0; i < columnNames.Count; i++) _columnNames[i] = columnNames[i];
            }
        }

        internal Worksheet Sheet { get; }

        /// <summary>Workbook-wide table id (also the part number).</summary>
        internal int Id { get; }

        internal RangeReference Range { get; }

        /// <summary>Table name used in structured references, e.g. <c>Sales</c>.</summary>
        public string Name { get; }

        private string _styleName = "TableStyleMedium2";

        /// <summary>Built-in table style, e.g. "TableStyleMedium2" (default), "TableStyleLight9", "TableStyleDark1"; null or empty for no style.</summary>
        public string StyleName
        {
            get => _styleName;
            set { Sheet.EnsureWritable(); _styleName = value; }
        }

        private bool _showRowStripes = true;

        /// <summary>Alternate row shading. Default true.</summary>
        public bool ShowRowStripes
        {
            get => _showRowStripes;
            set { Sheet.EnsureWritable(); _showRowStripes = value; }
        }

        private bool _showColumnStripes;

        /// <summary>Alternate column shading.</summary>
        public bool ShowColumnStripes
        {
            get => _showColumnStripes;
            set { Sheet.EnsureWritable(); _showColumnStripes = value; }
        }

        private bool _showFirstColumn;

        /// <summary>Emphasise the first column.</summary>
        public bool ShowFirstColumn
        {
            get => _showFirstColumn;
            set { Sheet.EnsureWritable(); _showFirstColumn = value; }
        }

        private bool _showLastColumn;

        /// <summary>Emphasise the last column.</summary>
        public bool ShowLastColumn
        {
            get => _showLastColumn;
            set { Sheet.EnsureWritable(); _showLastColumn = value; }
        }

        private bool _showFilterButtons = true;

        /// <summary>Show the filter drop-downs in the header. Default true.</summary>
        public bool ShowFilterButtons
        {
            get => _showFilterButtons;
            set { Sheet.EnsureWritable(); _showFilterButtons = value; }
        }

        /// <summary>The name of the column at a sheet column of the table, or null while it is not known.</summary>
        internal string? NameAt(int column) => _columnNames[column - Range.FromColumn];

        /// <summary>
        /// The column names once every header is known (given explicitly or captured from the header row), or
        /// <c>null</c> while some are still missing. Pivot tables read their source field names from here.
        /// </summary>
        internal IReadOnlyList<string>? ColumnNames
        {
            get
            {
                var names = new string[_columnNames.Length];
                for (var i = 0; i < names.Length; i++)
                {
                    if (_columnNames[i] == null) return null;
                    names[i] = _columnNames[i]!;
                }
                return names;
            }
        }

        // What the header cells hold, as far as it was seen, to compare with names given to AddTable.
        private string?[]? _headerCells;

        /// <summary>True when the header row was still to be written when the table was added, so every header cell must have been seen.</summary>
        internal bool HeaderStillToCome { get; set; }

        /// <summary>Excel cannot open a workbook with a longer column name.</summary>
        internal static void EnsureColumnNameFits(string table, string name, string cell)
        {
            if (name.Length > 255)
                throw new InvalidOperationException($"The header in {cell} is the name of a column of table '{table}' and has {name.Length} characters. Excel allows 255.");
        }

        /// <summary>Records the text written into a header cell of this table.</summary>
        internal void CaptureHeader(int column, string text)
        {
            var i = column - Range.FromColumn;
            if (i < 0 || i >= _columnNames.Length) return;
            (_headerCells ??= new string?[_columnNames.Length])[i] = text;
            if (_columnNames[i] == null) _columnNames[i] = text;
        }

        /// <summary>Writes <c>xl/tables/tableN.xml</c>. CT_Table order: autoFilter, tableColumns, tableStyleInfo.</summary>
        internal void WriteTo(XmlWriter w)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < _columnNames.Length; i++)
            {
                var n = _columnNames[i];
                var cell = CellReference.ToA1(Range.FromRow, Range.FromColumn + i);
                if (string.IsNullOrEmpty(n))
                    throw new InvalidOperationException($"Table '{Name}' has no header text for column {cell}. Write a header cell there (after adding the table) or pass column names to AddTable.");
                var written = _headerCells?[i];
                if (written == null ? HeaderStillToCome : !string.Equals(written, n, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException($"Column '{n}' of table '{Name}' has {(written == null ? "no text" : $"the text '{written}'")} in its header cell {cell}. Excel cannot open a workbook unless the cell holds the column's name. Write that name in the header row, or do not pass columnNames, so that the names are taken from the cells.");
                EnsureColumnNameFits(Name, n!, cell);
                if (!seen.Add(n!))
                    throw new InvalidOperationException($"Table '{Name}' has two columns named '{n}'. Excel requires unique header names.");
            }

            w.WriteStartDocument(true);
            w.WriteStartElement("table", OpenXmlNamespaces.Main);
            w.WriteAttributeString("id", Id.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("name", Name);
            w.WriteAttributeString("displayName", Name);
            w.WriteAttributeString("ref", Range.ToString());
            w.WriteAttributeString("totalsRowShown", "0");

            if (ShowFilterButtons)
            {
                w.WriteStartElement("autoFilter");
                w.WriteAttributeString("ref", Range.ToString());
                w.WriteEndElement();
            }

            w.WriteStartElement("tableColumns");
            w.WriteAttributeString("count", _columnNames.Length.ToString(CultureInfo.InvariantCulture));
            for (var i = 0; i < _columnNames.Length; i++)
            {
                w.WriteStartElement("tableColumn");
                w.WriteAttributeString("id", (i + 1).ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("name", XmlTextUtil.Sanitize(_columnNames[i]!));
                w.WriteEndElement();
            }
            w.WriteEndElement();

            w.WriteStartElement("tableStyleInfo");
            if (!string.IsNullOrEmpty(StyleName)) w.WriteAttributeString("name", StyleName);
            w.WriteAttributeString("showFirstColumn", ShowFirstColumn ? "1" : "0");
            w.WriteAttributeString("showLastColumn", ShowLastColumn ? "1" : "0");
            w.WriteAttributeString("showRowStripes", ShowRowStripes ? "1" : "0");
            w.WriteAttributeString("showColumnStripes", ShowColumnStripes ? "1" : "0");
            w.WriteEndElement();

            w.WriteEndElement();
            w.WriteEndDocument();
        }

        /// <summary>
        /// Validates the name of a table or a defined name (<paramref name="kind"/> says which in the message): starts with a letter, underscore or backslash; letters, digits, underscores
        /// and periods only; and does not look like a cell reference (Excel would confuse "AB12" or "R1C1").
        /// </summary>
        internal static void ValidateName(string name, string kind)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException($"{kind} cannot be empty.", nameof(name));
            if (name.Length > 255) throw new ArgumentException($"{kind} '{name}' is longer than 255 characters.", nameof(name));
            var first = name[0];
            if (!(char.IsLetter(first) || first == '_' || first == '\\'))
                throw new ArgumentException($"{kind} '{name}' must start with a letter, underscore or backslash.", nameof(name));
            foreach (var c in name)
                if (!(char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\'))
                    throw new ArgumentException($"{kind} '{name}' may only contain letters, digits, underscores and periods (no spaces).", nameof(name));
            if (string.Equals(name, "TRUE", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "FALSE", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException($"{kind} '{name}' is a value in formulas, which Excel does not allow as a name.", nameof(name));
            if (LooksLikeCellReference(name))
                throw new ArgumentException($"{kind} '{name}' looks like a cell reference, which Excel does not allow.", nameof(name));
        }

        private static bool LooksLikeCellReference(string name)
        {
            try
            {
                RangeReference.ParseCell(name);
                return true;
            }
            catch (ArgumentException)
            {
            }
            // R1C1 style. Excel reads R1Data as row 1 followed by something it does not know, and refuses the workbook; a
            // number that is no row or column (R0, C16385x), or a full stop after it (R1.a), makes it an ordinary name.
            if (string.Equals(name, "R", StringComparison.OrdinalIgnoreCase) || string.Equals(name, "C", StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, "RC", StringComparison.OrdinalIgnoreCase)) return true;
            var first = char.ToUpperInvariant(name[0]);
            if (first == 'C') return StartsWithIndex(name, 1, CellReference.MaxColumns);
            if (first != 'R') return false;
            return StartsWithIndex(name, 1, CellReference.MaxRows)
                || (name.Length > 2 && char.ToUpperInvariant(name[1]) == 'C' && StartsWithIndex(name, 2, CellReference.MaxColumns));
        }

        /// <summary>True when a row or column number stands at <paramref name="start"/>, alone or with more of a word after it.</summary>
        private static bool StartsWithIndex(string name, int start, int max)
        {
            var i = start;
            long number = 0;
            for (; i < name.Length && name[i] >= '0' && name[i] <= '9' && number <= max; i++) number = number * 10 + (name[i] - '0');
            if (i == start || number < 1 || number > max) return false;
            return i == name.Length || (name[i] != '.' && name[i] != '\\');
        }
    }
}
