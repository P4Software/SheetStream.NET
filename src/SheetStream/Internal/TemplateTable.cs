using System;
using System.Collections.Generic;
using System.Xml;
using SheetStream.Reading;

namespace SheetStream.Internal
{
    /// <summary>
    /// A table of the workbook being filled or edited. Excel refuses a workbook in which a header cell and the name of its
    /// column differ, so the names have to follow what is written into the header row.
    /// </summary>
    internal sealed class TemplateTable
    {
        private readonly string[] _names;      // As they are in the file.
        private readonly string?[] _written;   // Text written into the header cells, null where the cell was left alone.

        private TemplateTable(string part, string name, RangeReference range, string[] names)
        {
            Part = part;
            Name = name;
            Range = range;
            _names = names;
            _written = new string?[names.Length];
        }

        public string Part { get; }

        /// <summary>The name formulas use for the table.</summary>
        public string Name { get; }

        public RangeReference Range { get; }

        /// <summary>True when the table ends with a totals row.</summary>
        public bool HasTotals { get; private set; }

        /// <summary>True once a column has another name than in the file.</summary>
        public bool Changed { get; private set; }

        /// <summary>The name of a column in the finished workbook.</summary>
        public string NameOf(int index) => _written[index] ?? _names[index];

        /// <summary>Reads the tables of a sheet. Tables without a header row, and damaged ones, are left out: they are copied as they are.</summary>
        public static List<TemplateTable>? Load(TemplateSource template, string sheetPart)
        {
            List<TemplateTable>? tables = null;
            using (var archive = template.OpenArchive())
            {
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var rel in template.ReadRelationships(archive, sheetPart, "/table"))
                {
                    if (!seen.Add(rel.Target)) continue;
                    using (var r = template.OpenXml(archive, rel.Target, held: true))
                        if (r != null && Read(r, rel.Target, template.Budget) is TemplateTable table) (tables ??= new List<TemplateTable>()).Add(table);
                }
            }
            return tables;
        }

        private static TemplateTable? Read(XmlReader r, string part, MemoryBudget budget)
        {
            XmlCopy.MoveToRoot(r);
            var name = r.GetAttribute("displayName") ?? r.GetAttribute("name");
            if (r.LocalName != "table" || string.IsNullOrEmpty(name) || !RangeReference.TryParse(r.GetAttribute("ref"), out var range)) return null;
            if (TemplateSource.Int(r.GetAttribute("headerRowCount") ?? "1") != 1) return null;
            var hasTotals = (TemplateSource.Int(r.GetAttribute("totalsRowCount")) ?? 0) > 0;
            var names = new List<string>();
            while (r.Read())
            {
                if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "tableColumns") break;
                if (r.NodeType != XmlNodeType.Element || r.LocalName != "tableColumn") continue;
                var column = r.GetAttribute("name");
                if (column == null || names.Count == range.ColumnCount) return null;
                column = ExcelReader.Decode(column);
                budget.ChargeText(column);
                names.Add(column);
            }
            return names.Count == range.ColumnCount ? new TemplateTable(part, name!, range, names.ToArray()) { HasTotals = hasTotals } : null;
        }

        /// <summary>Records the text written into a header cell.</summary>
        public void HeaderWritten(int column, string text)
        {
            var i = column - Range.FromColumn;
            if (i >= 0 && i < _written.Length) _written[i] = text;
        }

        /// <summary>Checks the written header once it is complete, and tells <paramref name="columns"/> which columns have a new name.</summary>
        /// <param name="columns">The workbook's record of the columns its formulas use.</param>
        /// <param name="sheet">Name of the table's sheet, for the messages.</param>
        /// <param name="isMissing">Tells whether the header cell at a sheet column was left without text.</param>
        public void Complete(TableColumnUses columns, string sheet, Func<int, bool> isMissing)
        {
            for (var i = 0; i < _names.Length; i++)
            {
                var column = Range.FromColumn + i;
                if (_written[i] == null ? !isMissing(column) : _written[i]!.Length > 0) continue;
                throw new InvalidOperationException($"Cell {CellReference.ToA1(Range.FromRow, column)} on sheet '{sheet}' is the header of column '{_names[i]}' of table '{Name}' and was left without text. Excel cannot open a workbook whose table has an empty header cell. Write the column's name there.");
            }

            for (var i = 0; i < _names.Length; i++)
                if (_written[i] != null && !string.Equals(_written[i], _names[i], StringComparison.Ordinal)) Changed = true;
            if (!Changed) return;

            var unique = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var renames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (var i = 0; i < _names.Length; i++)
            {
                var name = NameOf(i);
                if (_written[i] != null) ExcelTable.EnsureColumnNameFits(Name, name, CellReference.ToA1(Range.FromRow, Range.FromColumn + i));
                if (!unique.Add(name))
                    throw new InvalidOperationException($"Table '{Name}' on sheet '{sheet}' would have two columns named '{name}'. Excel requires unique header names.");
                if (!string.Equals(name, _names[i], StringComparison.OrdinalIgnoreCase)) renames[_names[i]] = name;
            }
            if (renames.Count > 0) columns.Rename(Name, renames, unique);
        }
    }
}
