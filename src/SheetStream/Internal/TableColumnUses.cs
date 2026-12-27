using System;
using System.Collections.Generic;

namespace SheetStream.Internal
{
    /// <summary>
    /// Keeps the formulas of an edited or filled workbook in step with its tables: when a column gets another name, a
    /// formula that still says <c>Stock[Qty]</c> turns into <c>#REF!</c> the moment Excel opens the file. Formulas are
    /// changed as they pass by on their way to the output, as Excel does when a header is edited there. A sheet that was
    /// already written cannot be changed any more, so what its formulas use is remembered and the new name refused.
    /// </summary>
    internal sealed class TableColumnUses
    {
        private readonly MemoryBudget _budget;
        private readonly Dictionary<string, (Dictionary<string, string> Renames, HashSet<string> Names)> _renamed
            = new Dictionary<string, (Dictionary<string, string>, HashSet<string>)>(StringComparer.OrdinalIgnoreCase);

        // Columns used by formulas already written, with the sheet of the first one. Distinct columns, not formulas, so a
        // million rows cost no more than one.
        private readonly Dictionary<string, string> _fromFile = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _fromCaller = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public TableColumnUses(MemoryBudget budget)
        {
            _budget = budget;
        }

        /// <summary>True when a column has a new name, so that formulas may need changing.</summary>
        public bool HasRenames => _renamed.Count > 0;

        /// <summary>Gives columns of a table new names.</summary>
        /// <param name="table">The table's name.</param>
        /// <param name="renames">New names by old name.</param>
        /// <param name="names">All column names the table ends up with.</param>
        public void Rename(string table, Dictionary<string, string> renames, HashSet<string> names)
        {
            foreach (var rename in renames)
            {
                var key = Key(table, rename.Key);
                // A formula of the caller may already use the new names: where columns trade names, the old one still exists.
                if (_fromFile.TryGetValue(key, out var sheet) || (!names.Contains(rename.Key) && _fromCaller.TryGetValue(key, out sheet)))
                    throw new InvalidOperationException($"Column '{rename.Key}' of table '{table}' cannot be renamed to '{rename.Value}': a formula on sheet '{sheet}' uses {table}[{rename.Key}] and is already written, so it would show #REF!. Open the table's sheet with Worksheets.Edit before the sheets whose formulas use it, or keep the header as it is.");
            }
            _renamed[table] = (renames, names);
        }

        /// <summary>The formula to write for one that comes from the file.</summary>
        public string Follow(string formula, string sheet)
            => FormulaText.MapColumns(formula, (table, column) =>
            {
                if (_renamed.TryGetValue(table, out var t) && t.Renames.TryGetValue(column, out var name)) return name;
                Remember(_fromFile, table, column, sheet);
                return null;
            });

        /// <summary>The formula to write for one the caller wrote, which may use old names as well as new ones.</summary>
        public string FollowCaller(string formula, string sheet)
            => FormulaText.MapColumns(formula, (table, column) =>
            {
                if (_renamed.TryGetValue(table, out var t) && !t.Names.Contains(column) && t.Renames.TryGetValue(column, out var name)) return name;
                Remember(_fromCaller, table, column, sheet);
                return null;
            });

        private void Remember(Dictionary<string, string> uses, string table, string column, string sheet)
        {
            var key = Key(table, column);
            if (uses.ContainsKey(key)) return;
            _budget.Charge(2L * key.Length + 96);
            uses[key] = sheet;
        }

        private static string Key(string table, string column) => table + "[" + column;
    }
}
