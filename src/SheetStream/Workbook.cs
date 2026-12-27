using System;
using System.Collections.Generic;
using SheetStream.Internal;
using SheetStream.Styles;

namespace SheetStream
{
    /// <summary>
    /// The logical workbook: a collection of worksheets plus the style sheet, shared string table, defined
    /// names and document properties they share. There is exactly one workbook per <see cref="ExcelPackage"/>.
    /// </summary>
    public sealed class Workbook
    {
        private readonly HashSet<string> _tableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _pivotTableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        internal Workbook(ExcelPackage package)
        {
            Package = package;
            Styles = new StyleSheet();
            SharedStrings = new SharedStringTable(package.Options.MaxSharedStringChars);
            Worksheets = new WorksheetCollection(this);
            DefinedNames = new DefinedNameCollection(this);
            Properties = new WorkbookProperties(this);
        }

        /// <summary>The package this workbook is written into.</summary>
        public ExcelPackage Package { get; }

        /// <summary>The worksheets, in the order they appear in Excel's tab strip.</summary>
        public WorksheetCollection Worksheets { get; }

        /// <summary>Registry of cell styles. Create styles here and pass them to the cell-writing methods.</summary>
        public StyleSheet Styles { get; }

        /// <summary>The shared string table used by every sheet. Exposed for diagnostics (counts).</summary>
        public SharedStringTable SharedStrings { get; }

        /// <summary>Named ranges and named formulas.</summary>
        public DefinedNameCollection DefinedNames { get; }

        /// <summary>Document properties (title, author, company...).</summary>
        public WorkbookProperties Properties { get; }

        /// <summary>True once any sheet has written a formula; the package then asks Excel to recalculate on open.</summary>
        internal bool HasFormulas { get; set; }

        /// <summary>The template being filled, or null for a workbook written from scratch.</summary>
        internal TemplateSource? Template { get; private set; }

        /// <summary>
        /// How text cells are stored in this workbook, from <see cref="PackageOptions.StringStorage"/> and
        /// <see cref="PackageOptions.UseSharedStrings"/>. A template without a shared strings part always gets inline
        /// strings, which avoids adding a part, a relationship and a content type to someone else's file.
        /// </summary>
        internal StringStorage StringStorage =>
            !Package.Options.UseSharedStrings || (Template != null && Template.SharedStringsPart == null)
                ? StringStorage.Inline
                : Package.Options.StringStorage;

        /// <summary>The table columns that formulas use, in a workbook being filled or edited; null in a new one.</summary>
        internal TableColumnUses? TemplateColumns { get; private set; }

        /// <summary>Puts the workbook in template mode: styles and shared strings continue the template's numbering.</summary>
        internal void AttachTemplate(TemplateSource template)
        {
            Template = template;
            TemplateColumns = new TableColumnUses(template.Budget);
            template.ReadFailed = Package.MarkFailed;
            SharedStrings.AttachTemplate(template.SharedStringCount, template.PlainSharedStrings);
            using (var archive = template.OpenArchive())
            using (var r = template.OpenStyles(archive, held: true))
                Styles.AttachTemplate(r, template.Budget);
        }

        /// <summary>
        /// Names of the worksheets in tab order. For a workbook opened with <c>ExcelPackage.Edit</c> or <c>OpenTemplate</c> these are
        /// the sheets of the file, opened or not (chart sheets are left out, since they have no cells); otherwise the sheets added so far.
        /// </summary>
        /// <example><code>foreach (var name in package.Workbook.SheetNames) package.Workbook.Worksheets.Edit(name);</code></example>
        public IReadOnlyList<string> SheetNames
        {
            get
            {
                var names = new List<string>();
                if (Template != null) foreach (var sheet in Template.Sheets) names.Add(sheet.Name);
                else foreach (var sheet in Worksheets) names.Add(sheet.Name);
                return names;
            }
        }

        /// <summary>Workbook protection verifier (hash, salt) and flags, or null when unprotected.</summary>
        internal (string? Hash, string? Salt, bool Structure, bool Windows)? Protection { get; private set; }

        // Workbook-wide part counters: table ids, drawing / chart / comment / image part numbers.
        internal int TableCount { get; set; }
        internal int DrawingCount { get; set; }
        internal int ChartCount { get; set; }
        internal int CommentsCount { get; set; }
        internal int ImageCount { get; set; }

        /// <summary>The media parts written so far by the hash of their content: an image used many times is stored once.</summary>
        internal Dictionary<string, string> MediaParts { get; } = new Dictionary<string, string>(StringComparer.Ordinal);
        internal int PivotTableCount { get; set; }

        /// <summary>
        /// Part numbers of the pivot caches written so far. Each pivot table owns one cache, and the part
        /// number doubles as the <c>cacheId</c> that links <c>workbook.xml</c> to the pivot table definition.
        /// The workbook part is written last, so the list is complete by then.
        /// </summary>
        internal List<int> PivotCaches { get; } = new List<int>();

        /// <summary>
        /// Protects the workbook structure so sheets cannot be added, deleted, renamed, moved, hidden or
        /// unhidden without the password. Cell editing is controlled per sheet with <see cref="Worksheet.Protect"/>.
        /// </summary>
        public void Protect(string? password = null, bool lockStructure = true, bool lockWindows = false)
        {
            EnsureNotTemplate("Workbook protection");
            string? hash = null, salt = null;
            if (!string.IsNullOrEmpty(password)) (hash, salt) = PasswordHasher.Hash(password!);
            Protection = (hash, salt, lockStructure, lockWindows);
        }

        /// <summary>Checks a new table's name, enforcing Excel's workbook-wide uniqueness (case-insensitive).</summary>
        internal void EnsureTableNameFree(string name)
        {
            ExcelTable.ValidateName(name, "Table name");
            // Excel opens a workbook in which this is a defined name, but not one in which it is a table.
            if (string.Equals(name, "_xlnm", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException($"Table name '{name}' is reserved by Excel.", nameof(name));
            if (_tableNames.Contains(name)) throw new ArgumentException($"A table named '{name}' already exists in this workbook.", nameof(name));
            foreach (var dn in DefinedNames)
                if (string.Equals(dn.Name, name, StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException($"'{name}' is already used as a defined name.", nameof(name));
        }

        /// <summary>Takes a name that <see cref="EnsureTableNameFree"/> accepted.</summary>
        internal void ReserveTableName(string name) => _tableNames.Add(name);

        internal bool HasTable(string name) => _tableNames.Contains(name);

        /// <summary>Throws when the workbook is a filled template or an edited file, which keeps what is not a cell as it is.</summary>
        internal void EnsureNotTemplate(string what)
        {
            if (Template != null)
                throw new NotSupportedException($"{what} cannot be set here: a workbook that is edited or filled from a template keeps those it has. Change them in Excel, in the workbook you open.");
        }

        /// <summary>Reserves a pivot table name; Excel numbers them workbook-wide, so duplicates are refused (case-insensitive).</summary>
        internal void ReservePivotTableName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Pivot table name cannot be empty.", nameof(name));
            if (name.Length > 255) throw new ArgumentException($"Pivot table name '{name}' is longer than 255 characters.", nameof(name));
            if (!_pivotTableNames.Add(name)) throw new ArgumentException($"A pivot table named '{name}' already exists in this workbook.", nameof(name));
        }
    }
}
