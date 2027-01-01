using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Linq.Expressions;
using System.Reflection;
using SheetStream.Styles;

namespace SheetStream
{
    public sealed partial class Worksheet
    {
        /// <summary>
        /// Writes a collection as rows, one column per public property, starting on the next row. Header text
        /// comes from <see cref="SheetColumnAttribute"/>, <see cref="DisplayNameAttribute"/> or the property
        /// name; <c>IDictionary&lt;string, object&gt;</c> items (ExpandoObject, Dapper rows) use the first
        /// item's keys. When <typeparamref name="T"/> is <c>object</c> or <c>dynamic</c> the first item decides, and the others
        /// must be like it. A whole number of more than 15 digits, such as a <c>long</c> key, is shown by Excel with its
        /// last digits as zeros; give it to the sheet as text. Values stream one row at a time, so any size of enumerable is fine.
        /// </summary>
        /// <example>
        /// <code>
        /// sheet.LoadFromCollection(orders, new LoadOptions { HeaderStyle = header, TableName = "Orders" });
        /// </code>
        /// </example>
        /// <remarks>
        /// A mapper registered in <see cref="SheetMappers"/> (generated for <c>[SheetRow]</c> types) is used
        /// when present; otherwise the columns are discovered through reflection, which needs the public
        /// properties and fields of <typeparamref name="T"/> to survive trimming.
        /// </remarks>
        public LoadResult LoadFromCollection<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(IEnumerable<T> items, LoadOptions? options = null)
        {
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (SheetMappers.TryGet<T>(out var mapper)) return LoadFromCollection(items, mapper, options);
            options ??= new LoadOptions();

            using (var e = items.GetEnumerator())
            {
                var hasRow = e.MoveNext();
                if (!hasRow && !HasFixedColumns(typeof(T))) return EmptyLoad(options);
                var shape = ShapeOf<T>(hasRow ? e.Current : default);
                var first = true;
                return LoadCore(shape.Headers, shape.Styles, options,
                    () => { if (first) { first = false; return hasRow; } return e.MoveNext(); },
                    (row, styles) => { if (e.Current == null) WriteEmptyRow(row, styles); else shape.WriteRow(e.Current, row, styles); });
            }
        }

        private LoadResult EmptyLoad(LoadOptions options)
        {
            var row = options.StartRow ?? CurrentRow + 1;
            return new LoadResult(row, row - 1, options.StartColumn, options.StartColumn - 1, 0);
        }

        /// <summary>The columns of a collection and how to write one of its items, for the loads that have no mapper.</summary>
        private readonly struct ItemShape<T>
        {
            public ItemShape(string[] headers, CellStyle?[] styles, Action<T, RowWriter, CellStyle?[]> writeRow)
            {
                Headers = headers;
                Styles = styles;
                WriteRow = writeRow;
            }

            public string[] Headers { get; }
            public CellStyle?[] Styles { get; }
            public Action<T, RowWriter, CellStyle?[]> WriteRow { get; }
        }

        /// <summary>False when the columns depend on the first item: dictionaries and <c>object</c>.</summary>
        private static bool HasFixedColumns(Type type) => type != typeof(object) && !typeof(IDictionary<string, object?>).IsAssignableFrom(type);

        /// <summary>Finds the columns, from the type when it says enough and otherwise from the first item.</summary>
        [UnconditionalSuppressMessage("Trimming", "IL2072", Justification = "Items typed object cannot name their type to the trimmer; the documentation of LoadFromCollection points to a mapper for trimmed applications.")]
        private ItemShape<T> ShapeOf<[DynamicallyAccessedMembers(MemberMap.RequiredMembers)] T>(T? first)
        {
            if (HasFixedColumns(typeof(T))) return MemberShape<T>(typeof(T), MemberMap.For(typeof(T)));
            if (first == null) throw new ArgumentException("The first item is null, so the columns cannot be told. Leave empty items out, or use a collection of a class.", "items");
            if (!(first is IDictionary<string, object?> dictionary)) return MemberShape<T>(first.GetType(), MemberMap.For(first.GetType()));

            var keys = dictionary.Keys.ToArray();
            return new ItemShape<T>(keys, new CellStyle?[keys.Length], (item, row, styles) =>
            {
                if (!(item is IDictionary<string, object?> values)) throw OtherItem(first.GetType(), item!);
                for (var i = 0; i < styles.Length; i++) row.WriteCell(values.TryGetValue(keys[i], out var value) ? value : null, styles[i]);
            });
        }

        private ItemShape<T> MemberShape<T>(Type type, MemberMap[] members)
        {
            // A number, a text or a list has no columns: at best its Length or its Year would be written.
            if (members.Length == 0 || type.IsPrimitive || type.IsEnum || Nullable.GetUnderlyingType(type) != null || type == typeof(decimal) || type == typeof(DateTime)
                || type == typeof(Uri) || (type.IsValueType && typeof(IFormattable).IsAssignableFrom(type)) || typeof(System.Collections.IEnumerable).IsAssignableFrom(type))
                throw new ArgumentException($"A collection of {type.Name} has no columns to write. Use a class with a public property for each column, IDictionary<string, object>, or LoadFromArrays with one array for each row.", "items");
            return new ItemShape<T>(members.Select(m => m.Header).ToArray(), NumberFormatStyles(members.Length, i => members[i].NumberFormat), (item, row, styles) =>
            {
                if (!type.IsInstanceOfType(item)) throw OtherItem(type, item!);
                for (var i = 0; i < styles.Length; i++) row.WriteCell(members[i].Getter(item!), styles[i]);
            });
        }

        private static ArgumentException OtherItem(Type expected, object item)
            => new ArgumentException($"The first item is a {expected.Name} and gives the columns, but a later one is a {item.GetType().Name}. Load each kind of item on its own.", "items");

        /// <summary>
        /// Writes a collection as rows through an explicit <see cref="ISheetRowMapper{T}"/> (for example
        /// <c>Order.SheetMapper</c> generated for a <c>[SheetRow]</c> type). No reflection is involved, so this
        /// overload is safe for trimmed and Native AOT applications and never boxes a cell value.
        /// </summary>
        public LoadResult LoadFromCollection<T>(IEnumerable<T> items, ISheetRowMapper<T> mapper, LoadOptions? options = null)
        {
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (mapper == null) throw new ArgumentNullException(nameof(mapper));
            options ??= new LoadOptions();
            var headers = CopyHeaders(mapper);
            var styles = NumberFormatStyles(headers.Length, i => mapper.NumberFormats[i]);
            using (var e = items.GetEnumerator())
            {
                // Null items keep their row (all columns empty) exactly like the reflection path does.
                return LoadCore(headers, styles, options, e.MoveNext, (row, s) => { if (e.Current != null) mapper.WriteRow(e.Current, row, s); else WriteEmptyRow(row, s); });
            }
        }

        /// <summary>Snapshot of the mapper's headers; the writer indexes them in a tight loop and must not observe later changes.</summary>
        private static string[] CopyHeaders<T>(ISheetRowMapper<T> mapper)
        {
            var headers = new string[mapper.Headers.Count];
            for (var i = 0; i < headers.Length; i++) headers[i] = mapper.Headers[i] ?? throw new InvalidOperationException($"Mapper for {typeof(T).Name} returned a null header for column {i}.");
            if (mapper.NumberFormats.Count != headers.Length)
                throw new InvalidOperationException($"Mapper for {typeof(T).Name} has {headers.Length} headers but {mapper.NumberFormats.Count} number formats.");
            return headers;
        }

        /// <summary>One style per column for the columns that carry a number format, null elsewhere.</summary>
        private CellStyle?[] NumberFormatStyles(int count, Func<int, string?> numberFormat)
        {
            var styles = new CellStyle?[count];
            for (var i = 0; i < count; i++)
            {
                var format = numberFormat(i);
                if (format != null) styles[i] = Workbook.Styles.Create(o => o.NumberFormat = format);
            }
            return styles;
        }

        private static void WriteEmptyRow(RowWriter row, CellStyle?[] styles)
        {
            foreach (var style in styles) row.WriteEmpty(style);
        }

        /// <summary>Writes a <see cref="DataTable"/> as rows, with column captions as headers.</summary>
        public LoadResult LoadFromDataTable(DataTable table, LoadOptions? options = null)
        {
            if (table == null) throw new ArgumentNullException(nameof(table));
            options ??= new LoadOptions();
            var headers = new string[table.Columns.Count];
            for (var i = 0; i < headers.Length; i++)
                headers[i] = string.IsNullOrEmpty(table.Columns[i].Caption) ? table.Columns[i].ColumnName : table.Columns[i].Caption;
            var index = -1;
            return LoadCore(headers, new CellStyle?[headers.Length], options,
                () => ++index < table.Rows.Count,
                i => table.Rows[index][i]);
        }

        /// <summary>
        /// Writes rows given as arrays, the direct replacement for EPPlus' <c>Cells.LoadFromArrays</c>. With
        /// <see cref="LoadOptions.PrintHeaders"/> (the default) the first array is the header row and gets
        /// <see cref="LoadOptions.HeaderStyle"/>; every later array is a data row. Rows may be shorter than the
        /// header (missing cells stay empty); longer rows have their extra values dropped, because a table or
        /// filter needs a fixed column count. Values are written like <see cref="RowWriter.WriteCell(object?, CellStyle?)"/>.
        /// </summary>
        /// <example>
        /// <code>
        /// sheet.LoadFromArrays(new[] { new object?[] { "Sku", "Qty" }, new object?[] { "A-1", 3 } }, new LoadOptions { TableName = "Stock" });
        /// </code>
        /// </example>
        public LoadResult LoadFromArrays(IEnumerable<object?[]> rows, LoadOptions? options = null)
        {
            if (rows == null) throw new ArgumentNullException(nameof(rows));
            options ??= new LoadOptions();
            using (var e = rows.GetEnumerator())
            {
                if (!e.MoveNext()) return EmptyLoad(options);

                // The first array sizes the sheet. Without headers it is data, so it must be written too.
                var first = e.Current ?? new object?[0];
                var headers = new string[first.Length];
                for (var i = 0; i < headers.Length; i++)
                    headers[i] = options.PrintHeaders
                        ? (first[i] == null ? Internal.CellReference.ColumnLetters(options.StartColumn + i) : Convert.ToString(first[i], System.Globalization.CultureInfo.InvariantCulture) ?? "")
                        : Internal.CellReference.ColumnLetters(options.StartColumn + i);
                var pendingFirst = !options.PrintHeaders;
                return LoadCore(headers, new CellStyle?[headers.Length], options,
                    () => { if (pendingFirst) { pendingFirst = false; return true; } return e.MoveNext(); },
                    i => e.Current != null && i < e.Current.Length ? e.Current[i] : null);
            }
        }

        /// <summary>
        /// Writes everything an <see cref="IDataReader"/> returns, streaming row by row; the natural fit for
        /// exporting a large SQL query without materialising it.
        /// </summary>
        public LoadResult LoadFromDataReader(IDataReader reader, LoadOptions? options = null)
        {
            if (reader == null) throw new ArgumentNullException(nameof(reader));
            options ??= new LoadOptions();
            var headers = new string[reader.FieldCount];
            for (var i = 0; i < headers.Length; i++) headers[i] = reader.GetName(i);
            return LoadCore(headers, new CellStyle?[headers.Length], options, reader.Read, i => reader.IsDBNull(i) ? null : reader.GetValue(i));
        }

        /// <summary>
        /// What can be told before the first row is. Found out after the last one, a table name with a space in it would cost
        /// the caller the whole export.
        /// </summary>
        private void CheckLoad(string[] headers, LoadOptions options)
        {
            if (options.StartColumn < 1 || options.StartColumn + Math.Max(headers.Length, 1) - 1 > Internal.CellReference.MaxColumns)
                throw new ArgumentOutOfRangeException(nameof(options), "StartColumn plus the column count must fit within 16384 columns.");
            if (options.StartRow is int start && (start <= CurrentRow || start > Internal.CellReference.MaxRows))
                throw new ArgumentOutOfRangeException(nameof(options), start, $"StartRow must be below the last row written ({CurrentRow}) and at most {Internal.CellReference.MaxRows}.");
            if (options.TableName == null)
            {
                if (options.AutoFilter && options.PrintHeaders && headers.Length > 0) EnsureCanAdd("A filter");
                return;
            }
            EnsureCanAdd("A table", needsPart: true);
            if (!options.PrintHeaders)
                throw new ArgumentException("A table needs a header row; set PrintHeaders = true or leave TableName empty.", nameof(options));
            Workbook.EnsureTableNameFree(options.TableName);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var header in headers)
            {
                if (string.IsNullOrEmpty(header)) throw new ArgumentException($"Table '{options.TableName}' needs a header for every column, and one is empty.", nameof(options));
                if (!seen.Add(header)) throw new ArgumentException($"Table '{options.TableName}' would have two columns named '{header}'. Excel requires unique header names, ignoring case.", nameof(options));
            }
        }

        /// <summary>Row writer for sources that surface values as objects (DataTable, IDataReader, dictionaries, reflection).</summary>
        private LoadResult LoadCore(string[] headers, CellStyle?[] memberStyles, LoadOptions options, Func<bool> moveNext, Func<int, object?> value)
            => LoadCore(headers, memberStyles, options, moveNext, (row, styles) =>
            {
                for (var i = 0; i < styles.Length; i++) row.WriteCell(value(i), styles[i]);
            });

        /// <summary>
        /// Shared row writer behind every LoadFrom* method. <paramref name="writeRow"/> receives the open row
        /// (already positioned at the start column) and the effective per-column styles, and writes exactly
        /// one cell per header; a mapper does this with typed WriteCell calls so nothing is boxed.
        /// </summary>
        private LoadResult LoadCore(string[] headers, CellStyle?[] memberStyles, LoadOptions options, Func<bool> moveNext, Action<RowWriter, CellStyle?[]> writeRow)
        {
            CheckLoad(headers, options);
            var styles = new CellStyle?[headers.Length];
            for (var i = 0; i < headers.Length; i++)
                styles[i] = options.ColumnStyles.TryGetValue(headers[i], out var s) ? s : memberStyles[i];

            var firstRow = options.StartRow ?? CurrentRow + 1;
            var lastColumn = options.StartColumn + headers.Length - 1;
            NoteDataStart(options.PrintHeaders ? firstRow + 1 : firstRow);
            if (options.PrintHeaders)
            {
                var header = Row(firstRow);
                header.Skip(options.StartColumn - 1);
                foreach (var h in headers) header.WriteCell(h, options.HeaderStyle);
            }

            var rows = 0;
            while (moveNext())
            {
                var row = Row(Math.Max(CurrentRow + 1, firstRow));
                row.Skip(options.StartColumn - 1);
                writeRow(row, styles);
                rows++;
            }

            var lastRow = CurrentRow < firstRow ? firstRow : CurrentRow;
            ExcelTable? table = null;
            if (options.TableName != null)
            {
                // A table needs at least one data row; Excel rejects a header-only table.
                if (rows == 0) Row().Skip(options.StartColumn - 1).WriteEmpty();
                lastRow = CurrentRow;
                table = AddTable(options.TableName, firstRow, options.StartColumn, lastRow, lastColumn, headers);
                table.StyleName = options.TableStyle;
            }
            else if (options.AutoFilter && options.PrintHeaders && headers.Length > 0)
            {
                AutoFilter(firstRow, options.StartColumn, lastColumn);
            }
            return new LoadResult(firstRow, lastRow, options.StartColumn, lastColumn, rows, (string[])headers.Clone(), table);
        }

        /// <summary>
        /// Cached, compiled member accessors per type: the reflection fallback used when no
        /// <see cref="ISheetRowMapper{T}"/> is registered. Every entry point is annotated so the trimmer keeps
        /// the public properties and fields of the types that flow in here.
        /// </summary>
        internal sealed class MemberMap
        {
            /// <summary>The members the reflection path looks at; shared with ExcelReader so both sides agree.</summary>
            internal const DynamicallyAccessedMemberTypes RequiredMembers = DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields;

            private static readonly ConcurrentDictionary<Type, MemberMap[]> Cache = new ConcurrentDictionary<Type, MemberMap[]>();

            private MemberMap(MemberInfo member, Type type, string header, string? numberFormat, Func<object, object?> getter)
            {
                Member = member;
                Type = type;
                Header = header;
                NumberFormat = numberFormat;
                Getter = getter;
            }

            public MemberInfo Member { get; }
            public Type Type { get; }
            public string Header { get; }
            public string? NumberFormat { get; }
            public Func<object, object?> Getter { get; }

            public static MemberMap[] For([DynamicallyAccessedMembers(RequiredMembers)] Type type)
            {
                // Not GetOrAdd(type, Build): handing an annotated method to a Func<Type, ...> loses the
                // annotation and the trim analyzer flags it (IL2111). Building twice under a race is harmless.
                return Cache.TryGetValue(type, out var cached) ? cached : Cache.GetOrAdd(type, Build(type));
            }

            private static MemberMap[] Build([DynamicallyAccessedMembers(RequiredMembers)] Type type)
            {
                var candidates = new List<(MemberMap Map, int Order, int Token)>();
                const BindingFlags flags = BindingFlags.Public | BindingFlags.Instance;
                var all = type.GetProperties(flags).Cast<MemberInfo>().Concat(type.GetFields(flags)).ToArray();
                foreach (var m in all)
                {
                    // A member that a derived class replaces with "new" is not one of the object's columns.
                    if (all.Any(o => o.Name == m.Name && o != m && o.DeclaringType != m.DeclaringType && m.DeclaringType!.IsAssignableFrom(o.DeclaringType))) continue;
                    if (m is PropertyInfo p && (!p.CanRead || p.GetIndexParameters().Length > 0)) continue;
                    var attr = m.GetCustomAttribute<SheetColumnAttribute>();
                    if (attr?.Ignore == true) continue;
                    var memberType = m is PropertyInfo pi ? pi.PropertyType : ((FieldInfo)m).FieldType;
                    var header = attr?.Name ?? m.GetCustomAttribute<DisplayNameAttribute>()?.DisplayName ?? m.Name;

                    // Compile obj => (object)((T)obj).Member once; reflection GetValue per cell would dominate large exports.
                    var obj = Expression.Parameter(typeof(object), "obj");
                    var access = Expression.MakeMemberAccess(Expression.Convert(obj, type), m);
                    var getter = Expression.Lambda<Func<object, object?>>(Expression.Convert(access, typeof(object)), obj).Compile();

                    candidates.Add((new MemberMap(m, memberType, header, attr?.NumberFormat, getter), attr?.Order ?? int.MaxValue, m.MetadataToken));
                }
                // The rule of the generated mappers: properties before fields, and those of a base class first. A token only
                // orders the members of one type, so it comes last.
                return candidates.OrderBy(c => c.Order).ThenBy(c => c.Map.Member is FieldInfo).ThenBy(c => Depth(c.Map.Member.DeclaringType)).ThenBy(c => c.Token).Select(c => c.Map).ToArray();

                static int Depth(Type? t)
                {
                    var depth = 0;
                    for (; t != null; t = t.BaseType) depth++;
                    return depth;
                }

            }
        }
    }
}
