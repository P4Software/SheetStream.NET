using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using SheetStream.Internal;

namespace SheetStream.Reading
{
    /// <summary>
    /// Converts cell values to member types for <c>Read&lt;T&gt;</c> and the typed getters of <see cref="ExcelRow"/>:
    /// what a conversion needs to know about the workbook (its date system) and the caller's options (the culture of
    /// numbers and dates stored as text). A conversion that would change the value throws instead.
    /// </summary>
    internal sealed class ReadContext
    {
        internal static readonly ReadContext Default = new ReadContext(CultureInfo.InvariantCulture, false);

        private readonly CultureInfo _culture;
        private readonly bool _date1904;

        internal ReadContext(CultureInfo culture, bool date1904)
        {
            _culture = culture;
            _date1904 = date1904;
        }

        /// <summary>A value as text, the same for a string member and for <see cref="ExcelRow.GetString"/>.</summary>
        internal static string Text(object value) => value switch
        {
            string s => s,
            double d => XmlTextUtil.ShortestRoundTrip(d),
            DateTime dt => dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
            _ => value.ToString() ?? "",
        };

        /// <summary>
        /// A value for an exception message: one line of limited length, because the text comes from a file that may
        /// have been made to flood or forge a log.
        /// </summary>
        internal static string Describe(object value, int longest = 100)
        {
            var text = Text(value);
            var sb = new StringBuilder(Math.Min(text.Length, longest) + 3);
            for (var i = 0; i < text.Length && i < longest; i++)
            {
                var c = text[i];
                sb.Append(char.IsControl(c) || c == '\u2028' || c == '\u2029' ? ' ' : c);
            }
            if (text.Length > longest) sb.Append("...");
            return sb.ToString();
        }

        /// <summary>The names of a workbook's sheets for an exception message: the first few of them.</summary>
        internal static string DescribeSheets(IReadOnlyList<string> names)
        {
            const int Most = 20;
            var sb = new StringBuilder();
            for (var i = 0; i < names.Count && i < Most; i++) sb.Append(i == 0 ? "" : ", ").Append(Describe(names[i], 40));
            if (names.Count > Most) sb.Append(" and ").Append((names.Count - Most).ToString(CultureInfo.InvariantCulture)).Append(" more");
            return sb.ToString();
        }

        /// <summary>
        /// The value of a cell stored as ISO 8601 text (<c>t="d"</c>), with the clock as it is written: an offset is not
        /// applied, and a time without a date is a time of day, not a time today.
        /// </summary>
        internal static object IsoDate(string text)
        {
            if (text.IndexOf('-') < 0 && text.IndexOf(':') > 0
                && TimeSpan.TryParse(text.TrimStart('T'), CultureInfo.InvariantCulture, out var time) && time >= TimeSpan.Zero && time.Days == 0)
                return ExcelDate.FromSerial(0) + time;
            return DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var date) ? date.DateTime : (object)text;
        }

        /// <summary>The date a stored number stands for in this workbook, or false when no date does.</summary>
        internal bool TryDate(double serial, out DateTime date) => ExcelDate.TryFromSerial(serial, _date1904, out date);

        internal bool TryDate(string text, out DateTime date) => DateTime.TryParse(text, _culture, DateTimeStyles.RoundtripKind, out date);

        /// <summary>
        /// Parses a number stored as text in the reader's culture. Group separators are accepted only where they group:
        /// <c>1,234.5</c> is a number, and <c>1,5</c> is not fifteen but a number of another culture.
        /// </summary>
        internal bool TryNumber(string text, out double number)
        {
            number = 0;
            var format = _culture.NumberFormat;
            return TryRemoveGroups(text, format, out var plain) && double.TryParse(plain, NumberStyles.Float, format, out number)
                && !double.IsNaN(number) && !double.IsInfinity(number);
        }

        private bool TryDecimal(string text, out decimal number)
        {
            number = 0;
            var format = _culture.NumberFormat;
            return TryRemoveGroups(text, format, out var plain) && decimal.TryParse(plain, NumberStyles.Float, format, out number);
        }

        private static bool TryRemoveGroups(string text, NumberFormatInfo format, out string plain)
        {
            plain = text.Trim();
            var separator = format.NumberGroupSeparator;
            // Cultures that group with a space use one of three; people type the ordinary one.
            if (separator.Length == 1 && (separator[0] == ' ' || separator[0] == '\u00A0' || separator[0] == '\u202F'))
            {
                plain = plain.Replace('\u00A0', ' ').Replace('\u202F', ' ');
                separator = " ";
            }
            if (separator.Length == 0 || plain.IndexOf(separator, StringComparison.Ordinal) < 0) return true;

            var end = plain.IndexOf(format.NumberDecimalSeparator, StringComparison.Ordinal);
            if (end < 0) end = plain.IndexOfAny(new[] { 'e', 'E' });
            if (end < 0) end = plain.Length;
            if (plain.IndexOf(separator, end, StringComparison.Ordinal) >= 0) return false;

            var groups = plain.Substring(0, end).Split(new[] { separator }, StringSplitOptions.None);
            var sizes = format.NumberGroupSizes;
            for (var i = groups.Length - 1; i >= 0; i--)
            {
                var fromRight = groups.Length - 1 - i;
                var size = sizes.Length == 0 ? 3 : sizes[Math.Min(fromRight, sizes.Length - 1)];
                var digits = groups[i];
                if (i == 0)
                {
                    digits = digits.TrimStart('+', '-');
                    if (digits.Length == 0 || (size > 0 && digits.Length > size)) return false;
                }
                else if (digits.Length != size) return false;
                foreach (var c in digits) if (c < '0' || c > '9') return false;
            }
            plain = string.Concat(groups) + plain.Substring(end);
            return true;
        }

        /// <summary>Converts a cell value to a member type, handling nullables, enums, dates and Guids. Null for blank text.</summary>
        internal object? Convert(object value, Type target)
        {
            var type = Nullable.GetUnderlyingType(target) ?? target;
            if (type.IsInstanceOfType(value)) return value;
            if (type == typeof(string)) return Text(value);
            if (value is string s)
            {
                if (type == typeof(char) && s.Length == 1) return s[0]; // Also a space or a line break.
                if (s.Trim().Length == 0) return null;
            }
            if (type == typeof(DateTime)) return ToDate(value);
            // A cell holds no offset. Taking the machine's would give another moment on every server.
            if (type == typeof(DateTimeOffset))
                return value is string dtoText
                    ? DateTimeOffset.Parse(dtoText, _culture, DateTimeStyles.AssumeUniversal)
                    : new DateTimeOffset(DateTime.SpecifyKind(ToDate(value), DateTimeKind.Unspecified), TimeSpan.Zero);
            if (type == typeof(TimeSpan)) return ToTime(value);
#if NET8_0_OR_GREATER
            if (type == typeof(DateOnly)) return DateOnly.FromDateTime(ToDate(value));
            if (type == typeof(TimeOnly))
                return value is string timeText && TimeOnly.TryParse(timeText, _culture, DateTimeStyles.None, out var time) ? time : TimeOnly.FromTimeSpan(ToTime(value));
#endif
            if (type == typeof(Guid)) return Guid.Parse(Text(value));
            if (type == typeof(Uri) && value is string address) return new Uri(address.Trim(), UriKind.RelativeOrAbsolute);
            if (type.IsEnum) return ToEnum(value, type);
            if (type == typeof(bool) && value is string bs)
            {
                var t = bs.Trim();
                if (t == "1" || t.Equals("yes", StringComparison.OrdinalIgnoreCase) || t.Equals("y", StringComparison.OrdinalIgnoreCase)) return true;
                if (t == "0" || t.Equals("no", StringComparison.OrdinalIgnoreCase) || t.Equals("n", StringComparison.OrdinalIgnoreCase)) return false;
                return bool.Parse(t);
            }
            if (value is DateTime date && (type == typeof(double) || type == typeof(decimal))) value = ExcelDate.ToSerial(date);
            if (type == typeof(decimal))
            {
                if (value is string decimalText) return TryDecimal(decimalText, out var parsed) ? parsed : throw NotANumber();
                // Not Convert.ToDecimal: from .NET 11 on it returns every digit of the binary value, so a cell holding 1.1 would
                // read as 1.1000000000000000888178419700. A cell holds 15 significant digits; earlier runtimes rounded to them.
                if (value is double number && !double.IsNaN(number) && !double.IsInfinity(number))
                {
                    var exact = decimal.Parse(number.ToString("G15", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
                    return exact == 0m ? 0m : exact; // A value too small for a decimal parses as a zero with 28 decimal places.
                }
            }
            if ((type == typeof(double) || type == typeof(float)) && value is string text)
            {
                if (!TryNumber(text, out var parsed)) throw NotANumber();
                value = parsed;
            }
            if (IsInteger(type)) value = Whole(value);
            return System.Convert.ChangeType(value, type, CultureInfo.InvariantCulture);
        }

        private DateTime ToDate(object value) => value switch
        {
            DateTime dt => dt,
            double num => TryDate(num, out var date) ? date : throw new FormatException("The number is outside the range of dates."),
            string str => DateTime.Parse(str, _culture, DateTimeStyles.RoundtripKind),
            _ => throw new InvalidCastException(),
        };

        private TimeSpan ToTime(object value) => value switch
        {
            TimeSpan ts => ts,
            double num => ExcelDate.TryDuration(num, out var duration) ? duration : throw new OverflowException("The number is outside the range of durations."),
            string str => TimeSpan.Parse(str, _culture),
            DateTime dt => dt.TimeOfDay,
            _ => throw new InvalidCastException(),
        };

        private object ToEnum(object value, Type type)
        {
            object result;
            if (value is string text) result = Enum.Parse(type, text.Trim(), ignoreCase: true);
            else result = Enum.ToObject(type, System.Convert.ToInt64(Whole(value), CultureInfo.InvariantCulture));
            // Without [Flags] a number that belongs to no member is a wrong code, not a combination.
            if (!Enum.IsDefined(type, result) && !type.IsDefined(typeof(FlagsAttribute), false))
                throw new FormatException($"{type.Name} has no such value.");
            return result;
        }

        private static bool IsInteger(Type type)
        {
            switch (Type.GetTypeCode(type))
            {
                case TypeCode.SByte:
                case TypeCode.Byte:
                case TypeCode.Int16:
                case TypeCode.UInt16:
                case TypeCode.Int32:
                case TypeCode.UInt32:
                case TypeCode.Int64:
                case TypeCode.UInt64:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// The value for an integer member. A fraction is refused, not rounded; the residue a calculation leaves
        /// (2.9999999999999996) is not a fraction.
        /// </summary>
        private object Whole(object value)
        {
            if (value is string text)
            {
                if (!TryDecimal(text, out var exact)) throw NotANumber();
                return decimal.Truncate(exact) == exact ? exact : throw NotWhole();
            }
            if (!(value is double number)) return value;
            var whole = Math.Round(number);
            return Math.Abs(number - whole) <= Math.Max(1e-9, Math.Abs(number) * 4e-15) ? whole : throw NotWhole();
        }

        private static FormatException NotWhole() => new FormatException("The number has decimals and the member is an integer.");

        private FormatException NotANumber() => new FormatException(
            $"The text is not a number in {(_culture.Name.Length == 0 ? "the invariant culture" : "culture '" + _culture.Name + "'")}. Set ReaderOptions.Culture when numbers are stored as text in another notation.");
    }
}
