using System;
using System.Globalization;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>
    /// The text a date or duration shows under an Excel date format, for the one place where a date has to become text:
    /// the header cell of a table. (<see cref="NumberDisplayFormat"/> only estimates widths, so it does not do.)
    /// Month and day names are English, as everywhere in the library.
    /// </summary>
    internal static class DateDisplayText
    {
        /// <param name="code">The format code; only its first section is used.</param>
        /// <param name="date">The moment shown by the calendar and clock parts.</param>
        /// <param name="days">The same value in days, for the elapsed parts (<c>[h]</c>, <c>[mm]</c>, <c>[ss]</c>).</param>
        public static string Render(string code, DateTime date, double days)
        {
            var culture = CultureInfo.InvariantCulture;
            var twelveHours = code.IndexOf("AM/PM", StringComparison.OrdinalIgnoreCase) >= 0 || code.IndexOf("A/P", StringComparison.OrdinalIgnoreCase) >= 0;
            var sb = new StringBuilder();
            var last = '\0'; // The last date letter, which tells minutes from months.
            for (var i = 0; i < code.Length && code[i] != ';'; i++)
            {
                var c = code[i];
                if (c == '"')
                {
                    var end = code.IndexOf('"', i + 1);
                    if (end < 0) end = code.Length;
                    sb.Append(code, i + 1, end - i - 1);
                    i = end;
                }
                else if (c == '\\')
                {
                    if (++i < code.Length) sb.Append(code[i]);
                }
                else if (c == '_')
                {
                    i++;
                    sb.Append(' ');
                }
                else if (c == '*') i++;
                else if (c == '[')
                {
                    var end = code.IndexOf(']', i);
                    if (end < 0) end = code.Length;
                    var unit = i + 1 < end ? char.ToLowerInvariant(code[i + 1]) : '\0';
                    if ((unit == 'h' || unit == 'm' || unit == 's') && code.Substring(i + 1, end - i - 1).Trim(unit, char.ToUpperInvariant(unit)).Length == 0)
                    {
                        // Rounded to the millisecond first: 1.5 hours is a hair under 90 minutes as a fraction of a day.
                        var total = Math.Floor(Math.Round(Math.Abs(days) * 86400, 3) / (unit == 'h' ? 3600 : unit == 'm' ? 60 : 1));
                        if (days < 0) sb.Append('-');
                        sb.Append(total.ToString(new string('0', Math.Min(end - i - 1, 10)), culture));
                        last = unit;
                    }
                    i = end; // Colours, conditions and locale tags show nothing.
                }
                else if (string.Compare(code, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) == 0)
                {
                    sb.Append(date.Hour < 12 ? "AM" : "PM");
                    i += 4;
                }
                else if (string.Compare(code, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) == 0)
                {
                    sb.Append(date.Hour < 12 ? 'A' : 'P');
                    i += 2;
                }
                else if (c == '.' && last == 's' && i + 1 < code.Length && code[i + 1] == '0')
                {
                    var digits = 0;
                    while (i + 1 < code.Length && code[i + 1] == '0') { digits++; i++; }
                    sb.Append('.').Append(date.Millisecond.ToString("000", culture).Substring(0, Math.Min(digits, 3)));
                }
                else
                {
                    var letter = char.ToLowerInvariant(c);
                    if ("ymdhs".IndexOf(letter) < 0) { sb.Append(c); continue; }
                    var run = 1;
                    while (i + run < code.Length && char.ToLowerInvariant(code[i + run]) == letter) run++;
                    i += run - 1;
                    var two = run > 1 ? "00" : "0";
                    switch (letter)
                    {
                        case 'y': sb.Append(run <= 2 ? (date.Year % 100).ToString("00", culture) : date.Year.ToString("0000", culture)); break;
                        case 'd': sb.Append(run <= 2 ? date.Day.ToString(two, culture) : date.ToString(run == 3 ? "ddd" : "dddd", culture)); break;
                        case 'h': sb.Append((twelveHours ? (date.Hour + 11) % 12 + 1 : date.Hour).ToString(two, culture)); break;
                        case 's': sb.Append(date.Second.ToString(two, culture)); break;
                        default:
                            if (run <= 2 && (last == 'h' || NextLetter(code, i + 1) == 's')) sb.Append(date.Minute.ToString(two, culture));
                            else if (run <= 2) sb.Append(date.Month.ToString(two, culture));
                            else if (run == 5) sb.Append(date.ToString("MMMM", culture)[0]);
                            else sb.Append(date.ToString(run == 3 ? "MMM" : "MMMM", culture));
                            break;
                    }
                    last = letter;
                }
            }
            return sb.ToString().Trim();
        }

        /// <summary>The next date letter after a position, looking past separators, quoted text and brackets.</summary>
        private static char NextLetter(string code, int i)
        {
            for (; i < code.Length && code[i] != ';'; i++)
            {
                if (code[i] == '"')
                {
                    i = code.IndexOf('"', i + 1);
                    if (i < 0) return '\0';
                    continue;
                }
                if (code[i] == '\\') { i++; continue; }
                var letter = char.ToLowerInvariant(code[i]);
                if ("ymdhs".IndexOf(letter) >= 0) return letter;
            }
            return '\0';
        }
    }
}
