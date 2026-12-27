using System;

namespace SheetStream.Internal
{
    /// <summary>
    /// Checks a number format before it is stored. Excel refuses the whole workbook for one format it cannot read, and
    /// the usual mistakes are easy to make: a .NET format ("N2"), or a unit without quotes ("0 kg", in which g is a
    /// date code). The rules come from opening some 2,000 formats in Excel 16. A format is refused only for a reason
    /// seen there; one that is not recognised as wrong is let through.
    /// </summary>
    internal static class NumberFormatText
    {
        /// <summary>
        /// Letters that Excel takes for the date code they resemble (é for e, ñ for n), and then refuses.
        /// </summary>
        private const string LooksLikeDateCode =
            "\u00C8\u00C9\u00CA\u00CB\u00D0\u00D1\u00DD\u00E8\u00E9\u00EA\u00EB\u00F0\u00F1\u00FD\u00FF" +
            "\u010E\u010F\u0110\u0111\u0112\u0113\u0114\u0115\u0116\u0117\u0118\u0119\u011A\u011B\u011C\u011D\u011E\u011F\u0120\u0121\u0122\u0123" +
            "\u0124\u0125\u0126\u0127\u0143\u0144\u0145\u0146\u0147\u0148\u0149\u015A\u015B\u015C\u015D\u015E\u015F\u0160\u0161\u0176\u0177\u0178";

        /// <summary>With one character more, in one section and in quotes, Excel 16 refused the workbook.</summary>
        private const int MaxShownCharacters = 122;

        private static readonly string[] Colors = { "Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow" };

        /// <summary>Throws <see cref="ArgumentException"/> when Excel could not open a workbook with this format.</summary>
        public static void EnsureUsable(string format, string parameter)
        {
            var problem = DotNetFormat(format) ?? Problem(format);
            if (problem != null)
                throw new ArgumentException($"The number format '{(format.Length > 100 ? format.Substring(0, 100) + "..." : format)}' cannot be used: {problem}", parameter);
        }

        /// <summary>
        /// A standard .NET format such as "N2", or a composite one such as "{0:N2}". Some of them Excel opens, but it
        /// then shows the format itself ("C2") in every cell.
        /// </summary>
        private static string? DotNetFormat(string f)
        {
            if (f.StartsWith("{0", StringComparison.Ordinal) && f.Length > 2 && (f[2] == '}' || f[2] == ':' || f[2] == ','))
                return "it is a .NET format string. Write it the way Excel does, for example #,##0.00 or yyyy-mm-dd.";
            if (f.Length < 2 || f.Length > 3 || !IsDigit(f[1]) || (f.Length == 3 && !IsDigit(f[2]))) return null;
            string excel;
            switch (char.ToUpperInvariant(f[0]))
            {
                case 'N': excel = "#,##0.00"; break;
                case 'C': excel = "$#,##0.00"; break;
                case 'F': case 'R': case 'G': excel = "0.00"; break;
                case 'P': excel = "0.00%"; break;
                case 'E': excel = "0.00E+00"; break;
                case 'D': excel = "00"; break;
                case 'X': return "it is a .NET format. Excel has no hexadecimal number format; write the value as text.";
                default: return null;
            }
            return $"it is a .NET format. In Excel's format codes write {excel}, for example.";
        }

        private static bool IsDigit(char c) => c >= '0' && c <= '9';

        private static bool IsPlaceholder(char c) => c == '0' || c == '#' || c == '?';

        private static string Quote(char c, string what)
            => $"the letter {c} is {what} unless it is quoted. Put text in double quotes, for example 0.00 \"kg\".";

        private static string? Problem(string f)
        {
            var section = 1;
            var shown = 0;      // Characters that are shown as they are.
            var text = 0;       // The section that has the @ sign.
            char number = '\0', date = '\0', slash = '\0'; // The first of each kind in this section.
            bool general = false, exponent = false, fraction = false, color = false, condition = false, colon = false, currency = false, halfDay = false;

            for (var i = 0; i < f.Length; i++)
            {
                var c = f[i];
                var next = i + 1 < f.Length ? f[i + 1] : '\0';
                switch (c)
                {
                    case '"':
                        var close = f.IndexOf('"', i + 1);
                        if (close < 0) return "a double quote is not closed.";
                        shown += close - i - 1;
                        i = close;
                        continue;
                    case '\\':
                    case '_':
                    case '*':
                        if (i + 1 == f.Length) return $"it ends in {c}, which needs a character after it.";
                        shown++;
                        i++;
                        continue;
                    case '[':
                        {
                            var end = f.IndexOf(']', i);
                            if (end > 0 && f.IndexOf('[', i + 1, end - i - 1) >= 0) continue; // "[[Red]": the first one is text.
                            if (end < 0) return "a [ has no ]. Put it in double quotes to show it.";
                            var inside = f.Substring(i + 1, end - i - 1);
                            i = end;
                            if (inside.Length > 0 && inside[0] == '$')
                            {
                                if (currency) return "a section has two [$...] codes.";
                                currency = true;
                                continue;
                            }
                            if (inside.Length == 6 && inside.StartsWith("DBNum", StringComparison.OrdinalIgnoreCase) && inside[5] >= '1' && inside[5] <= '4') continue;
                            if (inside.Length > 0 && (inside[0] == '<' || inside[0] == '>' || inside[0] == '='))
                            {
                                if (condition) return "a section has two conditions.";
                                condition = true;
                                continue;
                            }
                            if (IsElapsed(inside))
                            {
                                if (date == '\0') date = inside[0];
                                break;
                            }
                            if (!IsColor(inside)) return $"[{inside}] is not a colour, a condition or an elapsed time. Colour names are English: [Red].";
                            if (color) return "a section has two colours.";
                            color = true;
                            continue;
                        }
                    case ';':
                        if (Fraction(slash, fraction) is string bad) return bad;
                        if (text == section) return "the @ sign can only be in the last section.";
                        if (++section > 4) return "it has more than four sections.";
                        number = date = slash = '\0';
                        general = exponent = fraction = color = condition = colon = currency = halfDay = false;
                        continue;
                    case '@':
                        if (general) return "General and @ cannot be in one section.";
                        if (condition) return "a section with a condition cannot have the @ sign.";
                        text = section;
                        break;
                    case ':':
                        colon = true;
                        continue;
                    case '/':
                        if (date != '\0' || halfDay) continue;
                        if (number == '\0' || slash != '\0') return "a / belongs in a date or a fraction. Put it in double quotes to show it.";
                        slash = '/';
                        continue;
                    case '%':
                        if (date == '\0' && !(section == 4)) { if (!general && number == '\0') number = '%'; continue; }
                        number = '%';
                        break;
                    case '.':
                        if (date != '\0' || halfDay || colon)
                        {
                            var zeros = 0;
                            while (i + 1 + zeros < f.Length && f[i + 1 + zeros] == '0') zeros++;
                            if (zeros <= 3) { i += zeros; continue; }
                        }
                        if (general) return "General cannot be combined with a number format in one section.";
                        number = '.';
                        break;
                    case ',':
                        continue;
                }

                if (IsPlaceholder(c) || IsDigit(c))
                {
                    if (general && IsPlaceholder(c)) return "General cannot be combined with a number format in one section.";
                    if (halfDay && IsPlaceholder(c)) return Quote('A', "part of the time code AM/PM or A/P");
                    if (colon) return "a : before digits belongs in a time. Put it in double quotes to show it.";
                    if (slash != '\0') fraction = true;
                    if (number == '\0' || number == '%') number = c;
                }
                else if (c == 'G' || c == 'g')
                {
                    if (string.Compare(f, i, "General", 0, 7, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        if (general) return "General is there twice.";
                        if (number != '\0' && number != '%') return "General cannot be combined with a number format in one section.";
                        general = true;
                        i += 6;
                        continue;
                    }
                    if (date == '\0') date = c;
                }
                else if (c == 'A' || c == 'a')
                {
                    if (string.Compare(f, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) == 0) { i += 4; halfDay = true; continue; }
                    if (string.Compare(f, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) == 0) { i += 2; halfDay = true; continue; }
                    if (string.Compare(f, i, "aaa", 0, 3, StringComparison.OrdinalIgnoreCase) != 0) continue;
                    i += 2; // A day name.
                    if (date == '\0') date = c;
                }
                else if (c == 'E')
                {
                    // Upper case is the exponent and nothing else.
                    if ((next != '+' && next != '-') || i + 2 >= f.Length || !IsPlaceholder(f[i + 2]) || number == '\0' || exponent)
                        return Quote(c, "Excel's code for an exponent (as in 0.00E+00)");
                    exponent = true;
                    i++;
                    continue;
                }
                else if (c == 'B')
                {
                    if (next == '\0' && date == '\0') return Quote(c, "a date code");
                    if (date == '\0') date = c;
                    if (next == '1' || next == '2') i++;
                }
                else if (c == 'b')
                {
                    if (next == '1' || next == '2') i++;
                    if (date == '\0') date = c;
                }
                else if (c == 'n' || c == 'N' || LooksLikeDateCode.IndexOf(c) >= 0) return Quote(c, "a code to Excel");
                else if ("ymdhseYMDHS".IndexOf(c) >= 0)
                {
                    if (date == '\0') date = c;
                }
                else if (c != '@' && c != '[' && c != ']' && c != '%' && c != '.') continue;

                if (date != '\0' && number != '\0') return Quote(date, "a date or time code");
                if (text == section && (date != '\0' || number != '\0')) return "the @ sign cannot be combined with a number or date format in one section.";
                if (section == 4 && (date != '\0' || number != '\0')) return "the fourth section is for text: @ or a text in double quotes.";
            }
            if (shown > MaxShownCharacters) return $"it holds {shown} characters of text, and Excel can open about {MaxShownCharacters}.";
            return Fraction(slash, fraction);
        }

        private static string? Fraction(char slash, bool complete)
            => slash != '\0' && !complete ? "a / belongs in a date or a fraction. Put it in double quotes to show it." : null;

        private static bool IsElapsed(string s)
        {
            if (s.Length == 0) return false;
            var first = char.ToLowerInvariant(s[0]);
            if (first != 'h' && first != 'm' && first != 's') return false;
            foreach (var c in s)
                if (char.ToLowerInvariant(c) != first) return false;
            return true;
        }

        private static bool IsColor(string s)
        {
            s = s.TrimEnd();
            foreach (var name in Colors)
                if (string.Equals(name, s, StringComparison.OrdinalIgnoreCase)) return true;
            // "Color 5"; a number from 1 to 56.
            foreach (var word in new[] { "Color", "Colour" })
            {
                if (!s.StartsWith(word, StringComparison.OrdinalIgnoreCase)) continue;
                return int.TryParse(s.Substring(word.Length).Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var n) && n >= 1 && n <= 56;
            }
            return false;
        }
    }
}
