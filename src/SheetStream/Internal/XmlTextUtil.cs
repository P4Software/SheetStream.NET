using System;
using System.Globalization;
using System.Text;
using System.Xml;

namespace SheetStream.Internal
{
    /// <summary>
    /// Text helpers that keep user-supplied strings legal in XML 1.0 and faithful to Excel's conventions.
    /// </summary>
    internal static class XmlTextUtil
    {
        /// <summary>
        /// The shortest text that reads back as exactly <paramref name="value"/>, in the invariant culture:
        /// 0.1 and not 0.10000000000000001. Modern .NET gives this for the "R" format. .NET Framework does not
        /// (its "R" prints 17 digits where 16 would do), so there the 15, 16 and 17 digit forms are tried in
        /// turn; a reader must hand out the same text for a number whichever runtime it runs on.
        /// </summary>
        public static string ShortestRoundTrip(double value)
        {
#if NET8_0_OR_GREATER
            return value.ToString("R", CultureInfo.InvariantCulture);
#else
            if (double.IsNaN(value) || double.IsInfinity(value)) return value.ToString(CultureInfo.InvariantCulture);
            var text = value.ToString("G15", CultureInfo.InvariantCulture);
            if (Parses(text, value)) return text;
            text = value.ToString("G16", CultureInfo.InvariantCulture);
            return Parses(text, value) ? text : value.ToString("G17", CultureInfo.InvariantCulture);

            bool Parses(string s, double expected)
                => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var back) && back.Equals(expected);
#endif
        }

        /// <summary>Refuses control characters in a name, where neither XML nor Excel has a way to write them.</summary>
        public static void EnsureNoControlCharacters(string value, string what, string parameterName)
        {
            foreach (var c in value)
                if (c < ' ' || char.IsSurrogate(c) && !IsPaired(value) || c == '\uFFFE' || c == '\uFFFF')
                    throw new ArgumentException($"The {what} holds the character U+{(int)c:X4}, which cannot be stored in a workbook.", parameterName);

            static bool IsPaired(string s)
            {
                for (var i = 0; i < s.Length; i++)
                {
                    if (!char.IsSurrogate(s[i])) continue;
                    if (!char.IsHighSurrogate(s[i]) || i + 1 == s.Length || !char.IsLowSurrogate(s[i + 1])) return false;
                    i++;
                }
                return true;
            }
        }

        /// <summary>
        /// Makes a string safe to hand to <see cref="System.Xml.XmlWriter"/> and faithful to Excel's own
        /// escaping convention for characters XML cannot carry.
        /// </summary>
        /// <remarks>
        /// XML 1.0 forbids control characters other than tab, LF and CR. Database exports contain them
        /// surprisingly often (form feeds, NULs from fixed-width fields). Rather than throwing, or writing a
        /// file Excel then declares corrupt, we apply the same <c>_xHHHH_</c> escape Excel itself uses, so
        /// Excel decodes the original character on load. A literal <c>_xHHHH_</c> sequence typed by a user
        /// is protected by escaping its underscore as <c>_x005F_</c>, again mirroring Excel. Lone surrogates
        /// (invalid UTF-16) are replaced with U+FFFD because they cannot be encoded at all.
        /// The fast path returns the original instance when nothing needs changing, which is the common case.
        /// </remarks>
        public static string Sanitize(string value)
        {
            var needsWork = false;
            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if (IsForbidden(c) || char.IsSurrogate(c) || (c == '_' && LooksLikeEscape(value, i)))
                {
                    needsWork = true;
                    break;
                }
            }
            if (!needsWork) return value;

            var sb = new StringBuilder(value.Length + 16);
            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if (IsForbidden(c))
                {
                    AppendEscape(sb, c);
                }
                else if (char.IsHighSurrogate(c) && i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]))
                {
                    sb.Append(c).Append(value[i + 1]);
                    i++;
                }
                else if (char.IsSurrogate(c))
                {
                    sb.Append('�');
                }
                else if (c == '_' && LooksLikeEscape(value, i))
                {
                    sb.Append("_x005F_");
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        /// <summary>Characters XML 1.0 cannot represent even when escaped as entities.</summary>
        private static bool IsForbidden(char c)
            => (c < 0x20 && c != '\t' && c != '\n' && c != '\r') || c == 0xFFFE || c == 0xFFFF;

        /// <summary>
        /// True when the text at <paramref name="i"/> would be read as an escape once written: <c>_xHHHH_</c> with four hex
        /// digits, where the closing underscore can also be the start of the escape written for a forbidden character.
        /// </summary>
        internal static bool LooksLikeEscape(string s, int i)
        {
            if (i + 6 >= s.Length) return false;
            if (s[i + 1] != 'x' && s[i + 1] != 'X') return false;
            for (var k = 2; k < 6; k++)
                if (!Uri.IsHexDigit(s[i + k])) return false;
            return s[i + 6] == '_' || IsForbidden(s[i + 6]);
        }

        private static void AppendEscape(StringBuilder sb, char c)
            => sb.Append("_x").Append(((int)c).ToString("X4", CultureInfo.InvariantCulture)).Append('_');

        /// <summary>
        /// Writes element text through an XML writer that leaves line breaks alone, with each carriage return as the
        /// character reference <c>&amp;#xD;</c>. A raw CR in an XML file is read back as LF (the parser normalises it,
        /// XML 1.0 section 2.11), so <c>"a\r\nb"</c> would come back as <c>"a\nb"</c>; the reference is the one spelling that
        /// keeps it. It is what an <see cref="XmlWriter"/> with <see cref="NewLineHandling.Entitize"/> writes in text, and
        /// is written here by hand because that setting also rewrites tabs and line feeds in attribute values, and
        /// nothing but cell text is meant to change. Text without a CR takes the plain <see cref="XmlWriter.WriteString"/> route.
        /// </summary>
        public static void WriteText(XmlWriter w, string text)
        {
            var at = text.IndexOf('\r');
            if (at < 0)
            {
                w.WriteString(text);
                return;
            }
            var start = 0;
            while (at >= 0)
            {
                if (at > start) w.WriteString(text.Substring(start, at - start));
                w.WriteRaw("&#xD;");
                start = at + 1;
                at = text.IndexOf('\r', start);
            }
            if (start < text.Length) w.WriteString(text.Substring(start));
        }

        /// <summary>True when a shared string needs <c>xml:space="preserve"</c> to survive a round trip.</summary>
        public static bool NeedsSpacePreserve(string value)
        {
            if (value.Length == 0) return false;
            return char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]);
        }

        /// <summary>
        /// Normalises a user colour ("#4F81BD", "4F81BD", "#FF4F81BD", "FF4F81BD") into the 8-digit
        /// <c>AARRGGBB</c> form SpreadsheetML expects. Six-digit input is treated as fully opaque.
        /// </summary>
        public static string NormalizeColor(string color, string parameterName)
        {
            if (color == null) throw new ArgumentNullException(parameterName);
            var hex = color.Trim();
            if (hex.StartsWith("#", StringComparison.Ordinal)) hex = hex.Substring(1);
            if (hex.Length != 6 && hex.Length != 8)
                throw new ArgumentException($"Colour '{color}' must be RRGGBB or AARRGGBB hex, optionally prefixed with '#'.", parameterName);
            for (var i = 0; i < hex.Length; i++)
                if (!Uri.IsHexDigit(hex[i]))
                    throw new ArgumentException($"Colour '{color}' contains a non-hex character.", parameterName);
            hex = hex.ToUpperInvariant();
            return hex.Length == 6 ? "FF" + hex : hex;
        }
    }
}
