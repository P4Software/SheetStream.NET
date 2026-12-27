using System;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>
    /// Turns what people and databases call a link into what a workbook can store, which is a URI. Excel does the same when
    /// such a link is typed into it: it escapes what a URI cannot carry and accepts Windows paths.
    /// </summary>
    internal static class LinkTarget
    {
        /// <summary>The longest target Excel opens. With a longer one it reports the file as damaged.</summary>
        internal const int MaxLength = 8192;

        private static readonly char[] NeverAllowed = " \"<>\\^`{|}".ToCharArray();

        /// <summary>The target to store for <paramref name="url"/>. What is a well-formed URI already is returned unchanged.</summary>
        public static string Normalize(string url, string parameterName)
        {
            var target = url.Trim();
            // .NET Framework calls an address with a space well formed when it also has letters outside ASCII.
            if (!Uri.IsWellFormedUriString(target, UriKind.RelativeOrAbsolute) || target.IndexOfAny(NeverAllowed) >= 0)
            {
                if (IsRootedWindowsPath(target))
                {
                    target = (target[1] == ':' ? "file:///" : "file:") + Escape(target.Replace('\\', '/'), 0, isPath: true);
                }
                else if (HasScheme(target))
                {
                    if (!Uri.TryCreate(target, UriKind.Absolute, out _))
                        throw new ArgumentException($"'{Shown(url)}' is not a link that can be stored: what follows '{target.Substring(0, target.IndexOf(':') + 1)}' is not a valid address.", parameterName);
                    // The host is left alone: brackets are part of an IPv6 address.
                    var host = target.IndexOf("://", StringComparison.Ordinal);
                    var path = host < 0 ? 0 : target.IndexOfAny(new[] { '/', '?', '#' }, host + 3);
                    target = path < 0 ? target : target.Substring(0, path) + Escape(target, path, isPath: false);
                }
                else target = Escape(target.Replace('\\', '/'), 0, isPath: target.IndexOf('\\') >= 0);
            }
            if (target.Length > MaxLength)
                throw new ArgumentException($"The link '{Shown(url)}' has {target.Length:N0} characters once encoded. Excel cannot open a workbook with a link of more than {MaxLength:N0}.", parameterName);
            return target;
        }

        private static bool IsRootedWindowsPath(string s)
            => s.StartsWith("\\\\", StringComparison.Ordinal)
               || s.Length > 2 && s[1] == ':' && (s[2] == '\\' || s[2] == '/') && IsLetter(s[0]);

        /// <summary>True for <c>scheme:</c> at the start. One letter is a drive, not a scheme.</summary>
        private static bool HasScheme(string s)
        {
            var colon = s.IndexOf(':');
            if (colon < 2 || !IsLetter(s[0])) return false;
            for (var i = 1; i < colon; i++)
                if (!IsLetter(s[i]) && !(s[i] >= '0' && s[i] <= '9') && s[i] != '+' && s[i] != '-' && s[i] != '.') return false;
            return true;
        }

        private static bool IsLetter(char c) => (c | 0x20) >= 'a' && (c | 0x20) <= 'z';

        /// <summary>
        /// Escapes what a link cannot carry. Letters outside ASCII stay as they are, as in the files Excel writes: it does
        /// not decode them as UTF-8 in the path of a file, so an encoded one would point at another name. In a path
        /// (<paramref name="isPath"/>) <c>%</c> and <c>#</c> are part of the name; elsewhere they have their meaning in a URL.
        /// </summary>
        private static string Escape(string s, int start, bool isPath)
        {
            var sb = new StringBuilder(s.Length + 16);
            for (var i = start; i < s.Length; i++)
            {
                var c = s[i];
                if (c == '%') sb.Append(!isPath && i + 2 < s.Length && Uri.IsHexDigit(s[i + 1]) && Uri.IsHexDigit(s[i + 2]) ? "%" : "%25");
                else if (c == '#' && isPath) sb.Append("%23");
                else if (c < 0x80) sb.Append(c > ' ' && c < 0x7F && "\"<>[]\\^`{|}".IndexOf(c) < 0 ? c.ToString() : Uri.HexEscape(c));
                else if (char.IsHighSurrogate(c) && i + 1 < s.Length && char.IsLowSurrogate(s[i + 1])) sb.Append(c).Append(s[++i]);
                else if (char.IsSurrogate(c)) sb.Append('\uFFFD');
                else if (char.IsWhiteSpace(c) || char.IsControl(c) || c >= '\uFFFE') sb.Append(Uri.EscapeDataString(c.ToString()));
                else sb.Append(c);
            }
            return sb.ToString();
        }

        private static string Shown(string url) => url.Length <= 200 ? url : url.Substring(0, 200) + "...";
    }
}
