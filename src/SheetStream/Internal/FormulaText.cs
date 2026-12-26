using System;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>Checks and searches formula text without parsing it as a formula.</summary>
    internal static class FormulaText
    {
        /// <summary>
        /// Refuses a formula that separates arguments with <c>;</c>, as Excel shows them where the comma is the decimal
        /// sign. Files always hold the English form, and Excel cannot open a workbook with the other one. A semicolon is
        /// fine inside text, a quoted sheet name, a column name in brackets and an array constant (<c>{1;2}</c>).
        /// </summary>
        public static void EnsureCommaSeparators(string formula, string parameterName)
        {
            if (formula.IndexOf(';') < 0) return; // Nearly every formula.
            var braces = 0;
            for (var i = 0; i < formula.Length; i++)
            {
                switch (formula[i])
                {
                    case '"':
                    case '\'':
                        // A doubled quote closes and reopens, which comes to the same. An unfinished one runs to the end.
                        i = formula.IndexOf(formula[i], i + 1);
                        if (i < 0) return;
                        break;
                    case '[':
                        i = SkipBrackets(formula, i);
                        break;
                    case '{': braces++; break;
                    case '}': braces--; break;
                    case ';' when braces <= 0:
                        var shown = formula.Length > 100 ? formula.Substring(0, 100) + "..." : formula;
                        throw new ArgumentException($"The formula '{shown}' separates arguments with ';', and Excel cannot open a workbook that holds it. A file stores formulas in English form, whatever the language of Excel: ',' between arguments, '.' in decimal numbers and English function names, as in SUM(A1,B1). Excel shows them in the user's own form.", parameterName);
                }
            }
        }

        /// <summary>Index of the bracket that closes the one at <paramref name="open"/>. Inside brackets an apostrophe escapes the next character.</summary>
        private static int SkipBrackets(string formula, int open)
        {
            var depth = 0;
            for (var i = open; i < formula.Length; i++)
            {
                var c = formula[i];
                if (c == '\'') i++;
                else if (c == '[') depth++;
                else if (c == ']' && --depth == 0) return i;
            }
            return formula.Length;
        }

        /// <summary>
        /// Calls <paramref name="map"/> with the table and column of every structured reference (<c>Sales[Qty]</c>,
        /// <c>Sales[[#This Row],[Qty]]</c>) and puts the name it returns in place of the column's; null leaves it alone.
        /// Files always name the table, also in formulas inside it. References into other workbooks are left out.
        /// </summary>
        public static string MapColumns(string formula, Func<string, string, string?> map)
        {
            if (formula.IndexOf('[') < 0) return formula; // Nearly every formula.
            StringBuilder? result = null;
            var copied = 0;
            for (var i = 0; i < formula.Length; i++)
            {
                var c = formula[i];
                if (c == '"' || c == '\'')
                {
                    i = formula.IndexOf(c, i + 1);
                    if (i < 0) break;
                    continue;
                }
                if (c != '[') continue;

                var end = SkipBrackets(formula, i);
                var start = i;
                while (start > copied && IsNameChar(formula[start - 1])) start--;
                if (start < i && (start == 0 || formula[start - 1] != '!'))
                {
                    var table = formula.Substring(start, i - start);
                    var from = -1; // Start of the innermost bracket's content, where the column names are.
                    for (var j = i; j <= end && j < formula.Length; j++)
                    {
                        if (formula[j] == '\'') j++;
                        else if (formula[j] == '[') from = j + 1;
                        else if (formula[j] == ']' && from >= 0)
                        {
                            if (j > from && formula[from] != '#' && map(table, Unescape(formula, from, j)) is string name)
                            {
                                (result ??= new StringBuilder()).Append(formula, copied, from - copied);
                                AppendEscaped(result, name);
                                copied = j;
                            }
                            from = -1;
                        }
                    }
                }
                i = end;
            }
            return result == null ? formula : result.Append(formula, copied, formula.Length - copied).ToString();
        }

        private static bool IsNameChar(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\';

        private static string Unescape(string s, int from, int to)
        {
            var sb = new StringBuilder(to - from);
            for (var i = from; i < to; i++)
            {
                if (s[i] == '\'' && i + 1 < to) i++;
                sb.Append(s[i]);
            }
            return sb.ToString();
        }

        private static void AppendEscaped(StringBuilder sb, string column)
        {
            foreach (var c in column)
            {
                if (c == '[' || c == ']' || c == '#' || c == '\'') sb.Append('\'');
                sb.Append(c);
            }
        }
    }
}
