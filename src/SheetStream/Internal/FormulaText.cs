using System;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>Checks and searches formula text without parsing it as a formula.</summary>
    internal static class FormulaText
    {
        /// <summary>The longest formula Excel opens, in a cell or a rule, without the equals sign.</summary>
        public const int MaxLength = 8192;

        /// <summary>The longest formula of a defined name, one less than in a cell.</summary>
        public const int MaxNameLength = 8191;

        /// <summary>Refuses a formula that is too long for Excel, which would not open the workbook at all.</summary>
        public static void EnsureFits(string formula, int max, string parameterName)
        {
            var end = formula.Length;
            while (end > 0 && char.IsWhiteSpace(formula[end - 1])) end--;
            var start = 0;
            while (start < end && char.IsWhiteSpace(formula[start])) start++;
            if (start < end && formula[start] == '=') start++;
            if (end - start > max)
                throw new ArgumentException($"The formula has {end - start:N0} characters, and Excel cannot open a workbook with one of more than {max:N0}. Put parts of it in cells of their own.", parameterName);
        }

        /// <summary>
        /// Refuses the mistakes in a formula that can be told without knowing its functions and that Excel cannot open a
        /// workbook with: <c>;</c> between arguments and a decimal comma, which is how Excel shows formulas in many
        /// languages, parentheses, braces, brackets or quotes that do not pair up, and operators or values with nothing between or
        /// beside them (<c>A1+</c>, <c>A1**B1</c>, <c>A1 5</c>). (A defined name with some of these does open, but as <c>#REF!</c>.) A decimal comma directly inside a function's parentheses cannot be
        /// told from two arguments: <c>SUM(A1*1,21)</c> is a valid formula with another meaning.
        /// </summary>
        /// <remarks>Runs for every formula written, so it allocates nothing.</remarks>
        public static void EnsureWellFormed(string formula, string parameterName)
        {
            if (formula.Length > MaxLength) EnsureFits(formula, MaxLength, parameterName);
            // One bit for each open parenthesis, the innermost lowest: set when it only groups, clear when it holds the
            // arguments of a function. Beyond 64 levels the outermost are taken for functions, where every comma is fine.
            ulong groups = 0;
            var depth = 0;
            // What stands before the current position: Value, '(' or ',' (or nothing yet), or the operator that waits for a value.
            const char Value = 'v';
            const char Nothing = '\0';
            var last = Nothing;
            // The caller may still have the "=" people type in front, and Excel forgives a second one.
            var start = 0;
            for (var equals = 0; start < formula.Length && (char.IsWhiteSpace(formula[start]) || (formula[start] == '=' && equals++ < 2)); start++) { }
            for (var i = start; i < formula.Length; i++)
            {
                switch (formula[i])
                {
                    case '"':
                    case '\'':
                        // A doubled quote closes and reopens, which comes to the same.
                        var quote = formula[i];
                        if (quote == '"' && last == Value && formula[i - 1] != '"') RefuseMissingOperator(formula, i, parameterName);
                        last = Value;
                        i = formula.IndexOf(quote, i + 1);
                        if (i < 0) Refuse(formula, quote == '"' ? "has a text without its closing \"" : "has a sheet name without its closing '", parameterName);
                        break;
                    case '[':
                        i = SkipBrackets(formula, i);
                        last = Value;
                        if (i >= formula.Length) Refuse(formula, "is missing a closing ]", parameterName);
                        break;
                    case '{':
                        // An array constant: only values, with separators of its own.
                        if (last == Value) RefuseMissingOperator(formula, i, parameterName);
                        last = Value;
                        i = SkipArray(formula, i);
                        if (i >= formula.Length) Refuse(formula, "is missing a closing }", parameterName);
                        break;
                    case ']':
                    case '}':
                        Refuse(formula, $"has a {formula[i]} that closes nothing", parameterName);
                        break;
                    case '(':
                        // LAMBDA(...)(5) calls what the first parentheses return.
                        var calls = i > 0 && (IsNameChar(formula[i - 1]) || formula[i - 1] == ')');
                        if (!calls && NextIs(formula, i + 1, ')')) Refuse(formula, "has parentheses with nothing in them", parameterName);
                        groups = groups << 1 | (calls ? 0UL : 1UL);
                        depth++;
                        last = '(';
                        break;
                    case ')':
                        if (depth-- == 0) Refuse(formula, "has a ) that closes nothing", parameterName);
                        if (IsOperator(last) || (last == ',' && (groups & 1) != 0)) RefuseMissingValue(formula, "after", last, parameterName);
                        last = Value;
                        groups >>= 1;
                        break;
                    case ';':
                        RefuseForm(formula, "separates arguments with ';'", parameterName);
                        break;
                    case ',':
                        // Outside a function's arguments a comma joins ranges, as in LARGE((A1:B1,A2:B2),1). Numbers cannot be joined.
                        if ((depth == 0 || (groups & 1) != 0) && (NumberEndsAt(formula, i - 1) || NumberStartsAt(formula, i + 1)))
                            RefuseForm(formula, "has a comma next to a number outside the arguments of a function, as in 1,21 for 1.21", parameterName);
                        if (IsOperator(last)) RefuseMissingValue(formula, "after", last, parameterName);
                        // A function can leave an argument out, IF(A1>0,,5); ranges cannot be joined with nothing.
                        if (last != Value && (depth == 0 || (groups & 1) != 0)) RefuseMissingValue(formula, "before", ',', parameterName);
                        last = ',';
                        break;
                    case '+':
                    case '-':
                        // Also signs, of which there can be several: A1*-1, --A1.
                        if (last == ':') RefuseMissingValue(formula, "after", last, parameterName);
                        last = formula[i];
                        break;
                    case '@': // Before a value: "this row only".
                        last = '@';
                        break;
                    case '%':
                        if (last != Value) RefuseMissingValue(formula, "before", '%', parameterName);
                        break;
                    case '*':
                    case '/':
                    case '^':
                    case '&':
                    case '=':
                    case '<':
                    case '>':
                    case ':':
                        if (last != Value)
                        {
                            if (IsOperator(last)) RefuseMissingValue(formula, "after", last, parameterName);
                            RefuseMissingValue(formula, "before", formula[i], parameterName);
                        }
                        last = formula[i];
                        // <=, >= and <> are one operator, but only without a space inside.
                        if (i + 1 < formula.Length && ((last == '<' && (formula[i + 1] == '=' || formula[i + 1] == '>')) || (last == '>' && formula[i + 1] == '='))) i++;
                        break;
                    default:
                        // Part of a number, a name or a reference.
                        if (char.IsWhiteSpace(formula[i])) break;
                        if (last == Value && StartsWithoutOperator(formula, i)) RefuseMissingOperator(formula, i, parameterName);
                        last = Value;
                        break;
                }
            }
            if (depth > 0) Refuse(formula, depth == 1 ? "is missing a closing )" : $"is missing {depth} closing )", parameterName);
            if (IsOperator(last) || last == ',') RefuseMissingValue(formula, "after", last, parameterName);
            if (last == Nothing && formula.IndexOf('=') >= 0) Refuse(formula, "is empty", parameterName);
        }

        private static bool IsOperator(char c) => c != 'v' && c != '(' && c != ',' && c != '\0';

        /// <summary>
        /// True when the character continues neither the word before it nor an intersection of ranges (<c>A1:B1 B1:C1</c>):
        /// it follows a text, a percentage, an array or a parenthesis directly, or is a number after a space.
        /// </summary>
        private static bool StartsWithoutOperator(string s, int i)
        {
            var before = s[i - 1];
            if (before == '"' || before == ')' || before == '}' || before == '%') return s[i] != '!' && s[i] != '#';
            if (!char.IsWhiteSpace(before) || !NumberStartsAt(s, i)) return false;
            // 1 1/2 is one and a half.
            var end = i;
            while (end < s.Length && IsDigit(s[end])) end++;
            return !(end < s.Length && s[end] == '/' && NumberEndsAt(s, i - 1));
        }

        private static void RefuseMissingValue(string formula, string side, char symbol, string parameterName)
            => Refuse(formula, $"has no value {side} the {symbol}", parameterName);

        private static void RefuseMissingOperator(string formula, int position, string parameterName)
            => Refuse(formula, $"has two values with no operator between them, at character {position + 1}", parameterName);

        private static void RefuseForm(string formula, string problem, string parameterName)
            => throw new ArgumentException($"The formula '{Shorten(formula)}' {problem}, and Excel cannot open a workbook that holds it. A file stores formulas in English form, whatever the language of Excel: ',' between arguments, '.' in decimal numbers and English function names, as in SUM(A1,B1)*1.21. Excel shows them in the user's own form.", parameterName);

        private static void Refuse(string formula, string problem, string parameterName)
            => throw new ArgumentException($"The formula '{Shorten(formula)}' {problem}. Excel cannot use it, and in most places cannot open the workbook that holds it.", parameterName);

        private static string Shorten(string formula) => formula.Length > 100 ? formula.Substring(0, 100) + "..." : formula;

        private static bool NextIs(string s, int i, char wanted)
        {
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            return i < s.Length && s[i] == wanted;
        }

        private static bool IsDigit(char c) => c >= '0' && c <= '9';

        /// <summary>True when the word that starts at or after a position is a number: it begins with a digit, which no name does, and is not a row (<c>2:2</c>).</summary>
        private static bool NumberStartsAt(string s, int i)
        {
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            if (i >= s.Length || !(IsDigit(s[i]) || (s[i] == '.' && i + 1 < s.Length && IsDigit(s[i + 1])))) return false;
            while (i < s.Length && IsNameChar(s[i])) i++;
            return i >= s.Length || s[i] != ':';
        }

        /// <summary>The same for the word that ends at or before a position.</summary>
        private static bool NumberEndsAt(string s, int i)
        {
            while (i >= 0 && char.IsWhiteSpace(s[i])) i--;
            var end = i;
            while (i >= 0 && IsNameChar(s[i])) i--;
            if (i == end || !(IsDigit(s[i + 1]) || (s[i + 1] == '.' && i + 2 <= end && IsDigit(s[i + 2])))) return false;
            return i < 0 || (s[i] != ':' && s[i] != '$' && s[i] != '!'); // 1:1, $1:$1
        }

        /// <summary>Index of the brace that closes the array constant at <paramref name="open"/>, or the length when there is none.</summary>
        private static int SkipArray(string formula, int open)
        {
            for (var i = open + 1; i < formula.Length; i++)
            {
                if (formula[i] == '}') return i;
                if (formula[i] != '"') continue;
                i = formula.IndexOf('"', i + 1);
                if (i < 0) break;
            }
            return formula.Length;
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
