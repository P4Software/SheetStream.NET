using System.Globalization;
using System.Text;

namespace SheetStream.Internal
{
    /// <summary>
    /// Moves the relative references of a formula, as Excel does when a formula is filled down. A file stores a formula that
    /// was filled down once, in its first cell, and the cells below only point at it; when that first cell is replaced they
    /// need the formula written out for their own place.
    /// </summary>
    internal static class FormulaShift
    {
        /// <summary>
        /// The formula as it reads that many rows and columns further on, or null when it holds anything this method cannot
        /// place with certainty. The caller then refuses the change: a formula that quietly reads other cells is worse.
        /// </summary>
        public static string? TryShift(string formula, int rows, int columns)
        {
            var sb = new StringBuilder(formula.Length + 8);
            var i = 0;
            while (i < formula.Length)
            {
                var c = formula[i];
                if (c == '"')
                {
                    var end = formula.IndexOf('"', i + 1);
                    if (end < 0) return null;
                    sb.Append(formula, i, end + 1 - i); // A doubled quote is simply read as two texts.
                    i = end + 1;
                }
                else if (c == '\'')
                {
                    // A quoted sheet name, or two of them ('Jan 1:Dec 1'!A1 is one). It must lead to a reference.
                    var end = formula.IndexOf('\'', i + 1);
                    while (end > 0 && end + 1 < formula.Length && formula[end + 1] == '\'') end = formula.IndexOf('\'', end + 2);
                    if (end < 0 || end + 1 == formula.Length || formula[end + 1] != '!') return null;
                    sb.Append(formula, i, end + 2 - i);
                    i = end + 2;
                }
                else if (c == '[')
                {
                    // Columns of a table ([[#This Row],[Qty]]) or another workbook ([1]Sheet1!A1): neither moves.
                    var end = SkipBrackets(formula, i);
                    if (end < 0) return null;
                    sb.Append(formula, i, end + 1 - i);
                    i = end + 1;
                }
                else if (c == '#' && i + 1 < formula.Length && char.IsLetter(formula[i + 1]))
                {
                    // An error value, #N/A or #REF!. (Behind a reference, # is the spill operator and stands alone.)
                    var end = i + 1;
                    while (end < formula.Length && (char.IsLetterOrDigit(formula[end]) || formula[end] == '/' || formula[end] == '_')) end++;
                    if (end < formula.Length && (formula[end] == '!' || formula[end] == '?')) end++;
                    if (end < formula.Length && IsTokenChar(formula[end])) return null; // #REF!A1
                    sb.Append(formula, i, end - i);
                    i = end;
                }
                else if (IsTokenChar(c))
                {
                    var end = i;
                    while (end < formula.Length && IsTokenChar(formula[end])) end++;
                    if (!AppendToken(sb, formula, i, end, rows, columns)) return null;
                    i = end;
                }
                else
                {
                    sb.Append(c);
                    i++;
                }
            }
            return sb.ToString();
        }

        private static bool IsTokenChar(char c) => char.IsLetterOrDigit(c) || c == '$' || c == '_' || c == '.' || c == '\\' || c == '?' || c > 127;

        private static int SkipBrackets(string s, int open)
        {
            var depth = 0;
            for (var i = open; i < s.Length; i++)
            {
                if (s[i] == '\'') i++; // Escapes the next character inside brackets.
                else if (s[i] == '[') depth++;
                else if (s[i] == ']' && --depth == 0) return i;
            }
            return -1;
        }

        private static bool AppendToken(StringBuilder sb, string s, int start, int end, int rows, int columns)
        {
            var next = end < s.Length ? s[end] : '\0';
            var before = start > 0 ? s[start - 1] : '\0';
            // A function, a sheet, a table, or the first of two sheets (Jan:Mar!A1).
            if (next == '(' || next == '!' || next == '[' || (next == ':' && LeadsToSheet(s, end + 1)))
            {
                sb.Append(s, start, end - start);
                return true;
            }

            var i = start;
            var fixedColumn = i < end && s[i] == '$';
            if (fixedColumn) i++;
            var column = 0;
            var letters = 0;
            while (i < end && letters < 4 && ((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z')))
            {
                column = column * 26 + ((s[i] & ~0x20) - 'A' + 1);
                letters++;
                i++;
            }
            var fixedRow = letters > 0 && i < end && s[i] == '$';
            if (fixedRow) i++;
            var digitsAt = i;
            long row = 0;
            while (i < end && i - digitsAt < 8 && s[i] >= '0' && s[i] <= '9') row = row * 10 + (s[i++] - '0');
            var digits = i - digitsAt;
            var whole = i == end;
            var inRange = next == ':' || before == ':';

            if (whole && letters > 0 && letters < 4 && digits > 0 && column <= CellReference.MaxColumns && row >= 1 && row <= CellReference.MaxRows)
            {
                if (!fixedColumn) column += columns;
                if (!fixedRow) row += rows;
                if (column < 1 || column > CellReference.MaxColumns || row < 1 || row > CellReference.MaxRows) return false;
                if (fixedColumn) sb.Append('$');
                sb.Append(CellReference.ColumnLetters(column));
                if (fixedRow) sb.Append('$');
                sb.Append(row.ToString(CultureInfo.InvariantCulture));
                return true;
            }
            if (inRange && whole && letters > 0 && letters < 4 && digits == 0 && !fixedRow && column <= CellReference.MaxColumns)
            {
                // Whole columns, A:C. A name of up to three letters looks the same, and only the other side tells.
                if (!OtherSideIs(s, start, end, letter: true)) return false;
                if (!fixedColumn) column += columns;
                if (column < 1 || column > CellReference.MaxColumns) return false;
                if (fixedColumn) sb.Append('$');
                sb.Append(CellReference.ColumnLetters(column));
                return true;
            }
            if (inRange && whole && letters == 0 && digits > 0)
            {
                if (!OtherSideIs(s, start, end, letter: false)) return false;
                if (!fixedColumn) row += rows; // The $ in front belongs to the row here.
                if (row < 1 || row > CellReference.MaxRows) return false;
                if (fixedColumn) sb.Append('$');
                sb.Append(row.ToString(CultureInfo.InvariantCulture));
                return true;
            }
            if (s.IndexOf('$', start, end - start) >= 0) return false;
            sb.Append(s, start, end - start); // A number, a name, TRUE.
            return true;
        }

        private static bool LeadsToSheet(string s, int i)
        {
            while (i < s.Length && IsTokenChar(s[i])) i++;
            return i < s.Length && s[i] == '!';
        }

        /// <summary>True when the token on the other side of the colon is also only a column (letters) or only a row (digits).</summary>
        private static bool OtherSideIs(string s, int start, int end, bool letter)
        {
            int from, to;
            if (end < s.Length && s[end] == ':')
            {
                from = to = end + 1;
                while (to < s.Length && IsTokenChar(s[to])) to++;
                if (to < s.Length && s[to] == '(') return false;
            }
            else
            {
                from = to = start - 1;
                while (from > 0 && IsTokenChar(s[from - 1])) from--;
            }
            if (from < to && s[from] == '$') from++;
            if (from == to || to - from > (letter ? 3 : 7)) return false;
            for (var i = from; i < to; i++)
                if (letter ? !((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z')) : s[i] < '0' || s[i] > '9') return false;
            return true;
        }
    }
}
