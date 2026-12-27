using System;
using System.IO;
using System.Linq;

namespace SheetStream.Internal
{
    /// <summary>Questions about paths that depend on the file system and not only on the text.</summary>
    internal static class FilePaths
    {
        /// <summary>
        /// True when both paths name one file. <c>Budget.xlsx</c> and <c>budget.xlsx</c> are one file in most folders on Windows
        /// and macOS and two on Linux, and either system can be set the other way per folder, so for names that differ only in
        /// case the folder is asked.
        /// </summary>
        public static bool AreSame(string input, string output)
        {
            input = Path.GetFullPath(input);
            output = Path.GetFullPath(output);
            if (string.Equals(input, output, StringComparison.Ordinal)) return true;
            if (!string.Equals(input, output, StringComparison.OrdinalIgnoreCase)) return false;
            if (!File.Exists(output)) return false; // The input exists, so a name that finds nothing is another file.
            try
            {
                // Both names exist. They are two files when some folder on the way lists both spellings.
                for (string? a = input, b = output; a != null && b != null; a = Path.GetDirectoryName(a), b = Path.GetDirectoryName(b))
                {
                    var name = Path.GetFileName(a);
                    var other = Path.GetFileName(b);
                    var folder = Path.GetDirectoryName(b);
                    if (name == other || folder == null) continue;
                    var names = Directory.EnumerateFileSystemEntries(folder).Select(Path.GetFileName).Where(n => n == name || n == other);
                    if (names.Distinct(StringComparer.Ordinal).Count() == 2) return false;
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                // A folder that cannot be listed: take the names as they compare on Windows.
            }
            return true;
        }

        /// <summary>
        /// Gives the new file the permissions of the one it will replace, on systems where a rename does not keep them: a workbook
        /// that only its owner could read stays that way.
        /// </summary>
        public static void CopyPermissions(string existing, string replacement)
        {
#if NET8_0_OR_GREATER
            if (OperatingSystem.IsWindows() || !File.Exists(existing)) return;
            try { File.SetUnixFileMode(replacement, File.GetUnixFileMode(existing)); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { } // A file system without permissions.
#endif
        }
    }
}
