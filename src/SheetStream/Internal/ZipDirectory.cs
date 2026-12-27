using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;

namespace SheetStream.Internal
{
    /// <summary>Opens a zip archive for reading and makes sure a damaged one is reported at once, as damage.</summary>
    internal static class ZipDirectory
    {
        /// <summary>
        /// Opens <paramref name="stream"/> as a zip archive and reads its directory. The stream is left open
        /// when the archive is disposed.
        /// </summary>
        /// <remarks>
        /// Modern .NET reads the directory in the constructor and reports a broken one as
        /// <see cref="InvalidDataException"/>. .NET Framework reads it on first use, long after the
        /// constructor returned, and reports some kinds of damage as <see cref="ArgumentException"/> (an
        /// entry name with a character Windows does not allow in a path) or <see cref="IOException"/> (a
        /// directory that runs past the end of the file). Reading the directory here, inside one place that
        /// translates those, gives every runtime the same behaviour and callers the one exception type they
        /// are told to expect.
        /// </remarks>
        public static ZipArchive Open(Stream stream)
        {
            ZipArchive? archive = null;
            try
            {
                archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
                _ = archive.Entries.Count;
                return archive;
            }
            catch (Exception ex) when (ex is ArgumentException || ex is IOException || ex is NotSupportedException)
            {
                // IOException covers EndOfStreamException. InvalidDataException is not caught: it is already
                // the right type and passes through with its own message.
                archive?.Dispose();
                throw new InvalidDataException("The file is not a valid zip package: its directory of parts could not be read. The file is damaged.", ex);
            }
        }

        internal const string BinaryWorkbook = "The file is a binary workbook (.xlsb), which is not supported. Open it in Excel and save it as .xlsx.";

        /// <summary>
        /// What to tell someone whose file is not a zip package. The first bytes identify the usual wrong uploads: old .xls
        /// files and workbooks with a password are both OLE compound files, told apart by the names in their directory.
        /// </summary>
        public static string WhyNotAWorkbook(Stream stream)
        {
            const string start = "The file is not an .xlsx workbook";
            try
            {
                if (stream.Length == 0) return "The file is empty.";
                stream.Position = 0;
                var head = new byte[512];
                var n = Fill(stream, head);
                if (n >= 4 && head[0] == 'P' && head[1] == 'K') return start + ": its zip package is damaged or incomplete.";
                if (n < 8 || head[0] != 0xD0 || head[1] != 0xCF || head[2] != 0x11 || head[3] != 0xE0)
                    return start + ", whatever its extension says. If it is a text file (.csv), open it in Excel and save it as .xlsx.";
                if (n == head.Length)
                {
                    // [MS-CFB]: the sector size is a power of two at offset 30, the first sector of the directory is at 48.
                    var shift = head[30];
                    var sector = BitConverter.ToInt32(head, 48);
                    if ((shift == 9 || shift == 12) && sector >= 0)
                    {
                        stream.Position = ((long)sector + 1) << shift;
                        var directory = new byte[1 << shift];
                        var names = System.Text.Encoding.Unicode.GetString(directory, 0, Fill(stream, directory) & ~1);
                        if (names.Contains("Encrypt")) return "The workbook is protected with a password to open it. Open it in Excel, remove the password and save it again.";
                        if (names.Contains("Workbook") || names.Contains("Book")) return "The file is an old Excel workbook (.xls), which is not supported. Open it in Excel and save it as .xlsx.";
                    }
                }
                return start + ". It is an old Office file (.xls), or a workbook protected with a password. Open it in Excel and save it as .xlsx, without a password.";
            }
            catch (Exception ex) when (ex is IOException || ex is NotSupportedException || ex is ArgumentException)
            {
                return start + ".";
            }

            static int Fill(Stream s, byte[] buffer)
            {
                int total = 0, read;
                while (total < buffer.Length && (read = s.Read(buffer, total, buffer.Length - total)) > 0) total += read;
                return total;
            }
        }

        /// <summary>Most parts a workbook may have. Genuine ones have tens, or a few thousand with many images and charts.</summary>
        private const int MaxParts = 100_000;

        /// <summary>
        /// Refuses directories no honest program writes: too many parts, two parts with one name, and parts that together
        /// are larger than the file. The last means several names point at one compressed block, with which a small file
        /// could be made to unpack over and over. Called once for each workbook that is opened.
        /// </summary>
        public static void Check(ZipArchive archive, long fileLength)
        {
            var entries = archive.Entries;
            if (entries.Count > MaxParts)
                throw new InvalidDataException($"The file lists {entries.Count:N0} parts, more than the {MaxParts:N0} a workbook may have. It is damaged or not a genuine workbook.");
            var names = new HashSet<string>(StringComparer.Ordinal);
            long packed = 0;
            foreach (var entry in entries)
            {
                packed += entry.CompressedLength;
                if (packed > fileLength)
                    throw new InvalidDataException("The parts of the file overlap: together they are larger than the file. It is damaged or was built to waste processing time.");
                if (entry.FullName.EndsWith("/", StringComparison.Ordinal)) continue; // A folder entry carries nothing.
                if (!names.Add(entry.FullName))
                    throw new InvalidDataException($"The file contains more than one part named '{Reading.ReadContext.Describe(entry.FullName, 60)}'. It is damaged or not a genuine workbook.");
            }
        }

        /// <summary>The entry of a part. Part names do not depend on case, so a name that differs only in that is found too.</summary>
        public static ZipArchiveEntry? Find(ZipArchive archive, string part)
        {
            var entry = archive.GetEntry(part);
            if (entry != null) return entry;
            foreach (var candidate in archive.Entries)
                if (string.Equals(candidate.FullName, part, StringComparison.OrdinalIgnoreCase)) return candidate;
            return null;
        }
    }
}