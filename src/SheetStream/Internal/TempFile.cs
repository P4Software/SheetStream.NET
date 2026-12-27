using System.IO;
using System.Runtime.InteropServices;

namespace SheetStream.Internal
{
    /// <summary>
    /// The temporary files a workbook goes through: an upload too large for memory, and the rows of a sheet whose columns are
    /// fitted to their content. They hold the user's data, so on systems with one temporary folder for everybody (Linux, macOS)
    /// only the owner may read them. Each deletes itself when it is closed.
    /// </summary>
    internal static class TempFile
    {
        public static FileStream Create(bool asynchronous = false)
        {
            var options = FileOptions.DeleteOnClose | (asynchronous ? FileOptions.Asynchronous : FileOptions.None);
            var windows = RuntimeInformation.IsOSPlatform(OSPlatform.Windows);
#if !NET8_0_OR_GREATER
            // The only way to get an owner-only file on .NET 6, 7 and Mono. On .NET Framework it stops at 65,535 files in a
            // folder, but there the folder already belongs to the user.
            if (!windows) return new FileStream(Path.GetTempFileName(), FileMode.Create, FileAccess.ReadWrite, FileShare.None, 1 << 16, options);
#endif
            var path = Path.Combine(Path.GetTempPath(), "sheetstream-" + Path.GetRandomFileName());
#if NET8_0_OR_GREATER
            if (!windows)
                return new FileStream(path, new FileStreamOptions
                {
                    Mode = FileMode.CreateNew, Access = FileAccess.ReadWrite, Share = FileShare.None, BufferSize = 1 << 16, Options = options,
                    UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite,
                });
#endif
            return new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16, options);
        }
    }
}
