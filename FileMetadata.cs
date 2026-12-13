using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;

namespace DocxAttachmentManager
{
    internal sealed class FileMetadata
    {
        private const FileAttributes PreservedAttributes = FileAttributes.Archive | FileAttributes.Hidden |
            FileAttributes.NotContentIndexed | FileAttributes.ReadOnly | FileAttributes.System;
        private const int ReplaceExisting = 1;

        private readonly DateTime created;
        private readonly DateTime modified;
        private readonly DateTime accessed;
        private readonly FileAttributes attributes;

        internal FileMetadata(string source)
        {
            var file = new FileInfo(source);
            attributes = file.Attributes & PreservedAttributes;
            created = file.CreationTimeUtc;
            modified = file.LastWriteTimeUtc;
            accessed = file.LastAccessTimeUtc;
        }

        internal string Export(string processed, string destination)
        {
            destination = Path.GetFullPath(destination);
            string staging = Path.Combine(Path.GetDirectoryName(destination), Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.Copy(processed, staging);
                if (!MoveFileEx(staging, destination, ReplaceExisting))
                    throw new IOException("Could not save the exported file.", new Win32Exception(Marshal.GetLastWin32Error()));
                return RestoreExportedMetadata(destination);
            }
            finally
            {
                if (File.Exists(staging))
                {
                    File.SetAttributes(staging, FileAttributes.Normal);
                    File.Delete(staging);
                }
            }
        }

        private string RestoreExportedMetadata(string path)
        {
            try
            {
                var currentAttributes = File.GetAttributes(path);
                var exportAttributes = attributes == 0 ? FileAttributes.Normal : attributes;
                if ((currentAttributes & FileAttributes.ReadOnly) != 0)
                {
                    var writable = currentAttributes & PreservedAttributes & ~FileAttributes.ReadOnly;
                    File.SetAttributes(path, writable == 0 ? FileAttributes.Normal : writable);
                }
                try
                {
                    // Apply the timestamps to the final name, after the filesystem rename.
                    File.SetCreationTimeUtc(path, created);
                    File.SetLastWriteTimeUtc(path, modified);
                    File.SetLastAccessTimeUtc(path, accessed);
                }
                finally
                {
                    File.SetAttributes(path, exportAttributes);
                }

                var result = new FileInfo(path);
                if (result.CreationTimeUtc == created && result.LastWriteTimeUtc == modified &&
                    result.LastAccessTimeUtc == accessed && (result.Attributes & PreservedAttributes) == attributes)
                    return null;

                return "The destination filesystem did not retain all source timestamps or flags.";
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException)
            {
                return "Could not restore or verify Windows file metadata. " + error.Message;
            }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileEx(string existingFile, string newFile, int flags);
    }
}
