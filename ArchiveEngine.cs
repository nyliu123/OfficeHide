using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Security.Cryptography;

namespace DocxAttachmentManager
{

public sealed class OptimizationResult
{
    public string Path { get; set; }
    public long OriginalSize { get; set; }
    public long Size { get; set; }
    public string Log { get; set; }
    internal OfficePackageFormat Format { get; set; }
    internal FileMetadata Metadata { get; set; }
    public OptimizationResult() {}
    public OptimizationResult(string Path, long OriginalSize, long Size, string Log)
    {
        this.Path = Path;
        this.OriginalSize = OriginalSize;
        this.Size = Size;
        this.Log = Log;
    }
}
public sealed class PackageResult
{
    public string Path { get; set; }
    public long BaseSize { get; set; }
    public long Padding { get; set; }
    public long FinalSize { get; set; }
    public PackageResult() {}
    public PackageResult(string Path, long BaseSize, long Padding, long FinalSize)
    {
        this.Path = Path;
        this.BaseSize = BaseSize;
        this.Padding = Padding;
        this.FinalSize = FinalSize;
    }
}
public static class ArchiveEngine
{
    private const string CoreProperties = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    internal static string Hash(Stream stream)
    {
        using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
    }

    private static Dictionary<string, (long, string)> HashEntries(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        var result = new Dictionary<string, (long, string)>(StringComparer.Ordinal);
        foreach (var entry in zip.Entries)
        {
            if (entry.FullName.EndsWith("/", StringComparison.Ordinal)) continue;
            using var stream = entry.Open();
            result.Add(entry.FullName, (entry.Length, Hash(stream)));
        }
        return result;
    }

    private static Dictionary<string, string> HashDocumentProperties(string path)
    {
        using var package = Package.Open(path, FileMode.Open, FileAccess.Read);
        var root = new Uri("/", UriKind.Relative);
        var hashes = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var relation in package.GetRelationships())
        {
            string type = relation.RelationshipType;
            if (type != CoreProperties && type != OfficePackageFormat.Relationships + "extended-properties" &&
                type != OfficePackageFormat.Relationships + "custom-properties") continue;
            if (relation.TargetMode != TargetMode.Internal)
                throw new InvalidDataException("The Office document properties must be stored in the package.");

            var part = package.GetPart(PackUriHelper.ResolvePartUri(root, relation.TargetUri));
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            hashes.Add(relation.Id, type + "|" + part.Uri + "|" + part.ContentType + "|" + Hash(stream));
        }
        return hashes;
    }

    internal static void VerifyDocumentProperties(string source, string processed)
    {
        var original = HashDocumentProperties(source);
        var updated = HashDocumentProperties(processed);
        if (original.Count != updated.Count || original.Any(entry => !updated.TryGetValue(entry.Key, out var value) || value != entry.Value))
            throw new InvalidDataException("The Office document properties changed. The result was rejected.");
    }

    internal static string RecompressZip(string target, string ect)
    {
        var original = HashEntries(target);
        var psi = new ProcessStartInfo { FileName = Path.GetFullPath(ect), UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true };
        psi.Arguments = "-9 -zip --mt-deflate --disable-png --disable-jpg \"" + target + "\"";
        using var process = Process.Start(psi) ?? throw new IOException("Could not start ECT.");
        var stdout = process.StandardOutput.ReadToEndAsync();
        var stderr = process.StandardError.ReadToEndAsync();
        process.WaitForExit();
        string log = stdout.GetAwaiter().GetResult() + stderr.GetAwaiter().GetResult();
        if (process.ExitCode != 0) throw new IOException($"ECT exited with code {process.ExitCode}. {log}");
        var modified = HashEntries(target);
        if (original.Count != modified.Count || original.Any(kv => !modified.TryGetValue(kv.Key, out var value) || kv.Value != value))
            throw new InvalidDataException("Compression changed the ZIP entries. The result was rejected.");
        return log.Trim();
    }

    public static OptimizationResult Optimize(string source, string ect, string workspace)
    {
        var metadata = new FileMetadata(source);
        string target = Path.Combine(workspace, Guid.NewGuid().ToString("N") + ".zip");
        File.Copy(source, target);
        try
        {
            File.SetAttributes(target, FileAttributes.Normal);
            var format = OfficePackageFormat.Read(target);
            long originalSize = new FileInfo(target).Length;
            string log = RecompressZip(target, ect);
            if (new FileInfo(target).Length > originalSize)
            {
                File.Copy(source, target, true);
                File.SetAttributes(target, FileAttributes.Normal);
            }
            return new OptimizationResult(target, originalSize, new FileInfo(target).Length, log) { Format = format, Metadata = metadata };
        }
        catch { File.Delete(target); throw; }
    }

}
}
