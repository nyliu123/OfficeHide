using System;
using System.IO;
using System.IO.Packaging;
using System.Text;

namespace DocxAttachmentManager
{
    public static class PaddingEngine
    {
        private static int FindEnd(byte[] tail)
        {
            for (int i = tail.Length - 22; i >= 0; i--)
                if (tail[i] == 0x50 && tail[i+1] == 0x4b && tail[i+2] == 5 && tail[i+3] == 6 &&
                    i + 22 + tail[i+20] + (tail[i+21] << 8) == tail.Length &&
                    tail[i+4] == 0 && tail[i+5] == 0 && tail[i+6] == 0 && tail[i+7] == 0)
                    return i;
            throw new InvalidDataException("No valid ZIP end record was found.");
        }

        internal static bool FillComment(string path, long target)
        {
            using (var f = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                long delta = target - f.Length;
                if (delta < 0) return false;
                if (delta == 0) return true;
                var tail = new byte[(int)Math.Min(f.Length, 65557)];
                long start = f.Length - tail.Length;
                f.Position = start;
                int read = 0;
                while (read < tail.Length)
                {
                    int n = f.Read(tail, read, tail.Length - read);
                    if (n == 0) throw new EndOfStreamException();
                    read += n;
                }
                int end = FindEnd(tail);
                int old = tail[end+20] + (tail[end+21] << 8);
                if (delta > 65535 - old) return false;
                int count = old + (int)delta;
                f.Position = start + end + 20;
                f.WriteByte((byte)(count & 255));
                f.WriteByte((byte)(count >> 8));
                f.Position = f.Length;
                byte[] padding = new byte[(int)delta];
                for (int i = 0; i < padding.Length; i++) padding[i] = 0x20;
                byte[] label = Encoding.ASCII.GetBytes("DOCX-PADDING");
                Array.Copy(label, padding, Math.Min(label.Length, padding.Length));
                f.Write(padding, 0, padding.Length);
                return f.Length == target;
            }
        }

        public static void Fill(string path, long target)
        {
            long initial = new FileInfo(path).Length;
            if (initial > target) throw new IOException($"The package exceeds the source size by {initial-target:N0} B.");
            if (FillComment(path, target)) return;
            string trial = path + ".padding.tmp";
            long amount = Math.Max(0, target - initial - 32768);
            var uri = PackUriHelper.CreatePartUri(new Uri("/customXml/padding-" + Guid.NewGuid().ToString("N") + ".xml", UriKind.Relative));
            try
            {
                for (int attempt = 0; attempt < 12; attempt++)
                {
                    File.Copy(path, trial, true);
                    using (var package = Package.Open(trial, FileMode.Open, FileAccess.ReadWrite))
                    {
                        var part = package.CreatePart(uri, "application/xml", CompressionOption.NotCompressed);
                        using (var stream = part.GetStream(FileMode.Create, FileAccess.Write))
                        {
                            byte[] prefix = Encoding.UTF8.GetBytes("<padding xmlns=\"urn:docx-attachment-manager:padding:v1\">");
                            byte[] suffix = Encoding.UTF8.GetBytes("</padding>");
                            stream.Write(prefix, 0, prefix.Length);
                            byte[] block = new byte[65536];
                            for (int i = 0; i < block.Length; i++) block[i] = 0x20;
                            for (long remaining = amount; remaining > 0;)
                            {
                                int n = (int)Math.Min(remaining, block.Length);
                                stream.Write(block, 0, n);
                                remaining -= n;
                            }
                            stream.Write(suffix, 0, suffix.Length);
                        }
                        package.CreateRelationship(uri, TargetMode.Internal, "urn:docx-attachment-manager:padding:v1");
                    }
                    if (FillComment(trial, target))
                    {
                        File.Copy(trial, path, true);
                        return;
                    }
                    long size = new FileInfo(trial).Length;
                    long next = Math.Max(0, checked(amount + target - size - 32768));
                    if (next == amount) break;
                    amount = next;
                }
                throw new IOException("Could not pad the Office package to the exact target size.");
            }
            finally { if (File.Exists(trial)) File.Delete(trial); }
        }
    }
}
