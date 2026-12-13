using System;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Security.Cryptography;
using System.Xml;
using System.Text;
using System.Collections.Generic;

namespace DocxAttachmentManager
{
    public static class CustomXmlEngine
    {
        private const string Ns = "urn:docx-attachment-manager:attachments:v1";
        private const string Rel = OfficePackageFormat.Relationships;
        private const string Ds = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
        private const long Limit = 64L * 1024 * 1024;
        private const int FileCountLimit = 1000;
        private const int FileNameLimit = 255;
        private const string LimitMessage = "Hide up to 1,000 files and 64 MiB of data per Office file.";

        private static string Hash(byte[] data)
        {
            using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "");
        }

        private static XmlWriter Writer(Stream stream)
        {
            return XmlWriter.Create(stream, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false });
        }

        internal static long ValidateHiddenFiles(string[] files)
        {
            if (files.Length > FileCountLimit) throw new IOException(LimitMessage);

            long total = 0;
            foreach (string path in files)
            {
                if (!File.Exists(path))
                    throw new IOException($"Choose an existing file instead of a folder or missing item: {path}");
                if (Path.GetFileName(path).Length > FileNameLimit)
                    throw new IOException($"A hidden file name exceeds {FileNameLimit} characters: {path}");

                using var input = File.OpenRead(path);
                if (input.Length > Limit - total) throw new IOException(LimitMessage);
                total += input.Length;
            }
            return total;
        }

        internal static (long RawSize, long CompressedSize, long SourceLowerBound, string Log) MeasureHiddenData(string[] files, string ect, string workspace)
        {
            ValidateHiddenFiles(files);
            const string entryName = "customXml/attachments.xml";
            var uri = PackUriHelper.CreatePartUri(new Uri("/" + entryName, UriKind.Relative));
            string archive = Path.Combine(workspace, Guid.NewGuid().ToString("N") + ".zip");
            try
            {
                long rawSize;
                using (var package = Package.Open(archive, FileMode.CreateNew, FileAccess.ReadWrite))
                {
                    var part = package.CreatePart(uri, "application/xml", CompressionOption.Maximum);
                    using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
                    rawSize = WriteHiddenFiles(stream, files);
                }

                string log = ArchiveEngine.RecompressZip(archive, ect);
                using var zip = ZipFile.OpenRead(archive);
                long compressedSize = zip.GetEntry(entryName).CompressedLength;
                return (rawSize, compressedSize, compressedSize + MinimumOfficeZipFraming(), log);
            }
            finally
            {
                File.Delete(archive);
            }
        }

        private static int MinimumOfficeZipFraming()
        {
            const int localHeader = 30, centralHeader = 46, endRecord = 22;
            var main = new Uri("/a", UriKind.Relative);
            string dataStem = "/customXml/attachments-" + new string('0', 32);
            var data = new Uri(dataStem + ".xml", UriKind.Relative);
            // Include only the entries required by this app's package. Their non-payload contents add more bytes.
            var entries = new[]
            {
                "/[Content_Types].xml", "/_rels/.rels", main.OriginalString,
                PackUriHelper.GetRelationshipPartUri(main).OriginalString, data.OriginalString,
                PackUriHelper.GetRelationshipPartUri(data).OriginalString, dataStem + "-properties.xml"
            };
            return endRecord + entries.Sum(name => localHeader + centralHeader + 2 * (name.Length - 1));
        }

        private static long WriteHiddenFiles(Stream stream, string[] files)
        {
            long written = 0;
            using var writer = Writer(stream);
            StartHiddenFiles(writer);
            foreach (string path in files)
            {
                using var input = File.OpenRead(path);
                long length = input.Length;
                if (length > Limit - written) throw new IOException(LimitMessage);
                using var reader = new BinaryReader(input);
                byte[] bytes = reader.ReadBytes((int)length);
                if (bytes.LongLength != length) throw new IOException($"The file changed during packaging: {path}");
                written += length;
                WriteHiddenFile(writer, Path.GetFileName(path), length, Hash(bytes), bytes);
            }
            writer.WriteEndElement();
            writer.WriteEndDocument();
            return written;
        }

        private static void StartHiddenFiles(XmlWriter writer)
        {
            writer.WriteStartDocument();
            writer.WriteStartElement("attachments", Ns);
        }

        private static void WriteHiddenFile(XmlWriter writer, string name, long length, string hash, byte[] bytes)
        {
            writer.WriteStartElement("attachment", Ns);
            writer.WriteAttributeString("name", name);
            writer.WriteAttributeString("length", length.ToString(System.Globalization.CultureInfo.InvariantCulture));
            writer.WriteAttributeString("sha256", hash);
            writer.WriteBase64(bytes, 0, bytes.Length);
            writer.WriteEndElement();
        }

        public static PackageResult Build(string source, string[] attachments, string workspace)
        {
            ValidateHiddenFiles(attachments);
            return BuildPackage(source, workspace, CompressionOption.Maximum,
                attachments.Length == 0 ? (Action<Stream>)null : stream => WriteHiddenFiles(stream, attachments));
        }

        internal static PackageResult BuildStored(string source, string[] files, string workspace)
        {
            ValidateHiddenFiles(files);
            return BuildPackage(source, workspace, CompressionOption.NotCompressed, stream => WriteHiddenFiles(stream, files));
        }

        internal static (long? OneFile, long? AnySelection) MeasureGuaranteedCapacity(string source, long targetSize, string workspace)
        {
            // A 32-bit ZIP uses the same header widths anywhere within the target size.
            using (var zip = ZipFile.OpenRead(source))
                if (targetSize >= uint.MaxValue || zip.Entries.Count >= ushort.MaxValue - 4) return (null, null);

            // The longest escape produced for a name is &quot;, at six bytes per UTF-16 code unit.
            // Three dummy bytes force a full opening and closing tag and contribute four Base64 bytes.
            byte[] oneFileXml = WriteWorstCaseXml(1);
            var envelope = BuildPackage(source, workspace, CompressionOption.NotCompressed,
                stream => stream.Write(oneFileXml, 0, oneFileXml.Length));
            try
            {
                long envelopeBytes = envelope.BaseSize - oneFileXml.Length;
                return (GetGuaranteedRawSize(targetSize - envelopeBytes - oneFileXml.Length + 4, 1),
                    GetGuaranteedRawSize(targetSize - envelopeBytes - WriteWorstCaseXml(FileCountLimit).Length + 4 * FileCountLimit, FileCountLimit));
            }
            finally { File.Delete(envelope.Path); }
        }

        private static byte[] WriteWorstCaseXml(int fileCount)
        {
            using var stream = new MemoryStream();
            var name = new string('"', FileNameLimit);
            var hash = new string('A', 64);
            var dummy = new byte[3];
            using (var writer = Writer(stream))
            {
                StartHiddenFiles(writer);
                for (int index = 0; index < fileCount; index++)
                    WriteHiddenFile(writer, name, Limit, hash, dummy);
                writer.WriteEndElement();
                writer.WriteEndDocument();
            }
            return stream.ToArray();
        }

        private static long? GetGuaranteedRawSize(long base64Budget, int fileCount)
        {
            if (base64Budget < 0) return null;
            long low = 0, high = Limit;
            while (low < high)
            {
                long size = (low + high + 1) / 2;
                // Each nonempty file contributes at most two extra input bytes for Base64 rounding.
                long encodedBound = 4 * ((size + 2 * Math.Min(size, fileCount)) / 3);
                if (encodedBound <= base64Budget) low = size;
                else high = size - 1;
            }
            return low;
        }

        private static Guid PackageId(string source)
        {
            using var sha = SHA256.Create();
            using var stream = File.OpenRead(source);
            return new Guid(sha.ComputeHash(stream).Take(16).ToArray());
        }

        private static PackageResult BuildPackage(string source, string workspace, CompressionOption compression, Action<Stream> writeData)
        {
            var format = OfficePackageFormat.Read(source);
            Guid itemId = writeData == null ? Guid.Empty : PackageId(source);
            string path = Path.Combine(workspace, Guid.NewGuid().ToString("N") + format.Extension);
            File.Copy(source, path);
            try
            {
                if (writeData == null) return new PackageResult(path, new FileInfo(path).Length, 0, new FileInfo(path).Length);
                using (var package = Package.Open(path, FileMode.Open, FileAccess.ReadWrite))
                {
                    var main = OfficePackageFormat.GetMainPart(package, out _);
                    int suffix = 0;
                    Uri dataUri, propsUri;
                    string relationship;
                    do
                    {
                        string id = itemId.ToString("N") + (suffix == 0 ? "" : "_" + suffix);
                        dataUri = PackUriHelper.CreatePartUri(new Uri("/customXml/attachments-" + id + ".xml", UriKind.Relative));
                        propsUri = PackUriHelper.CreatePartUri(new Uri("/customXml/attachments-" + id + "-properties.xml", UriKind.Relative));
                        relationship = "rIdOfficeHide" + id;
                        suffix++;
                    }
                    while (package.PartExists(dataUri) || package.PartExists(propsUri) || main.RelationshipExists(relationship));
                    var part = package.CreatePart(dataUri, "application/xml", compression);
                    using (var stream = part.GetStream(FileMode.Create, FileAccess.Write)) writeData(stream);
                    var props = package.CreatePart(propsUri, "application/vnd.openxmlformats-officedocument.customXmlProperties+xml", CompressionOption.Normal);
                    using (var stream = props.GetStream(FileMode.Create, FileAccess.Write))
                    using (var writer = Writer(stream))
                    {
                        writer.WriteStartDocument();
                        writer.WriteStartElement("ds", "datastoreItem", Ds);
                        writer.WriteAttributeString("ds", "itemID", Ds, itemId.ToString("B").ToUpperInvariant());
                        writer.WriteStartElement("ds", "schemaRefs", Ds);
                        writer.WriteStartElement("ds", "schemaRef", Ds);
                        writer.WriteAttributeString("ds", "uri", Ds, Ns);
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.WriteEndDocument();
                    }
                    main.CreateRelationship(PackUriHelper.GetRelativeUri(main.Uri, dataUri), TargetMode.Internal, Rel + "customXml", relationship);
                    part.CreateRelationship(PackUriHelper.GetRelativeUri(dataUri, propsUri), TargetMode.Internal, Rel + "customXmlProps", "rId1");
                }
                long size = new FileInfo(path).Length;
                return new PackageResult(path, size, 0, size);
            }
            catch { File.Delete(path); throw; }
        }

        public static void Extract(string source, string destination)
        {
            if (Directory.Exists(destination)) throw new IOException("The extraction directory already exists.");
            Directory.CreateDirectory(destination);
            try
            {
                int index = 0;
                long total = 0;
                using (var package = Package.Open(source, FileMode.Open, FileAccess.Read))
                {
                    var main = OfficePackageFormat.GetMainPart(package, out _);
                    foreach (var relation in main.GetRelationshipsByType(Rel + "customXml"))
                    {
                        if (relation.TargetMode != TargetMode.Internal) continue;
                        var part = package.GetPart(PackUriHelper.ResolvePartUri(main.Uri, relation.TargetUri));
                        using (var stream = part.GetStream(FileMode.Open, FileAccess.Read))
                        using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 96L * 1024 * 1024 }))
                        {
                            reader.MoveToContent();
                            if (reader.LocalName != "attachments" || reader.NamespaceURI != Ns) continue;
                            var doc = new XmlDocument { XmlResolver = null };
                            doc.Load(reader);
                            foreach (XmlNode node in doc.DocumentElement.ChildNodes)
                            {
                                var element = node as XmlElement;
                                if (element == null || element.LocalName != "attachment" || element.NamespaceURI != Ns) continue;
                                string name = element.GetAttribute("name");
                                if (string.IsNullOrWhiteSpace(name) || name != Path.GetFileName(name) || name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || name.EndsWith(".") || name.EndsWith(" ")) throw new InvalidDataException("A hidden file has an invalid filename.");
                                if (!long.TryParse(element.GetAttribute("length"), out long length) || length < 0 || length > Limit || total + length > Limit || index >= FileCountLimit) throw new InvalidDataException("The hidden files exceed the size or count limit, or contain an invalid length.");
                                byte[] bytes = Convert.FromBase64String(element.InnerText);
                                if (bytes.LongLength != length || !string.Equals(Hash(bytes), element.GetAttribute("sha256"), StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Integrity check failed for hidden file " + name);
                                total += length;
                                string output = Path.Combine(destination, $"{++index:D4}-" + name);
                                using (var file = new FileStream(output, FileMode.CreateNew, FileAccess.Write)) file.Write(bytes, 0, bytes.Length);
                            }
                        }
                    }
                }
                if (index == 0) throw new InvalidDataException("No OfficeHide hidden files were found.");
            }
            catch { Directory.Delete(destination, true); throw; }
        }
    }
}
