using System;
using System.IO;
using System.IO.Packaging;
using System.Linq;

namespace DocxAttachmentManager
{
    internal sealed class OfficePackageFormat
    {
        internal const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        private const string ContentTypePrefix = "application/vnd.openxmlformats-officedocument.";
        private static readonly OfficePackageFormat[] Supported =
        {
            new OfficePackageFormat(".docx", "Word document", ContentTypePrefix + "wordprocessingml.document.main+xml"),
            new OfficePackageFormat(".xlsx", "Excel workbook", ContentTypePrefix + "spreadsheetml.sheet.main+xml"),
            new OfficePackageFormat(".pptx", "PowerPoint presentation", ContentTypePrefix + "presentationml.presentation.main+xml")
        };

        internal static readonly string OpenFilter =
            "Office files|" + string.Join(";", Supported.Select(format => "*" + format.Extension)) +
            "|" + string.Join("|", Supported.Select(format => format.SaveFilter));

        internal static bool HasSupportedExtension(string path) =>
            Supported.Any(format => string.Equals(Path.GetExtension(path), format.Extension, StringComparison.OrdinalIgnoreCase));

        private readonly string mainContentType;
        internal string Extension { get; }
        internal string SaveFilter { get; }

        private OfficePackageFormat(string extension, string label, string contentType)
        {
            Extension = extension;
            SaveFilter = $"{label} (*{extension})|*{extension}";
            mainContentType = contentType;
        }

        internal static OfficePackageFormat Read(string path)
        {
            using var package = Package.Open(path, FileMode.Open, FileAccess.Read);
            GetMainPart(package, out var format);
            return format;
        }

        internal static PackagePart GetMainPart(Package package, out OfficePackageFormat format)
        {
            var relationships = package.GetRelationshipsByType(Relationships + "officeDocument").ToArray();
            if (relationships.Length != 1 || relationships[0].TargetMode != TargetMode.Internal)
                throw new InvalidDataException("The package must have one internal Office main-part relationship.");

            var uri = PackUriHelper.ResolvePartUri(new Uri("/", UriKind.Relative), relationships[0].TargetUri);
            if (!package.PartExists(uri))
                throw new InvalidDataException("The Office main part is missing.");

            var main = package.GetPart(uri);
            format = Supported.FirstOrDefault(candidate =>
                string.Equals(candidate.mainContentType, main.ContentType, StringComparison.OrdinalIgnoreCase));
            if (format == null)
                throw new InvalidDataException("Unsupported Office package. Choose a DOCX, XLSX, or PPTX file.");

            return main;
        }

        internal void CheckExtension(string path)
        {
            if (!string.Equals(Path.GetExtension(path), Extension, StringComparison.OrdinalIgnoreCase))
                throw new IOException($"The file extension must be {Extension} for this Office format.");
        }
    }
}
