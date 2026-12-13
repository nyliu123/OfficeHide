using System;
using System.IO;

namespace DocxAttachmentManager
{
    internal static class OfficeReferenceAnalysis
    {
        // Random alphanumeric text appended to a Word 16.0.20625 document.
        // Each point records the native DOCX size and the additional bytes saved by ECT.
        private static readonly (long SourceSize, long Saved)[] RandomTextSamples =
        {
            (13586, 2785), (14586, 2826), (22505, 3057), (100078, 4165), (272409, 6629)
        };

        internal static (long SourceSize, long RequiredSpace, long RawSize, bool Extrapolated)
            EstimateRandomTextSource(string[] files, string ect, string workspace)
        {
            long rawSize = CustomXmlEngine.ValidateHiddenFiles(files);
            string trial = Path.Combine(workspace, "reference-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(trial);
            try
            {
                string reference = Path.Combine(trial, "reference.docx");
                using (var template = typeof(OfficeReferenceAnalysis).Assembly.GetManifestResourceStream("OfficeHide.Reference.docx")
                    ?? throw new IOException("The Word package used to measure attachment overhead is missing."))
                using (var copy = File.Create(reference))
                    template.CopyTo(copy);

                // The template measures the net cost of packaging. Its savings do not enter the model.
                var source = ArchiveEngine.Optimize(reference, ect, trial);
                var package = CustomXmlEngine.Build(source.Path, files, trial);
                var merged = ArchiveEngine.Optimize(package.Path, ect, trial);
                long required = merged.Size - source.Size;
                var estimate = EstimateFromRequiredSpace(required);
                return (estimate.Size, required, rawSize, estimate.Extrapolated);
            }
            finally { Directory.Delete(trial, true); }
        }

        internal static (long Size, bool Extrapolated) EstimateFromRequiredSpace(long required)
        {
            var first = RandomTextSamples[0];
            if (required <= first.Saved) return (first.SourceSize, false);

            int upper = 1;
            int last = RandomTextSamples.Length - 1;
            while (upper < last && required > RandomTextSamples[upper].Saved) upper++;
            var before = RandomTextSamples[upper - 1];
            var after = RandomTextSamples[upper];
            decimal growth = (decimal)(required - before.Saved) * (after.SourceSize - before.SourceSize) /
                (after.Saved - before.Saved);
            return (before.SourceSize + (long)Math.Ceiling(growth), required > after.Saved);
        }
    }
}

