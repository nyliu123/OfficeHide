using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.Win32;
using System.Collections.ObjectModel;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Threading;

namespace DocxAttachmentManager
{

public partial class MainWindow : Window
{
    private static readonly string[] SizeUnits = { "B", "KiB", "MiB", "GiB", "TiB", "PiB", "EiB" };
    private readonly ObservableCollection<Attachment> files = new ObservableCollection<Attachment>();
    private readonly string workspace = Path.Combine(Path.GetTempPath(), "DocxAttachmentManager", Guid.NewGuid().ToString("N"));
    private OptimizationResult optimized;
    private string sourcePath;
    private string recoveryPath;
    private long originalSize;
    private long hiddenSize;
    private long? estimatedSourceSize;
    private (long? OneFile, long? AnySelection)? guaranteedHiddenCapacity;
    private bool busy;
    private readonly DispatcherTimer errorTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(10) };
    private PackageResult prepared;
    private string preparedKey;

    private void ClearPrepared()
    {
        if (prepared != null && File.Exists(prepared.Path)) File.Delete(prepared.Path);
        prepared = null; preparedKey = null;
        estimatedSourceSize = null;
    }

    public MainWindow()
    {
        InitializeComponent();
        Directory.CreateDirectory(workspace);
        Attachments.ItemsSource = files;
        Tabs.Tag = Visibility.Collapsed;
        errorTimer.Tick += (sender, args) => HideError();
        Closing += (sender, args) => { if (busy) args.Cancel = true; };
        Tabs.SelectionChanged += (sender, args) =>
        {
            if (args.Source == Tabs) UpdateLoadingOverlay();
        };
        UpdateControls();
        Closed += (sender, args) => { errorTimer.Stop(); try { Directory.Delete(workspace, true); } catch { } };
    }

    private void Log(string s) { LogBox.AppendText($"[{DateTime.Now:HH:mm:ss}] {s}\n"); LogBox.ScrollToEnd(); }
    private void ClearLog(object sender, RoutedEventArgs args) => LogBox.Clear();

    private void ShowError(string message)
    {
        errorTimer.Stop();
        ErrorMessage.Text = message;
        ErrorBanner.Visibility = Visibility.Visible;
        errorTimer.Start();
    }

    private void HideError()
    {
        errorTimer.Stop();
        ErrorBanner.Visibility = Visibility.Collapsed;
    }

    private void DismissError(object sender, RoutedEventArgs args) => HideError();

    private void UpdateLoadingOverlay() =>
        Tabs.Tag = busy && Tabs.SelectedItem != LogTab ? Visibility.Visible : Visibility.Collapsed;
    private async void PickDoc(object s, RoutedEventArgs e)
    {
        var d = new OpenFileDialog { Filter = OfficePackageFormat.OpenFilter };
        if (d.ShowDialog(this) == true) await Run(() => SelectSource(d.FileName));
    }

    private async Task SelectSource(string path)
    {
        long size = await Task.Run(() =>
        {
            ValidateOfficeSelection(path);
            return new FileInfo(path).Length;
        });
        ClearPrepared();
        optimized = null;
        guaranteedHiddenCapacity = null;
        sourcePath = path;
        originalSize = size;
        BudgetInfo.Text = "";
    }

    private static void ValidateOfficeSelection(string path)
    {
        if (!File.Exists(path) || !OfficePackageFormat.HasSupportedExtension(path))
            throw new IOException("Choose a DOCX, XLSX, or PPTX file.");

        try { OfficePackageFormat.Read(path).CheckExtension(path); }
        catch (Exception error) when (error is FileFormatException || error is InvalidDataException)
        {
            throw new IOException($"Cannot read \"{Path.GetFileName(path)}\" as a supported Office document.", error);
        }
    }

    private void UpdateControls()
    {
        bool hasSource = sourcePath != null;
        bool hasHidden = files.Count > 0;
        bool hasRecovery = recoveryPath != null;
        SourcePrompt.Visibility = hasSource ? Visibility.Collapsed : Visibility.Visible;
        SourceRow.Visibility = hasSource ? Visibility.Visible : Visibility.Collapsed;
        SourceName.Text = Path.GetFileName(sourcePath);
        SourceRow.ToolTip = sourcePath;
        HiddenPrompt.Visibility = hasHidden ? Visibility.Collapsed : Visibility.Visible;
        HiddenList.Visibility = hasHidden ? Visibility.Visible : Visibility.Collapsed;
        RecoverPrompt.Visibility = hasRecovery ? Visibility.Collapsed : Visibility.Visible;
        RecoverRow.Visibility = hasRecovery ? Visibility.Visible : Visibility.Collapsed;
        RecoverName.Text = Path.GetFileName(recoveryPath);
        RecoverRow.ToolTip = recoveryPath;
        long? sourceReference = !hasSource && hasHidden ? estimatedSourceSize : null;
        bool showGuaranteedCapacity = hasSource && !hasHidden && guaranteedHiddenCapacity.HasValue;
        long? hiddenLimit = showGuaranteedCapacity ? guaranteedHiddenCapacity.Value.AnySelection : null;
        SourceSizeLabel.Text = sourceReference.HasValue ? "Estimated DOCX minimum" : "Source Office file size";
        HiddenSizeLabel.Text = showGuaranteedCapacity ? "Guaranteed hidden-file total" : "Hidden files total size";
        DisplaySize(SourceSize, SourceApproximateSize, hasSource ? originalSize : sourceReference, sourceReference.HasValue ? "≥ " : "");
        DisplaySize(HiddenSize, HiddenApproximateSize, hasHidden ? hiddenSize : hiddenLimit, hiddenLimit.HasValue ? "≤ " : "");
        if (showGuaranteedCapacity && !hiddenLimit.HasValue) HiddenSize.Text = "None";
        DisplaySize(SavedSize, SavedApproximateSize, optimized == null ? (long?)null : originalSize - optimized.Size, "");
        bool canExport = hasHidden && prepared != null && prepared.BaseSize <= originalSize && prepared.FinalSize == originalSize;
        DisplaySize(FinalSize, FinalApproximateSize, canExport ? (long?)prepared.FinalSize : null, "");

        AnalyzeButton.Content = hasSource && hasHidden ? "Merge" : "Analyze";
        AnalyzeButton.IsEnabled = hasSource || hasHidden;
        PreviewButton.IsEnabled = optimized != null && hasHidden && prepared == null;
        ExportButton.IsEnabled = canExport;
        RecoverButton.IsEnabled = hasRecovery;
    }

    private static string[] DroppedFiles(DragEventArgs e) =>
        e.Data.GetDataPresent(DataFormats.FileDrop) ? e.Data.GetData(DataFormats.FileDrop) as string[] : null;

    private bool CanReceiveDrop(DragEventArgs e, string[] paths) =>
        !busy && paths != null && paths.Length > 0 && (e.AllowedEffects & DragDropEffects.Copy) != 0;

    private void DragOverFiles(object sender, DragEventArgs e)
    {
        var zone = (FrameworkElement)sender;
        var paths = DroppedFiles(e);
        bool canReceive = CanReceiveDrop(e, paths);
        if (canReceive)
            zone.Tag = zone == HideZone || (paths.Length == 1 && OfficePackageFormat.HasSupportedExtension(paths[0]))
                ? "Active" : "Invalid";
        else zone.Tag = null;
        e.Effects = canReceive ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void DragLeaveFiles(object sender, DragEventArgs e) => ((FrameworkElement)sender).Tag = null;

    private async void DropFiles(object sender, DragEventArgs e)
    {
        var zone = (FrameworkElement)sender;
        zone.Tag = null;
        e.Handled = true;
        var paths = DroppedFiles(e);
        if (!CanReceiveDrop(e, paths))
        {
            e.Effects = DragDropEffects.None;
            return;
        }

        e.Effects = DragDropEffects.Copy;
        await Run(async () =>
        {
            if (zone == HideZone) await AddHiddenFiles(paths);
            else
            {
                if (paths.Length != 1) throw new IOException("Choose one Office file at a time.");
                if (zone == SourceZone) await SelectSource(paths[0]);
                else await SelectPackage(paths[0]);
            }
        });
    }
    private string EmbeddedEct()
    {
        string path = Path.Combine(workspace, "ect.exe");
        if (File.Exists(path)) return path;
        using (var stream = typeof(MainWindow).Assembly.GetManifestResourceStream("DocxAttachmentManager.Tools.ect.exe"))
        {
            if (stream == null) throw new IOException("The application is missing its embedded copy of ECT.");
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write)) stream.CopyTo(output);
        }
        return path;
    }
    private async Task Run(Func<Task> action)
    {
        if (busy) return;
        busy = true;
        HideError();
        HideTab.IsEnabled = Tabs.SelectedItem == HideTab;
        RecoverTab.IsEnabled = Tabs.SelectedItem == RecoverTab;
        WorkPanel.IsEnabled = ExtractPanel.IsEnabled = false;
        LogBox.IsEnabled = false;
        UpdateLoadingOverlay();
        try { await action(); }
        catch (Exception ex)
        {
            Log("ERROR: " + ex.Message);
            ShowError(ex.Message);
        }
        finally
        {
            WorkPanel.IsEnabled = ExtractPanel.IsEnabled = true;
            HideTab.IsEnabled = RecoverTab.IsEnabled = LogBox.IsEnabled = true;
            busy = false;
            UpdateLoadingOverlay();
            UpdateControls();
        }
    }
    private async void Analyze(object s, RoutedEventArgs e) => await Run(async () =>
    {
        string source = sourcePath;
        string[] paths = files.Select(file => file.Path).ToArray();
        ClearPrepared();
        optimized = null;
        guaranteedHiddenCapacity = null;
        BudgetInfo.Text = "";
        if (source == null)
        {
            string compressor = EmbeddedEct();
            var analysis = await Task.Run(() => OfficeReferenceAnalysis.EstimateRandomTextSource(paths, compressor, workspace));
            hiddenSize = analysis.RawSize;
            estimatedSourceSize = analysis.SourceSize;
            string basis = analysis.Extrapolated ? "Random-text benchmark (extrapolated)." : "Random-text benchmark estimate.";
            BudgetInfo.Text = basis;
            Log($"{basis} Estimated DOCX: {FormatSize(analysis.SourceSize)}. Measured packaging cost: {FormatSize(analysis.RequiredSpace)}.");
            return;
        }

        if (!File.Exists(source)) throw new IOException("Select a DOCX, XLSX, or PPTX source file.");
        hiddenSize = await Task.Run(() => CustomXmlEngine.ValidateHiddenFiles(paths));
        string ect = EmbeddedEct();
        var result = await Task.Run(() => ArchiveEngine.Optimize(source, ect, workspace));
        try { result.Format.CheckExtension(source); }
        catch { File.Delete(result.Path); throw; }
        optimized = result;
        originalSize = result.OriginalSize;
        Log($"Optimized: {FormatSize(result.Size)}");
        Log(result.Log); Log("SHA-256 hashes match for all original ZIP file entries.");
        if (paths.Length == 0) await CalculateGuaranteedCapacity();
        UpdateBudget();
        if (paths.Length > 0) await PrepareAndDescribePackage();
    });
    private async void AddFiles(object s, RoutedEventArgs e)
    {
        var d = new OpenFileDialog { Multiselect = true, Filter = "All files|*.*" };
        if (d.ShowDialog(this) != true) return;
        await Run(() => AddHiddenFiles(d.FileNames));
    }

    private async Task AddHiddenFiles(string[] paths)
    {
        var selected = new HashSet<string>(files.Select(file => file.Path), StringComparer.OrdinalIgnoreCase);
        string[] additions = paths.Where(selected.Add).ToArray();
        long total = await Task.Run(() => CustomXmlEngine.ValidateHiddenFiles(selected.ToArray()));
        var newFiles = additions.Select(path => new Attachment(path)).ToArray();
        ClearPrepared();
        foreach (var file in newFiles) files.Add(file);
        hiddenSize = total;
        UpdateBudget();
    }
    private async void RemoveHiddenFile(object s, RoutedEventArgs e)
    {
        var file = (Attachment)((Button)s).CommandParameter;
        await Run(async () =>
        {
            ClearPrepared();
            files.Remove(file);
            hiddenSize = files.Sum(item => item.SelectedLength);
            if (files.Count == 0 && optimized != null && !guaranteedHiddenCapacity.HasValue)
                await CalculateGuaranteedCapacity();
            UpdateBudget();
        });
    }

    private async void RemoveSource(object s, RoutedEventArgs e) => await Run(() =>
    {
        ClearPrepared();
        optimized = null;
        guaranteedHiddenCapacity = null;
        sourcePath = null;
        originalSize = 0;
        BudgetInfo.Text = "";
        return Task.CompletedTask;
    });

    private void RemoveRecoveryFile(object s, RoutedEventArgs e)
    {
        recoveryPath = null;
        UpdateControls();
    }

    private void UpdateBudget()
    {
        BudgetInfo.Text = optimized != null && files.Count == 0 && guaranteedHiddenCapacity.HasValue
            ? "Guaranteed budget for any contents, up to 1,000 files." : "";
    }

    private async Task CalculateGuaranteedCapacity()
    {
        string path = optimized.Path;
        long target = originalSize;
        guaranteedHiddenCapacity = await Task.Run(() => CustomXmlEngine.MeasureGuaranteedCapacity(path, target, workspace));
        var oneFile = guaranteedHiddenCapacity.Value.OneFile;
        Log(oneFile.HasValue ? $"Guaranteed budget for one hidden file: ≤ {FormatSize(oneFile.Value)}." :
            "A single file has no guaranteed size.");
    }

    private static void DisplaySize(Run exact, Run approximate, long? bytes, string prefix)
    {
        exact.Text = bytes.HasValue ? prefix + FormatBytes(bytes.Value) : "—";
        approximate.Text = bytes.HasValue ? FormatApproximateSize(bytes.Value) : "";
    }

    private static string FormatSize(long bytes) => FormatBytes(bytes) + FormatApproximateSize(bytes);

    private static string FormatBytes(long bytes) => $"{bytes:N0} B";

    private static string FormatApproximateSize(long bytes) => bytes < 1024 ? "" : $" ({FormatReadableSize(bytes)})";

    internal static string FormatReadableSize(long bytes)
    {
        const int bytesPerUnit = 1024;
        double size = bytes;
        int unit = 0;
        while (size >= bytesPerUnit && unit < SizeUnits.Length - 1)
        {
            size /= bytesPerUnit;
            unit++;
        }
        return unit == 0 ? FormatBytes(bytes) : $"{size:F1} {SizeUnits[unit]}";
    }

    private static SaveFileDialog SaveDialog(OfficePackageFormat format, string name) => new SaveFileDialog
    {
        Filter = format.SaveFilter,
        DefaultExt = format.Extension,
        AddExtension = true,
        FileName = name + format.Extension
    };

    private async Task<PackageResult> BuildPackage()
    {
        string p = (optimized ?? throw new InvalidOperationException("Analyze and compress the source file first.")).Path;
        string[] paths = files.Select(f => f.Path).ToArray();
        string key;
        try
        {
            if (!File.Exists(sourcePath)) throw new IOException("The source Office file is no longer available.");
            var inputs = paths.Select(path => new FileInfo(path)).ToArray();
            hiddenSize = inputs.Sum(file => file.Length);
            key = p + "\n" + string.Join("\n", inputs.Select(file => file.FullName + "|" + file.Length + "|" + file.LastWriteTimeUtc.Ticks));
        }
        catch
        {
            ClearPrepared();
            throw;
        }
        if (prepared != null && preparedKey == key && File.Exists(prepared.Path)) return prepared;
        ClearPrepared();
        string ect = EmbeddedEct();
        long target = originalSize;
        prepared = await Task.Run(() =>
        {
            var r = CustomXmlEngine.Build(p, paths, workspace);
            try
            {
                if (paths.Length > 0)
                {
                    var opt = ArchiveEngine.Optimize(r.Path, ect, workspace);
                    File.Delete(r.Path);
                    r.Path = opt.Path;
                    if (opt.Size > target)
                    {
                        var stored = CustomXmlEngine.BuildStored(p, paths, workspace);
                        if (stored.BaseSize < opt.Size)
                        {
                            File.Delete(r.Path);
                            r.Path = stored.Path;
                        }
                        else File.Delete(stored.Path);
                    }
                }
                r.BaseSize = new FileInfo(r.Path).Length;
                r.FinalSize = r.BaseSize;
                if (r.BaseSize <= target)
                {
                    PaddingEngine.Fill(r.Path, target);
                    r.FinalSize = new FileInfo(r.Path).Length;
                    if (r.FinalSize != target) throw new IOException("The padded file does not match the source size.");
                    r.Padding = r.FinalSize - r.BaseSize;
                    OfficePackageFormat.Read(r.Path);
                    ArchiveEngine.VerifyDocumentProperties(p, r.Path);
                    using (var zip = System.IO.Compression.ZipFile.OpenRead(r.Path))
                    {
                        foreach (var entry in zip.Entries) using (var stream = entry.Open()) stream.CopyTo(Stream.Null);
                    }
                }
                return r;
            }
            catch { if (File.Exists(r.Path)) File.Delete(r.Path); throw; }
        });
        preparedKey = key;
        return prepared;
    }
    private string DescribePackage(PackageResult r)
    {
        if (r.BaseSize > originalSize) return $"Packaged: {FormatSize(r.BaseSize)}\nOver budget by {FormatSize(r.BaseSize - originalSize)}. Export unavailable.";
        return $"Packaged: {FormatSize(r.BaseSize)}\nPadding: {FormatSize(r.Padding)}\nFinal size: {FormatSize(r.FinalSize)}";
    }
    private async Task<PackageResult> PrepareAndDescribePackage()
    {
        var r = await BuildPackage();
        BudgetInfo.Text = r.BaseSize > originalSize ? "Over budget. Export unavailable." : "";
        Log(DescribePackage(r));
        if (r.BaseSize > originalSize)
            throw new IOException($"The combined files exceed the source size by {FormatSize(r.BaseSize - originalSize)}.");
        return r;
    }

    private async void PreviewPackage(object s, RoutedEventArgs e) => await Run(PrepareAndDescribePackage);

    private async void ExportPackage(object s, RoutedEventArgs e) => await Run(async () =>
    {
        var r = await PrepareAndDescribePackage();
        if (r.FinalSize != originalSize) throw new IOException("The padded file does not match the source size.");
        var d = SaveDialog(optimized.Format, Path.GetFileNameWithoutExtension(sourcePath) + ".hidden");
        if (d.ShowDialog(this) != true) return;
        CheckDestination(d.FileName, optimized.Format);
        string warning = await Task.Run(() => optimized.Metadata.Export(r.Path, d.FileName));
        Log($"Exported {r.FinalSize:N0} B, including {r.Padding:N0} B of padding.");
        if (warning == null) Log("Source dates and basic attributes preserved.");
        else
        {
            BudgetInfo.Text = "File saved. See Run Log for the metadata warning.";
            Log("WARNING: " + warning);
        }
    });
    private void CheckDestination(string path, OfficePackageFormat format)
    {
        format.CheckExtension(path);
        if (string.Equals(Path.GetFullPath(path), Path.GetFullPath(sourcePath), StringComparison.OrdinalIgnoreCase)) throw new IOException("Choose a path other than the source file.");
        if (files.Any(f => string.Equals(Path.GetFullPath(f.Path), Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))) throw new IOException("Choose a path that does not overwrite a file being hidden.");
    }
    private async void PickPackage(object s, RoutedEventArgs e)
    {
        var d = new OpenFileDialog { Filter = OfficePackageFormat.OpenFilter };
        if (d.ShowDialog(this) == true) await Run(() => SelectPackage(d.FileName));
    }

    private async Task SelectPackage(string path)
    {
        await Task.Run(() => ValidateOfficeSelection(path));
        recoveryPath = path;
    }
    private async void ExtractPackage(object s, RoutedEventArgs e)
    {
        if (busy) return;
        string source = recoveryPath;
        string destination;
        using (var d = new System.Windows.Forms.FolderBrowserDialog { Description = "Choose an extraction folder" })
        {
            if (d.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
            destination = Path.Combine(d.SelectedPath, "Extracted-" + Guid.NewGuid().ToString("N").Substring(0, 8));
        }
        FileInfo[] recovered = null;
        await Run(async () => recovered = await RecoverTo(source, destination));
        if (recovered != null) new RecoveryResultWindow(recovered) { Owner = this }.ShowDialog();
    }

    private async Task<FileInfo[]> RecoverTo(string source, string destination)
    {
        if (!File.Exists(source)) throw new IOException("Choose an Office file containing hidden files.");
        var recovered = await Task.Run(() =>
        {
            CustomXmlEngine.Extract(source, destination);
            return new DirectoryInfo(destination).GetFiles().OrderBy(file => file.Name, StringComparer.Ordinal).ToArray();
        });
        Log("Verified and recovered files to " + destination);
        return recovered;
    }
}

public sealed class Attachment
{
    public string Path { get; private set; }
    public Attachment(string path) { Path = path; SelectedLength = Length; }
    internal long SelectedLength { get; }
    public string Name => System.IO.Path.GetFileName(Path);
    public long Length => new FileInfo(Path).Length;
    public string Display => $"{System.IO.Path.GetFileName(Path)}    {Length:N0} B    {Path}";
}

}
