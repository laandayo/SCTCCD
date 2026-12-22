using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Dialogs;

public sealed class QueuedImportFileItem : INotifyPropertyChanged
{
    private int _index;
    private string _targetSubjectCode;
    private string _targetSubjectName;
    private double _targetCredits = 3;
    private bool _excludeFromSummary;
    private string _statusDetail = "Chờ nạp...";

    public string FullPath { get; }
    public string FileName => Path.GetFileName(FullPath);
    public string SizeText { get; }
    public bool IsMultiSheet { get; }
    public bool IsFlatSemesterEntry { get; }
    public string SourceSubjectKey { get; } = string.Empty;
    public bool HasFileCredits { get; }

    public int Index
    {
        get => _index;
        set { _index = value; OnPropertyChanged(); }
    }

    public string TargetSubjectCode
    {
        get => _targetSubjectCode;
        set { _targetSubjectCode = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string TargetSubjectName
    {
        get => _targetSubjectName;
        set { _targetSubjectName = value ?? string.Empty; OnPropertyChanged(); }
    }

    public double TargetCredits
    {
        get => _targetCredits;
        set { _targetCredits = value > 0 ? value : 3; OnPropertyChanged(); OnPropertyChanged(nameof(TargetCreditsText)); }
    }

    public string TargetCreditsText
    {
        get => _targetCredits.ToString("0.#", CultureInfo.InvariantCulture);
        set
        {
            if (double.TryParse((value ?? string.Empty).Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var cr) && cr > 0)
            {
                _targetCredits = cr;
            }
            OnPropertyChanged();
        }
    }

    public bool ExcludeFromSummary
    {
        get => _excludeFromSummary;
        set { _excludeFromSummary = value; OnPropertyChanged(); }
    }

    public string StatusDetail
    {
        get => _statusDetail;
        set { _statusDetail = value; OnPropertyChanged(); }
    }

    public QueuedImportFileItem(int index, string fullPath, IReadOnlyList<SubjectCatalogItem> catalog)
    {
        _index = index;
        FullPath = fullPath;

        var peek = ExcelImportService.PeekSuggestedSubjectInfo(fullPath);
        IsMultiSheet = peek.IsMultiSheet;
        _targetSubjectCode = peek.Code;
        _targetSubjectName = peek.Name;

        try
        {
            var len = new FileInfo(fullPath).Length;
            SizeText = len >= 1024 * 1024
                ? $"{len / (1024.0 * 1024.0):F2} MB"
                : $"{Math.Max(1.0, len / 1024.0):F1} KB";
        }
        catch
        {
            SizeText = "-";
        }

        ApplyCatalogMatch(catalog);
    }

    public QueuedImportFileItem(
        int index,
        string fullPath,
        FlatSemesterSubjectPreview preview,
        IReadOnlyList<SubjectCatalogItem> catalog)
    {
        _index = index;
        FullPath = fullPath;
        IsMultiSheet = false;
        IsFlatSemesterEntry = true;
        SourceSubjectKey = !string.IsNullOrWhiteSpace(preview.SubjectCode) ? preview.SubjectCode : preview.SubjectName;
        HasFileCredits = preview.Credits is > 0;
        _targetSubjectCode = preview.SubjectCode;
        _targetSubjectName = preview.SubjectName;
        _targetCredits = preview.Credits is > 0 ? preview.Credits.Value : 3;

        try
        {
            var len = new FileInfo(fullPath).Length;
            SizeText = len >= 1024 * 1024
                ? $"{len / (1024.0 * 1024.0):F2} MB"
                : $"{Math.Max(1.0, len / 1024.0):F1} KB";
        }
        catch
        {
            SizeText = "-";
        }

        var hit = SubjectCatalogService.MatchFromCatalog(catalog, _targetSubjectName, _targetSubjectCode);
        if (hit is not null)
        {
            if (string.IsNullOrWhiteSpace(_targetSubjectCode) && !string.IsNullOrWhiteSpace(hit.SubjectCode))
                _targetSubjectCode = hit.SubjectCode;
            if (!HasFileCredits && hit.Credits > 0)
                _targetCredits = hit.Credits;
            _excludeFromSummary = hit.ExcludeFromSummary;
        }

        var creditSource = HasFileCredits ? "ĐVHT từ file" : "ĐVHT mặc định/DM";
        _statusDetail = $"📋 Bảng điểm kỳ • {preview.GradeRowCount} dòng ({creditSource}, không sửa Danh mục)";
    }

    public void ApplyCatalogMatch(IReadOnlyList<SubjectCatalogItem> catalog)
    {
        if (IsFlatSemesterEntry)
        {
            var catHit = SubjectCatalogService.MatchFromCatalog(catalog, _targetSubjectName, _targetSubjectCode);
            if (catHit is not null)
            {
                if (string.IsNullOrWhiteSpace(TargetSubjectCode) && !string.IsNullOrWhiteSpace(catHit.SubjectCode))
                    TargetSubjectCode = catHit.SubjectCode;
                if (!HasFileCredits && catHit.Credits > 0)
                    TargetCredits = catHit.Credits;
                ExcludeFromSummary = catHit.ExcludeFromSummary;
            }
            return;
        }

        if (IsMultiSheet)
        {
            StatusDetail = _targetSubjectName.StartsWith("(Bảng điểm kỳ:", StringComparison.OrdinalIgnoreCase)
                ? "📋 Bảng điểm 1 kỳ nhiều môn (áp dụng Số ĐVHT của file cho riêng lớp này, không sửa Danh mục)"
                : "Workbook nhiều sheet (tự đối chiếu từng sheet theo Danh mục)";
            return;
        }

        var hit = SubjectCatalogService.MatchFromCatalog(catalog, _targetSubjectName, _targetSubjectCode);
        if (hit is not null)
        {
            if (!string.IsNullOrWhiteSpace(hit.SubjectCode))
                TargetSubjectCode = hit.SubjectCode;
            TargetSubjectName = hit.Name;
            TargetCredits = hit.Credits > 0 ? hit.Credits : 3;
            ExcludeFromSummary = hit.ExcludeFromSummary;
            StatusDetail = $"✨ Khớp Danh mục ({hit.SubjectCode} • {TargetCreditsText} TC)";
        }
        else
        {
            StatusDetail = catalog.Count > 0
                ? "Chờ nạp (chưa khớp trong Danh mục — có thể sửa trực tiếp)"
                : "Chờ nạp...";
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class BulkImportGradesDialog : Window
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<QueuedImportFileItem> _queue = [];

    public ImportSummaryResult? LatestSummary { get; private set; }
    public string? ImportedSemester { get; private set; }

    public BulkImportGradesDialog(AppShellController shell, IEnumerable<string>? initialPaths = null, string? defaultSemester = null)
    {
        _shell = shell;
        InitializeComponent();

        var semChoices = SemesterCatalog.All.Select(s => s.CanonicalName).ToList();
        FallbackSemesterCombo.ItemsSource = semChoices;

        var preferred = SemesterCatalog.NormalizeSemester(defaultSemester ?? _shell.SelectedSubject?.Semester);
        FallbackSemesterCombo.SelectedItem = semChoices.FirstOrDefault(s => SemesterCatalog.AreSameSemester(s, preferred)) ?? semChoices[0];

        FilesQueueGrid.ItemsSource = _queue;
        UpdateCatalogHintBanner();

        if (initialPaths is not null)
        {
            EnqueuePaths(initialPaths);
        }
        UpdateQueueCounter();
    }

    private void UpdateCatalogHintBanner()
    {
        var count = _shell.Workspace.SubjectCatalog.Count;
        CatalogMatchBannerText.Text = count > 0
            ? $"Đang có {count} môn trong Danh mục Môn học: tự động điền sẵn Tên chuẩn, Mã môn & Tín chỉ (ĐVHT). Bạn vẫn có thể sửa trực tiếp từng ô trước khi Nạp."
            : "Mỗi file Excel đại diện cho 1 môn học. Bạn có thể bấm '📚 Nạp Danh Mục Môn' để phần mềm tự điền Tên chuẩn & Tín chỉ, hoặc sửa trực tiếp từng ô dưới đây.";
    }

    private void EnqueuePaths(IEnumerable<string> rawPaths)
    {
        bool recursive = IncludeSubfoldersCheck?.IsChecked != false;
        var expanded = ExcelImportService.ExpandPathsToExcelFiles(rawPaths, recursive);
        var existingSet = new HashSet<string>(_queue.Select(q => q.FullPath), StringComparer.OrdinalIgnoreCase);

        foreach (var f in expanded)
        {
            var full = Path.GetFullPath(f);
            if (!existingSet.Add(full)) continue;

            var flatSubjects = ExcelImportService.PeekFlatSemesterSubjects(full);
            if (flatSubjects.Count > 0)
            {
                foreach (var sub in flatSubjects)
                {
                    _queue.Add(new QueuedImportFileItem(_queue.Count + 1, full, sub, _shell.Workspace.SubjectCatalog));
                }
            }
            else
            {
                _queue.Add(new QueuedImportFileItem(_queue.Count + 1, full, _shell.Workspace.SubjectCatalog));
            }
        }
        ReindexQueue();
        UpdateQueueCounter();
    }

    private void ReindexQueue()
    {
        for (int i = 0; i < _queue.Count; i++)
            _queue[i].Index = i + 1;
    }

    private void UpdateQueueCounter()
    {
        int distinctFiles = _queue.Select(q => q.FullPath).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        bool hasFlat = _queue.Any(q => q.IsFlatSemesterEntry);
        QueueCounterText.Text = hasFlat
            ? $"{distinctFiles} tệp ({_queue.Count} môn)"
            : $"{_queue.Count} tệp";
        if (_queue.Count > 0 && LatestSummary is null)
        {
            ProgressLabelText.Text = hasFlat
                ? $"Sẵn sàng nạp {distinctFiles} tệp ({_queue.Count} môn — có thể sửa trực tiếp Mã môn, Tên môn, Tín chỉ rồi bấm Nạp)."
                : $"Sẵn sàng nạp {_queue.Count} tệp (kiểm tra nhanh Mã môn, Tên môn, Tín chỉ rồi bấm Nạp).";
        }
    }

    private void OnPickFilesClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Chọn nhiều file Excel Danh sách điểm các môn (Giữ Ctrl hoặc Shift để chọn hàng loạt)",
            Filter = "Tệp bảng tính Excel & CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả tệp (*.*)|*.*",
            Multiselect = true
        };
        if (dlg.ShowDialog(this) == true && dlg.FileNames.Length > 0)
        {
            EnqueuePaths(dlg.FileNames);
        }
    }

    private void OnPickFolderClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog
        {
            Title = "Chọn thư mục chứa các file Excel danh sách điểm của các môn",
            Multiselect = true
        };
        if (dlg.ShowDialog(this) == true && dlg.FolderNames.Length > 0)
        {
            EnqueuePaths(dlg.FolderNames);
        }
    }

    private void OnQuickImportCatalogClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Chọn file Excel Danh mục Môn học (Mã môn, Tên môn, ĐVHT / Tín chỉ)",
            Filter = "Tệp bảng tính Excel & CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả tệp (*.*)|*.*"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            var (added, updated) = SubjectCatalogService.ImportCatalogFromExcel(_shell.Workspace, dlg.FileName);
            _shell.SaveSubjectCatalog();
            UpdateCatalogHintBanner();
            foreach (var item in _queue)
                item.ApplyCatalogMatch(_shell.Workspace.SubjectCatalog);

            MessageBox.Show(
                this,
                $"Đã nạp Danh mục Môn học (+{added} mới, {updated} cập nhật) và tự động đối chiếu lại {_queue.Count} tệp trong hàng đợi!",
                "Nạp Danh mục Môn học",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi đọc file Danh mục Môn học: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnRematchQueueWithCatalogClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _queue)
            item.ApplyCatalogMatch(_shell.Workspace.SubjectCatalog);
    }

    private void OnWindowDragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
        else
        {
            e.Effects = DragDropEffects.None;
        }
    }

    private void OnWindowDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] dropped && dropped.Length > 0)
        {
            EnqueuePaths(dropped);
        }
    }

    private void OnRemoveSelectedFileClick(object sender, RoutedEventArgs e)
    {
        if (FilesQueueGrid.SelectedItem is QueuedImportFileItem item)
        {
            _queue.Remove(item);
            ReindexQueue();
            UpdateQueueCounter();
        }
    }

    private void OnClearQueueClick(object sender, RoutedEventArgs e)
    {
        _queue.Clear();
        BulkProgressBar.Value = 0;
        LatestSummary = null;
        UpdateQueueCounter();
        ProgressLabelText.Text = "Đã làm trống danh sách chờ nạp.";
    }

    private async void OnStartBulkImportClick(object sender, RoutedEventArgs e)
    {
        if (_queue.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 file hoặc thư mục chứa file Excel trước khi nạp!", "Danh sách trống", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        StartImportBtn.IsEnabled = false;
        BulkProgressBar.Value = 0;
        var targetSem = FallbackSemesterCombo.SelectedItem?.ToString() ?? SemesterCatalog.All[0].CanonicalName;
        bool forceSem = ForceTargetSemesterCheck.IsChecked == true;
        ImportedSemester = targetSem;

        var fileList = _queue.ToList();
        var distinctFiles = fileList.Select(f => Path.GetFullPath(f.FullPath)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

        var metaOverrides = fileList
            .Where(f => !f.IsMultiSheet && !f.IsFlatSemesterEntry)
            .ToDictionary(
                f => Path.GetFullPath(f.FullPath),
                f => new SubjectImportOverride(
                    SubjectName: f.TargetSubjectName?.Trim(),
                    SubjectCode: f.TargetSubjectCode?.Trim(),
                    Credits: f.TargetCredits,
                    ExcludeFromSummary: f.ExcludeFromSummary),
                StringComparer.OrdinalIgnoreCase);

        var flatSubjectOverrides = fileList
            .Where(f => f.IsFlatSemesterEntry)
            .ToDictionary(
                f => $"{Path.GetFullPath(f.FullPath)}|{f.SourceSubjectKey}",
                f => new SubjectImportOverride(
                    SubjectName: f.TargetSubjectName?.Trim(),
                    SubjectCode: f.TargetSubjectCode?.Trim(),
                    Credits: f.TargetCredits,
                    ExcludeFromSummary: f.ExcludeFromSummary),
                StringComparer.OrdinalIgnoreCase);

        _shell.SetBusy($"Đang nạp hàng loạt {distinctFiles.Count} tệp Excel ({fileList.Count} dòng môn) vào {targetSem}...", indeterminate: false, progress: 0);

        var totalSummary = await Task.Run(() =>
        {
            return _shell.ImportService.ImportFiles(
                _shell.Workspace,
                distinctFiles,
                targetSem,
                (doneCount, totalCount, path, singleRes) =>
                {
                    var pct = doneCount * 100.0 / Math.Max(1, totalCount);
                    var msg = singleRes.Messages.Count > 0
                        ? "✅ " + string.Join(" | ", singleRes.Messages)
                        : "⚠️ Không có dữ liệu mới";

                    Dispatcher.Invoke(() =>
                    {
                        foreach (var rowItem in fileList.Where(x => x.FullPath.Equals(path, StringComparison.OrdinalIgnoreCase)))
                            rowItem.StatusDetail = msg;

                        BulkProgressBar.Value = pct;
                        ProgressLabelText.Text = $"Đang xử lý ({doneCount}/{totalCount}): {Path.GetFileName(path)}";
                        _shell.SetBusy($"Đang nạp ({doneCount}/{totalCount}): {Path.GetFileName(path)}", indeterminate: false, progress: pct);
                    });
                },
                forceTargetSemester: forceSem,
                subjectMetadataOverrides: metaOverrides,
                flatSubjectOverrides: flatSubjectOverrides);
        });

        LatestSummary = totalSummary;
        _shell.SaveWorkspace(allClassesDirty: true);
        _shell.ClearBusy($"Đã nạp hàng loạt {distinctFiles.Count} tệp: +{totalSummary.ImportedSubjects} môn mới, {totalSummary.ImportedGradeRecords} bản ghi điểm.");

        ProgressLabelText.Text = $"Hoàn tất nạp {distinctFiles.Count} tệp! Môn học mới: +{totalSummary.ImportedSubjects} | Học viên mới: +{totalSummary.ImportedStudents} | Tổng dòng điểm: {totalSummary.ImportedGradeRecords}.";
        StartImportBtn.IsEnabled = true;

        MessageBox.Show(
            this,
            $"Đã nạp hàng loạt hoàn tất {distinctFiles.Count} tệp Excel!\n\n" +
            $"• Môn học mới thêm vào lớp: +{totalSummary.ImportedSubjects} môn\n" +
            $"• Bản ghi điểm đã thu thập: {totalSummary.ImportedGradeRecords} dòng\n" +
            $"• Học viên mới / cập nhật: +{totalSummary.ImportedStudents} / {totalSummary.UpdatedStudents}",
            "Bulk Import hoàn tất",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
