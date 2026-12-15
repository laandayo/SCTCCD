using System.Collections.ObjectModel;
using System.ComponentModel;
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
    private string _targetSubjectName;
    private string _statusDetail = "Chờ nạp...";

    public string FullPath { get; }
    public string FileName => Path.GetFileName(FullPath);
    public string SizeText { get; }

    public int Index
    {
        get => _index;
        set { _index = value; OnPropertyChanged(); }
    }

    public string TargetSubjectName
    {
        get => _targetSubjectName;
        set { _targetSubjectName = value; OnPropertyChanged(); }
    }

    public string StatusDetail
    {
        get => _statusDetail;
        set { _statusDetail = value; OnPropertyChanged(); }
    }

    public QueuedImportFileItem(int index, string fullPath)
    {
        _index = index;
        FullPath = fullPath;
        _targetSubjectName = ExcelImportService.PeekSuggestedSubjectName(fullPath);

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

        if (initialPaths is not null)
        {
            EnqueuePaths(initialPaths);
        }
        UpdateQueueCounter();
    }

    private void EnqueuePaths(IEnumerable<string> rawPaths)
    {
        bool recursive = IncludeSubfoldersCheck?.IsChecked != false;
        var expanded = ExcelImportService.ExpandPathsToExcelFiles(rawPaths, recursive);
        var existingSet = new HashSet<string>(_queue.Select(q => q.FullPath), StringComparer.OrdinalIgnoreCase);

        foreach (var f in expanded)
        {
            var full = Path.GetFullPath(f);
            if (existingSet.Add(full))
            {
                _queue.Add(new QueuedImportFileItem(_queue.Count + 1, full));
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
        QueueCounterText.Text = $"{_queue.Count} tệp";
        if (_queue.Count > 0 && LatestSummary is null)
            ProgressLabelText.Text = $"Sẵn sàng nạp {_queue.Count} tệp (mỗi tệp sẽ tạo môn học theo cột 'Tên môn học sẽ tạo').";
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
        var overrides = fileList.ToDictionary(
            f => Path.GetFullPath(f.FullPath),
            f => f.TargetSubjectName?.Trim() ?? string.Empty,
            StringComparer.OrdinalIgnoreCase);

        _shell.SetBusy($"Đang nạp hàng loạt {fileList.Count} tệp Excel vào {targetSem}...", indeterminate: false, progress: 0);

        var totalSummary = await Task.Run(() =>
        {
            return _shell.ImportService.ImportFiles(
                _shell.Workspace,
                fileList.Select(f => f.FullPath),
                targetSem,
                (doneCount, totalCount, path, singleRes) =>
                {
                    var pct = doneCount * 100.0 / Math.Max(1, totalCount);
                    var msg = singleRes.Messages.Count > 0
                        ? "✅ " + string.Join(" | ", singleRes.Messages)
                        : "⚠️ Không có dữ liệu mới";

                    Dispatcher.Invoke(() =>
                    {
                        var rowItem = fileList.FirstOrDefault(x => x.FullPath.Equals(path, StringComparison.OrdinalIgnoreCase));
                        if (rowItem is not null)
                            rowItem.StatusDetail = msg;

                        BulkProgressBar.Value = pct;
                        ProgressLabelText.Text = $"Đang xử lý ({doneCount}/{totalCount}): {Path.GetFileName(path)}";
                        _shell.SetBusy($"Đang nạp ({doneCount}/{totalCount}): {Path.GetFileName(path)}", indeterminate: false, progress: pct);
                    });
                },
                forceTargetSemester: forceSem,
                subjectNameOverrides: overrides);
        });

        LatestSummary = totalSummary;
        _shell.SaveWorkspace(allClassesDirty: true);
        _shell.ClearBusy($"Đã nạp hàng loạt {fileList.Count} tệp: +{totalSummary.ImportedSubjects} môn mới, {totalSummary.ImportedGradeRecords} bản ghi điểm.");

        ProgressLabelText.Text = $"Hoàn tất nạp {fileList.Count} tệp! Môn học mới: +{totalSummary.ImportedSubjects} | Học viên mới: +{totalSummary.ImportedStudents} | Tổng dòng điểm: {totalSummary.ImportedGradeRecords}.";
        StartImportBtn.IsEnabled = true;

        MessageBox.Show(
            this,
            $"Đã nạp hàng loạt hoàn tất {fileList.Count} tệp Excel!\n\n" +
            $"• Môn học mới thêm vào lớp: +{totalSummary.ImportedSubjects} môn\n" +
            $"• Bản ghi điểm đã thu thập: {totalSummary.ImportedGradeRecords} dòng\n" +
            $"• Học viên mới / cập nhật: +{totalSummary.ImportedStudents} / {totalSummary.UpdatedStudents}",
            "Bulk Import hoàn tất",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
