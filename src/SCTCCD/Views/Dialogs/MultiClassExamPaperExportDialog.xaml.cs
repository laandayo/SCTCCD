using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Dialogs;

public sealed class MultiClassExamPaperRow : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private bool _isSelected = true;

    public SchoolClass SchoolClass { get; init; } = new();
    public string ClassName => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public int ResolvedSemesterNumber { get; init; }
    public string SemesterDisplay => ResolvedSemesterNumber > 0 ? $"Kỳ {ResolvedSemesterNumber}" : "—";
    public int SubjectCount { get; init; }
    public string SubjectCountDisplay => $"{SubjectCount} môn";
    public int StudentOrTurnCount { get; init; }
    public string StudentCountDisplay { get; init; } = "0 HV";
    public string DetailTooltip { get; init; } = string.Empty;

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (_isSelected == value) return;
            _isSelected = value;
            OnPropertyChanged();
            _onChanged();
        }
    }

    public MultiClassExamPaperRow(Action onChanged) => _onChanged = onChanged;

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class MultiClassExamPaperExportDialog : Window
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<MultiClassExamPaperRow> _rows = [];
    private bool _suppressEvents = true;

    public MultiClassExamPaperExportDialog(AppShellController shell, bool initialRetakeOnly = false)
    {
        InitializeComponent();
        _shell = shell;

        ExamModeCombo.SelectedIndex = initialRetakeOnly ? 1 : 0;

        SemesterFilterCombo.Items.Clear();
        SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = "Tự động — Kỳ mới nhất có lịch", Tag = 0 });
        foreach (var sem in SemesterCatalog.All)
            SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = sem.ShortTabName + " — " + sem.CanonicalName, Tag = sem.Number });
        SemesterFilterCombo.SelectedIndex = 0;

        CohortFilterCombo.Items.Clear();
        CohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "ALL" });
        foreach (var c in CohortCatalogHelper.GetDistinctCohortLabels(shell.Workspace.Classes))
            CohortFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });
        CohortFilterCombo.SelectedIndex = 0;

        ClassesGrid.ItemsSource = _rows;
        _suppressEvents = false;
        RebuildRows();
    }

    private bool IsRetakeOnlyMode()
        => string.Equals((ExamModeCombo?.SelectedItem as ComboBoxItem)?.Tag as string, "Retake", StringComparison.OrdinalIgnoreCase);

    private int? GetSemesterFilter()
    {
        if (SemesterFilterCombo?.SelectedItem is ComboBoxItem item && item.Tag is int num && num > 0)
            return num;
        return null;
    }

    private void OnFilterOrModeChanged(object sender, EventArgs e)
    {
        if (_suppressEvents) return;
        RebuildRows();
    }

    private void RebuildRows()
    {
        var prevSelection = _rows.ToDictionary(r => r.SchoolClass.Id, r => r.IsSelected, StringComparer.OrdinalIgnoreCase);
        bool retakeOnly = IsRetakeOnlyMode();
        var semFilter = GetSemesterFilter();
        var cohort = (CohortFilterCombo?.SelectedItem as ComboBoxItem)?.Tag as string ?? "ALL";
        var kw = SearchClassBox?.Text?.Trim() ?? string.Empty;

        var scheduledClassIds = _shell.Workspace.ExamPaperSchedules
            .Select(x => x.ClassId)
            .Where(id => !string.IsNullOrWhiteSpace(id))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var classes = CohortCatalogHelper.FilterClassesByCohort(_shell.Workspace.Classes, cohort)
            .Where(sc => scheduledClassIds.Contains(sc.Id))
            .Where(sc => string.IsNullOrWhiteSpace(kw) ||
                         sc.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                         sc.ClassCode.Contains(kw, StringComparison.OrdinalIgnoreCase))
            .OrderBy(sc => sc.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        _rows.Clear();
        foreach (var sc in classes)
        {
            int resolvedSem = semFilter ?? ExamPaperExportService.ResolveLatestScheduledSemesterNumber(_shell.Workspace, sc.Id);
            if (resolvedSem <= 0) continue;

            var requests = ExamPaperExportService.BuildRequestsFromSavedSchedule(_shell.Workspace, sc, semFilter, retakeOnly);
            if (!retakeOnly && requests.Count == 0) continue;

            int countVal;
            string countDisplay;
            string tip;
            if (retakeOnly)
            {
                var lines = new List<string>();
                int turns = 0;
                foreach (var req in requests)
                {
                    int n = ExamPaperExportService.GetRetakeStudentsForSubject(sc, req).Count;
                    turns += n;
                    lines.Add($"• {req.SubjectName}: {n} HV");
                }
                countVal = turns;
                countDisplay = $"{turns} lượt";
                tip = requests.Count == 0
                    ? "Các môn trong lịch thi chưa có học viên thi lại."
                    : $"Môn có thi lại ({requests.Count} môn):\n{string.Join("\n", lines.Take(15))}";
            }
            else
            {
                var semName = SemesterCatalog.All.FirstOrDefault(x => x.Number == resolvedSem)?.CanonicalName;
                countVal = ExamPaperExportService.GetEligibleStudents(sc, semName).Count;
                countDisplay = $"{countVal} HV";
                tip = $"Danh sách môn sẽ xuất ({requests.Count} môn):\n" +
                      string.Join("\n", requests.Take(15).Select(r => $"• {r.SubjectName} ({ExamPaperExportService.GetExamTypeDisplayName(r.ExamType)})"));
            }

            bool isSelected = prevSelection.TryGetValue(sc.Id, out var prev)
                ? prev
                : (!retakeOnly || requests.Count > 0);

            _rows.Add(new MultiClassExamPaperRow(UpdateSummary)
            {
                SchoolClass = sc,
                ResolvedSemesterNumber = resolvedSem,
                SubjectCount = requests.Count,
                StudentOrTurnCount = countVal,
                StudentCountDisplay = countDisplay,
                DetailTooltip = tip,
                IsSelected = isSelected
            });
        }

        UpdateSummary();
    }

    private void UpdateSummary()
    {
        if (SummaryText is null) return;
        var selected = _rows.Where(r => r.IsSelected && r.SubjectCount > 0).ToList();
        int totalSubjects = selected.Sum(r => r.SubjectCount);
        var modeLabel = IsRetakeOnlyMode() ? "🔁 Thi lại" : "📝 Thi lần 1";
        SummaryText.Text = $"{modeLabel} • Đã chọn {selected.Count}/{_rows.Count} lớp có môn hợp lệ • Tổng {totalSubjects} file Excel (mỗi môn 1 file)";
    }

    private void OnSelectRetakeClassesOnlyClick(object sender, RoutedEventArgs e)
    {
        if (!IsRetakeOnlyMode())
        {
            _suppressEvents = true;
            ExamModeCombo.SelectedIndex = 1;
            _suppressEvents = false;
            RebuildRows();
        }

        foreach (var r in _rows)
            r.IsSelected = r.SubjectCount > 0;
        UpdateSummary();
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows) r.IsSelected = true;
        UpdateSummary();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows) r.IsSelected = false;
        UpdateSummary();
    }

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        bool retakeOnly = IsRetakeOnlyMode();
        var selectedClasses = _rows
            .Where(r => r.IsSelected && r.SubjectCount > 0)
            .Select(r => r.SchoolClass)
            .ToList();
        if (selectedClasses.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 lớp có môn thi hợp lệ để xuất Excel.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var folderDlg = new OpenFolderDialog
        {
            Title = $"Chọn thư mục lưu Biên bản {(retakeOnly ? "thi lại" : "thi")} cho {selectedClasses.Count} lớp"
        };
        if (folderDlg.ShowDialog() != true || string.IsNullOrWhiteSpace(folderDlg.FolderName))
            return;

        try
        {
            var created = ExamPaperExportService.ExportMultiClassExamPaperWorkbooks(
                _shell.Workspace,
                selectedClasses,
                GetSemesterFilter(),
                retakeOnly,
                _shell.SettingsService.Current,
                folderDlg.FolderName,
                createClassSubfolders: CreateSubfolderCheck.IsChecked == true);

            _shell.StatusText = $"Đã xuất {created.Count} file Biên bản {(retakeOnly ? "thi lại" : "thi")} cho {selectedClasses.Count} lớp.";
            MessageBox.Show(
                this,
                $"Đã xuất thành công {created.Count} file Excel cho {selectedClasses.Count} lớp tại:\n{folderDlg.FolderName}\n\n• " +
                string.Join("\n• ", created.Select(Path.GetFileName).Take(14)) +
                (created.Count > 14 ? $"\n... và {created.Count - 14} file khác." : string.Empty),
                "Xuất Excel hàng loạt thành công",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Excel hàng loạt:\n{ex.Message}", "Lỗi xuất Excel", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintPreviewClick(object sender, RoutedEventArgs e)
    {
        bool retakeOnly = IsRetakeOnlyMode();
        var semFilter = GetSemesterFilter();
        var selectedClasses = _rows
            .Where(r => r.IsSelected && r.SubjectCount > 0)
            .Select(r => r.SchoolClass)
            .ToList();
        if (selectedClasses.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 lớp có môn thi hợp lệ để Xem trước & In.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var choices = new List<PrintSheetChoice>();
        foreach (var sc in selectedClasses)
        {
            var requests = ExamPaperExportService.BuildRequestsFromSavedSchedule(_shell.Workspace, sc, semFilter, retakeOnly);
            foreach (var req in requests)
            {
                int stCount = ExamPaperExportService.GetStudentsForExamPaper(sc, req).Count;
                var docs = ExamPaperExportService.BuildPrintableDocuments(sc, req, _shell.SettingsService.Current);
                var modeTag = retakeOnly ? "[THI LẠI] " : string.Empty;
                foreach (var (sheetName, doc) in docs)
                {
                    choices.Add(new PrintSheetChoice
                    {
                        DisplayLabel = $"{modeTag}[{sc.Name}] • [{req.SubjectName}] — {sheetName} ({ExamPaperExportService.GetExamTypeDisplayName(req.ExamType)} • {stCount} HV)",
                        Document = doc
                    });
                }
            }
        }

        if (choices.Count == 0)
        {
            MessageBox.Show(this, "Không có biểu mẫu nào để xem trước & in.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        if (choices.Count == 1)
        {
            new PrintPreviewWindow(choices[0].Document) { Owner = this }.ShowDialog();
            return;
        }

        PrintSheetListBox.ItemsSource = choices;
        PrintSheetListBox.SelectedIndex = 0;
        PrintPickerPanel.Visibility = Visibility.Visible;
    }

    private void OnOpenSelectedPrintSheetClick(object sender, RoutedEventArgs e)
    {
        if (PrintSheetListBox.SelectedItem is not PrintSheetChoice choice) return;
        new PrintPreviewWindow(choice.Document) { Owner = this }.ShowDialog();
    }

    private void OnPrintSheetDoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (PrintSheetListBox.SelectedItem is not PrintSheetChoice choice) return;
        new PrintPreviewWindow(choice.Document) { Owner = this }.ShowDialog();
    }

    private void OnClosePrintPickerClick(object sender, RoutedEventArgs e)
        => PrintPickerPanel.Visibility = Visibility.Collapsed;

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
