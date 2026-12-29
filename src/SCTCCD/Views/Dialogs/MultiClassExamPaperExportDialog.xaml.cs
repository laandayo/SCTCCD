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
    public int WrittenSubjects { get; init; }
    public int WrittenTurns { get; init; }
    public int PracticalSubjects { get; init; }
    public int PracticalTurns { get; init; }
    public int EnglishSubjects { get; init; }
    public int EnglishTurns { get; init; }
    public string ExamTypeBreakdownDisplay => $"V:{WrittenSubjects} • TH:{PracticalSubjects} • TA:{EnglishSubjects}";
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
        SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả các kỳ có lịch", Tag = 0 });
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
        var prevSelection = _rows.ToDictionary(
            r => $"{r.SchoolClass.Id}|{r.ResolvedSemesterNumber}",
            r => r.IsSelected,
            StringComparer.OrdinalIgnoreCase);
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
            var semNumbers = semFilter.HasValue && semFilter.Value > 0
                ? [semFilter.Value]
                : ExamPaperExportService.GetScheduledSemesterNumbers(_shell.Workspace, sc.Id);

            foreach (var resolvedSem in semNumbers)
            {
                if (resolvedSem <= 0) continue;

                // Nếu ở chế độ Thi Lại mà kỳ đó chưa có lịch thi thì bỏ qua
                var hasScheduleInSem = _shell.Workspace.ExamPaperSchedules.Any(x =>
                    x.ClassId.Equals(sc.Id, StringComparison.OrdinalIgnoreCase) &&
                    SemesterCatalog.GetSemesterNumber(x.Semester) == resolvedSem);
                if (!hasScheduleInSem) continue;

                var requests = ExamPaperExportService.BuildRequestsFromSavedSchedule(_shell.Workspace, sc, resolvedSem, retakeOnly);
                if (!retakeOnly && requests.Count == 0) continue;

                int countVal;
                string countDisplay;
                string tip;
                int wSub = 0, wTurn = 0, pSub = 0, pTurn = 0, eSub = 0, eTurn = 0;

                if (retakeOnly)
                {
                    var lines = new List<string>();
                    int turns = 0;
                    foreach (var req in requests)
                    {
                        int n = ExamPaperExportService.GetRetakeStudentsForSubject(sc, req).Count;
                        turns += n;
                        switch (req.ExamType)
                        {
                            case ExamPaperType.Practical: pSub++; pTurn += n; break;
                            case ExamPaperType.English: eSub++; eTurn += n; break;
                            default: wSub++; wTurn += n; break;
                        }
                        lines.Add($"• {req.SubjectName} ({ExamPaperExportService.GetExamTypeDisplayName(req.ExamType)}): {n} HV");
                    }
                    countVal = turns;
                    countDisplay = $"{turns} lượt";
                    tip = requests.Count == 0
                        ? $"Kỳ {resolvedSem}: Các môn trong lịch thi chưa có học viên thi lại."
                        : $"Kỳ {resolvedSem} — Viết: {wSub} ({wTurn} lượt) | Thực hành: {pSub} ({pTurn} lượt) | Tiếng Anh: {eSub} ({eTurn} lượt)\n{string.Join("\n", lines.Take(15))}";
                }
                else
                {
                    var semName = SemesterCatalog.All.FirstOrDefault(x => x.Number == resolvedSem)?.CanonicalName;
                    countVal = ExamPaperExportService.GetEligibleStudents(sc, semName).Count;
                    countDisplay = $"{countVal} HV";
                    foreach (var req in requests)
                    {
                        switch (req.ExamType)
                        {
                            case ExamPaperType.Practical: pSub++; pTurn += countVal; break;
                            case ExamPaperType.English: eSub++; eTurn += countVal; break;
                            default: wSub++; wTurn += countVal; break;
                        }
                    }
                    tip = $"Kỳ {resolvedSem} — Viết: {wSub} | Thực hành: {pSub} | Tiếng Anh: {eSub}\n" +
                          string.Join("\n", requests.Take(15).Select(r => $"• {r.SubjectName} ({ExamPaperExportService.GetExamTypeDisplayName(r.ExamType)})"));
                }

                var key = $"{sc.Id}|{resolvedSem}";
                bool isSelected = prevSelection.TryGetValue(key, out var prev)
                    ? prev
                    : (!retakeOnly || requests.Count > 0);

                _rows.Add(new MultiClassExamPaperRow(UpdateSummary)
                {
                    SchoolClass = sc,
                    ResolvedSemesterNumber = resolvedSem,
                    SubjectCount = requests.Count,
                    WrittenSubjects = wSub,
                    WrittenTurns = wTurn,
                    PracticalSubjects = pSub,
                    PracticalTurns = pTurn,
                    EnglishSubjects = eSub,
                    EnglishTurns = eTurn,
                    StudentOrTurnCount = countVal,
                    StudentCountDisplay = countDisplay,
                    DetailTooltip = tip,
                    IsSelected = isSelected
                });
            }
        }

        UpdateSummary();
    }

    private void UpdateSummary()
    {
        if (SummaryText is null) return;
        var selected = _rows.Where(r => r.IsSelected && r.SubjectCount > 0).ToList();
        int distinctClasses = selected.Select(r => r.SchoolClass.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        int totalSubjects = selected.Sum(r => r.SubjectCount);
        int wSub = selected.Sum(r => r.WrittenSubjects);
        int wTurn = selected.Sum(r => r.WrittenTurns);
        int pSub = selected.Sum(r => r.PracticalSubjects);
        int pTurn = selected.Sum(r => r.PracticalTurns);
        int eSub = selected.Sum(r => r.EnglishSubjects);
        int eTurn = selected.Sum(r => r.EnglishTurns);

        if (IsRetakeOnlyMode())
        {
            int totalTurns = wTurn + pTurn + eTurn;
            SummaryText.Text = $"🔁 Thi lại • {selected.Count} mục ({distinctClasses} lớp) • {totalSubjects} file ({totalTurns} lượt) • Viết: {wSub} ({wTurn} lượt) | TH: {pSub} ({pTurn} lượt) | TA: {eSub} ({eTurn} lượt)";
        }
        else
        {
            SummaryText.Text = $"📝 Thi lần 1 • {selected.Count} mục ({distinctClasses} lớp) • {totalSubjects} file • Viết: {wSub} | TH: {pSub} | TA: {eSub}";
        }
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
        var selectedPairs = _rows
            .Where(r => r.IsSelected && r.SubjectCount > 0)
            .Select(r => (r.SchoolClass, r.ResolvedSemesterNumber))
            .ToList();
        if (selectedPairs.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 mục lớp - kỳ có môn thi hợp lệ để xuất Excel.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        int distinctClasses = selectedPairs.Select(p => p.SchoolClass.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        var folderDlg = new OpenFolderDialog
        {
            Title = $"Chọn thư mục lưu Biên bản {(retakeOnly ? "thi lại" : "thi")} cho {selectedPairs.Count} mục ({distinctClasses} lớp)"
        };
        if (folderDlg.ShowDialog() != true || string.IsNullOrWhiteSpace(folderDlg.FolderName))
            return;

        try
        {
            var created = ExamPaperExportService.ExportMultiClassExamPaperWorkbooks(
                _shell.Workspace,
                selectedPairs,
                retakeOnly,
                _shell.SettingsService.Current,
                folderDlg.FolderName,
                createClassSubfolders: CreateSubfolderCheck.IsChecked == true);

            _shell.StatusText = $"Đã xuất {created.Count} file Biên bản {(retakeOnly ? "thi lại" : "thi")} cho {selectedPairs.Count} mục ({distinctClasses} lớp).";
            MessageBox.Show(
                this,
                $"Đã xuất thành công {created.Count} file Excel cho {selectedPairs.Count} mục ({distinctClasses} lớp) tại:\n{folderDlg.FolderName}\n\n• " +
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
        var selectedRows = _rows
            .Where(r => r.IsSelected && r.SubjectCount > 0)
            .ToList();
        if (selectedRows.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng chọn ít nhất 1 mục lớp - kỳ có môn thi hợp lệ để Xem trước & In.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var choices = new List<PrintSheetChoice>();
        foreach (var row in selectedRows)
        {
            var requests = ExamPaperExportService.BuildRequestsFromSavedSchedule(_shell.Workspace, row.SchoolClass, row.ResolvedSemesterNumber, retakeOnly);
            foreach (var req in requests)
            {
                int stCount = ExamPaperExportService.GetStudentsForExamPaper(row.SchoolClass, req).Count;
                var docs = ExamPaperExportService.BuildPrintableDocuments(row.SchoolClass, req, _shell.SettingsService.Current);
                var modeTag = retakeOnly ? "[THI LẠI] " : string.Empty;
                foreach (var (sheetName, doc) in docs)
                {
                    choices.Add(new PrintSheetChoice
                    {
                        DisplayLabel = $"{modeTag}[{row.ClassName} — Kỳ {row.ResolvedSemesterNumber}] • [{req.SubjectName}] — {sheetName} ({ExamPaperExportService.GetExamTypeDisplayName(req.ExamType)} • {stCount} HV)",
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
