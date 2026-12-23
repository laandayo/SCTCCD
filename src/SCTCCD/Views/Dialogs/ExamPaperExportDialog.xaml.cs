using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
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

public sealed class ExamTypeChoice
{
    public ExamPaperType Value { get; init; }
    public string DisplayName { get; init; } = string.Empty;

    public override bool Equals(object? obj) => obj is ExamTypeChoice other && other.Value == Value;
    public override int GetHashCode() => Value.GetHashCode();
}

public sealed class ExamPaperRowItem : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private bool _isSelected = true;
    private string _subjectName = string.Empty;
    private ExamTypeChoice _examType;
    private string _examDate = string.Empty;
    private string _examRoom = string.Empty;

    public static IReadOnlyList<ExamTypeChoice> ExamTypeOptions { get; } =
    [
        new() { Value = ExamPaperType.Written, DisplayName = "Viết" },
        new() { Value = ExamPaperType.Practical, DisplayName = "Thực hành" },
        new() { Value = ExamPaperType.English, DisplayName = "Tiếng Anh" }
    ];

    public IReadOnlyList<ExamTypeChoice> AvailableExamTypes => ExamTypeOptions;

    public string SubjectCode { get; set; } = string.Empty;
    public double Credits { get; set; } = 3;
    public string Semester { get; set; } = string.Empty;
    public string SourceLabel { get; set; } = "Lớp";
    public string CreditsDisplay => Credits.ToString("0.#", CultureInfo.InvariantCulture);

    public string SemesterShort
    {
        get
        {
            int n = SemesterCatalog.GetSemesterNumber(Semester);
            return n > 0 ? $"Kỳ {n}" : "—";
        }
    }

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

    public string SubjectName
    {
        get => _subjectName;
        set
        {
            if (_subjectName == value) return;
            _subjectName = value;
            OnPropertyChanged();
        }
    }

    public ExamTypeChoice ExamType
    {
        get => _examType;
        set
        {
            if (value is null || Equals(_examType, value)) return;
            _examType = value;
            OnPropertyChanged();
            _onChanged();
        }
    }

    public string ExamDate
    {
        get => _examDate;
        set
        {
            if (_examDate == value) return;
            _examDate = value;
            OnPropertyChanged();
        }
    }

    public string ExamRoom
    {
        get => _examRoom;
        set
        {
            if (_examRoom == value) return;
            _examRoom = value;
            OnPropertyChanged();
            OnPropertyChanged(nameof(ExamRoomDisplay));
        }
    }

    public string ExamRoomDisplay => string.IsNullOrWhiteSpace(_examRoom) ? "(Chưa chọn)" : _examRoom;

    public ExamPaperRowItem(ExamPaperType suggestedType, Action onChanged)
    {
        _onChanged = onChanged;
        _examType = ExamTypeOptions.FirstOrDefault(x => x.Value == suggestedType) ?? ExamTypeOptions[0];
    }

    public ExamPaperSubjectRequest ToRequest() => new()
    {
        SubjectCode = SubjectCode,
        SubjectName = SubjectName.Trim(),
        Credits = Credits,
        Semester = Semester,
        ExamType = ExamType.Value,
        ExamDate = ExamDate.Trim(),
        ExamRoom = ExamRoom.Trim()
    };

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public sealed class CatalogPickerRow : INotifyPropertyChanged
{
    private bool _isSelected;
    public string SubjectCode { get; init; } = string.Empty;
    public string Name { get; init; } = string.Empty;
    public double Credits { get; init; } = 3;
    public string CreditsDisplay => Credits.ToString("0.#", CultureInfo.InvariantCulture);

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            if (_isSelected == value) return;
            _isSelected = value;
            OnPropertyChanged();
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public sealed class PrintSheetChoice
{
    public string DisplayLabel { get; init; } = string.Empty;
    public GeneratedReportDocument Document { get; init; } = new();
}

public partial class ExamPaperExportDialog : Window
{
    private readonly AppShellController _shell;
    private readonly SchoolClass _schoolClass;
    private readonly ObservableCollection<ExamPaperRowItem> _rows = [];
    private readonly List<CatalogPickerRow> _allCatalogRows = [];
    private bool _suppressFilterEvents;

    public ExamPaperExportDialog(AppShellController shell, SchoolClass schoolClass)
    {
        InitializeComponent();
        _shell = shell;
        _schoolClass = schoolClass;

        ClassInfoText.Text = $"Lớp: {_schoolClass.Name} — Khóa học: {_schoolClass.AcademicYears}";
        SubjectsGrid.ItemsSource = _rows;

        PopulateSemesterFilter();
        BuildCatalogSource();
        LoadClassSubjectsForCurrentFilter();
    }

    private void PopulateSemesterFilter()
    {
        _suppressFilterEvents = true;
        SemesterFilterCombo.Items.Clear();
        SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả học kỳ", Tag = "" });
        foreach (var sem in SemesterCatalog.All)
        {
            SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = sem.CanonicalName, Tag = sem.CanonicalName });
        }

        // Mặc định chọn học kỳ của môn đang chọn (nếu có), ngược lại chọn Kỳ 1
        var preferredSem = _shell.SelectedSubject?.Semester;
        int preferredNum = SemesterCatalog.GetSemesterNumber(preferredSem);
        if (preferredNum >= 1 && preferredNum <= SemesterCatalog.All.Count)
            SemesterFilterCombo.SelectedIndex = preferredNum;
        else
            SemesterFilterCombo.SelectedIndex = 0;

        _suppressFilterEvents = false;
    }

    private string GetSelectedSemesterFilter()
        => (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Tag as string ?? string.Empty;

    private void BuildCatalogSource()
    {
        _allCatalogRows.Clear();
        foreach (var cat in _shell.Workspace.SubjectCatalog)
        {
            _allCatalogRows.Add(new CatalogPickerRow
            {
                SubjectCode = cat.SubjectCode,
                Name = cat.Name,
                Credits = cat.Credits
            });
        }
        ApplyCatalogFilter();
    }

    private void ApplyCatalogFilter()
    {
        var kw = CatalogSearchBox?.Text?.Trim() ?? string.Empty;
        var filtered = _allCatalogRows
            .Where(c => string.IsNullOrWhiteSpace(kw) ||
                        c.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                        c.SubjectCode.Contains(kw, StringComparison.OrdinalIgnoreCase))
            .ToList();

        if (CatalogGrid is not null)
            CatalogGrid.ItemsSource = filtered;

        if (CatalogCountText is not null)
            CatalogCountText.Text = $"Hiển thị {filtered.Count}/{_allCatalogRows.Count} môn trong Danh mục DB";
    }

    private void LoadClassSubjectsForCurrentFilter()
    {
        var semFilter = GetSelectedSemesterFilter();
        int semFilterNum = SemesterCatalog.GetSemesterNumber(semFilter);

        _rows.Clear();
        var subjects = _schoolClass.Subjects
            .Where(s => semFilterNum == 0 || SemesterCatalog.GetSemesterNumber(s.Semester) == semFilterNum)
            .ToList();

        foreach (var sub in subjects)
        {
            var item = new ExamPaperRowItem(ExamPaperExportService.SuggestExamType(sub.Name), UpdateSummary)
            {
                SubjectCode = sub.SubjectCode,
                SubjectName = sub.Name,
                Credits = sub.Credits,
                Semester = string.IsNullOrWhiteSpace(sub.Semester) ? semFilter : sub.Semester,
                SourceLabel = "Lớp",
                ExamDate = sub.ExamDate ?? string.Empty,
                ExamRoom = sub.ExamRoom ?? string.Empty
            };
            _rows.Add(item);
        }

        UpdateSummary();
    }

    private void UpdateSummary()
    {
        if (SummaryStatusText is null) return;
        var selected = _rows.Where(r => r.IsSelected).ToList();
        int totalSheets = selected.Sum(r => ExamPaperExportService.GetSheetNamesForExamType(r.ExamType.Value).Count);
        var semFilter = GetSelectedSemesterFilter();
        int eligibleCount = ExamPaperExportService.GetEligibleStudents(_schoolClass, semFilter).Count;
        SummaryStatusText.Text = $"Đã chọn {selected.Count}/{_rows.Count} môn • Sẽ xuất {selected.Count} file Excel ({totalSheets} sheet) • HV dự thi: {eligibleCount} HV";
    }

    private void OnSemesterFilterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressFilterEvents) return;
        LoadClassSubjectsForCurrentFilter();
    }

    private void OnReloadClassSubjectsClick(object sender, RoutedEventArgs e)
        => LoadClassSubjectsForCurrentFilter();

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

    private void OnToggleCatalogPanelClick(object sender, RoutedEventArgs e)
    {
        CatalogPickerPanel.Visibility = CatalogPickerPanel.Visibility == Visibility.Visible
            ? Visibility.Collapsed
            : Visibility.Visible;
        if (CatalogPickerPanel.Visibility == Visibility.Visible)
        {
            BuildCatalogSource();
            CatalogSearchBox.Focus();
        }
    }

    private void OnCatalogSearchChanged(object sender, TextChangedEventArgs e)
        => ApplyCatalogFilter();

    private void OnAddSelectedCatalogSubjectsClick(object sender, RoutedEventArgs e)
    {
        var picked = _allCatalogRows.Where(c => c.IsSelected).ToList();
        if (picked.Count == 0)
        {
            MessageBox.Show("Hãy tích chọn ít nhất 1 môn học trong Danh mục DB.", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var semFilter = GetSelectedSemesterFilter();
        var assignSem = string.IsNullOrWhiteSpace(semFilter)
            ? SemesterCatalog.All[0].CanonicalName
            : semFilter;

        int added = 0;
        foreach (var cat in picked)
        {
            _rows.Add(new ExamPaperRowItem(ExamPaperExportService.SuggestExamType(cat.Name), UpdateSummary)
            {
                SubjectCode = cat.SubjectCode,
                SubjectName = cat.Name,
                Credits = cat.Credits,
                Semester = assignSem,
                SourceLabel = "DB",
                IsSelected = true
            });
            cat.IsSelected = false;
            added++;
        }

        ApplyCatalogFilter();
        UpdateSummary();
        CatalogPickerPanel.Visibility = Visibility.Collapsed;
        _shell.StatusText = $"Đã thêm {added} môn từ Danh mục DB vào danh sách xuất Biên bản thi.";
    }

    private void OnPickRoomForRowClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.DataContext is not ExamPaperRowItem row) return;
        var dlg = new ExamRoomPickerDialog(_shell, row.ExamRoom, showApplyToAll: true)
        {
            Owner = this
        };
        if (dlg.ShowDialog() == true)
        {
            if (dlg.ApplyToAllSelected)
            {
                foreach (var r in _rows.Where(x => x.IsSelected))
                    r.ExamRoom = dlg.SelectedRoomName;
            }
            row.ExamRoom = dlg.SelectedRoomName;
        }
    }

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        var selected = _rows.Where(r => r.IsSelected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show("Vui lòng tích chọn ít nhất 1 môn học để xuất Excel.", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var requests = selected.Select(r => r.ToRequest()).ToList();

        try
        {
            if (requests.Count == 1)
            {
                var req = requests[0];
                var dlg = new SaveFileDialog
                {
                    Title = $"Xuất Biên bản thi môn {req.SubjectName}",
                    Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                    FileName = ExamPaperExportService.BuildDefaultFileName(_schoolClass, req)
                };
                if (dlg.ShowDialog() != true) return;

                ExamPaperExportService.ExportSubjectExamPaperWorkbook(
                    _schoolClass,
                    req,
                    _shell.SettingsService.Current,
                    dlg.FileName);

                var sheetList = string.Join(", ", ExamPaperExportService.GetSheetNamesForExamType(req.ExamType));
                _shell.StatusText = $"Đã xuất Biên bản thi '{req.SubjectName}' ({sheetList}): {dlg.FileName}";
                MessageBox.Show(
                    $"Đã xuất thành công file Biên bản thi:\n{dlg.FileName}\n\nCác sheet: {sheetList}",
                    "Xuất Excel thành công",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
            else
            {
                var folderDlg = new OpenFolderDialog
                {
                    Title = $"Chọn thư mục lưu {requests.Count} file Biên bản thi (mỗi môn 1 file Excel)"
                };
                if (folderDlg.ShowDialog() != true || string.IsNullOrWhiteSpace(folderDlg.FolderName))
                    return;

                var created = ExamPaperExportService.ExportMultipleExamPaperWorkbooks(
                    _schoolClass,
                    requests,
                    _shell.SettingsService.Current,
                    folderDlg.FolderName);

                _shell.StatusText = $"Đã xuất {created.Count} file Biên bản thi vào thư mục: {folderDlg.FolderName}";
                MessageBox.Show(
                    $"Đã xuất thành công {created.Count} file Excel (mỗi môn 1 file riêng) tại:\n{folderDlg.FolderName}\n\n• " +
                    string.Join("\n• ", created.Select(Path.GetFileName).Take(12)) +
                    (created.Count > 12 ? $"\n... và {created.Count - 12} file khác." : string.Empty),
                    "Xuất Excel thành công",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Không thể xuất file Excel:\n{ex.Message}", "Lỗi xuất Excel", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintPreviewClick(object sender, RoutedEventArgs e)
    {
        var selected = _rows.Where(r => r.IsSelected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show("Vui lòng tích chọn ít nhất 1 môn học để Xem trước & In.", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var choices = new List<PrintSheetChoice>();
        foreach (var row in selected)
        {
            var req = row.ToRequest();
            var docs = ExamPaperExportService.BuildPrintableDocuments(_schoolClass, req, _shell.SettingsService.Current);
            foreach (var (sheetName, doc) in docs)
            {
                choices.Add(new PrintSheetChoice
                {
                    DisplayLabel = $"[{req.SubjectName}] — {sheetName} ({ExamPaperExportService.GetExamTypeDisplayName(req.ExamType)})",
                    Document = doc
                });
            }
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

    private void OnCloseClick(object sender, RoutedEventArgs e)
        => Close();
}
