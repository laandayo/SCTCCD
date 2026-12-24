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
    private string _examSession = "Sáng";
    private DateTime? _examDateValue = DateTime.Today;
    private string _examRoom = string.Empty;

    public static IReadOnlyList<ExamTypeChoice> ExamTypeOptions { get; } =
    [
        new() { Value = ExamPaperType.Written, DisplayName = "Viết" },
        new() { Value = ExamPaperType.Practical, DisplayName = "Thực hành" },
        new() { Value = ExamPaperType.English, DisplayName = "Tiếng Anh" }
    ];

    public static IReadOnlyList<string> SessionOptions { get; } = ["Sáng", "Chiều"];

    public IReadOnlyList<ExamTypeChoice> AvailableExamTypes => ExamTypeOptions;
    public IReadOnlyList<string> AvailableSessions => SessionOptions;

    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string ClassId { get; set; } = string.Empty;
    public string SubjectCode { get; set; } = string.Empty;
    public double Credits { get; set; } = 3;
    public string Semester { get; set; } = string.Empty;
    public string SourceLabel { get; set; } = "DB";
    public long AddedOrder { get; set; }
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
            _onChanged();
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

    public string ExamSession
    {
        get => _examSession;
        set
        {
            var normalized = string.Equals(value, "Chiều", StringComparison.OrdinalIgnoreCase) ? "Chiều" : "Sáng";
            if (_examSession == normalized) return;
            _examSession = normalized;
            OnPropertyChanged();
            _onChanged();
        }
    }

    public DateTime? ExamDateValue
    {
        get => _examDateValue;
        set
        {
            if (_examDateValue == value) return;
            _examDateValue = value;
            OnPropertyChanged();
            _onChanged();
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
            _onChanged();
        }
    }

    public string ExamRoomDisplay => string.IsNullOrWhiteSpace(_examRoom) ? "(Chưa chọn)" : _examRoom;

    public string FormatExamDateForOutput()
    {
        var d = (_examDateValue ?? DateTime.Today).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        return $"{_examSession} {d}";
    }

    public ExamPaperRowItem(ExamPaperType suggestedType, Action onChanged)
    {
        _onChanged = onChanged;
        _examType = ExamTypeOptions.FirstOrDefault(x => x.Value == suggestedType) ?? ExamTypeOptions[0];
    }

    public ExamPaperScheduleItem ToScheduleItem() => new()
    {
        Id = Id,
        ClassId = ClassId,
        Semester = Semester,
        SubjectCode = SubjectCode,
        SubjectName = SubjectName.Trim(),
        Credits = Credits,
        SourceLabel = SourceLabel,
        ExamType = (int)ExamType.Value,
        ExamSession = ExamSession,
        ExamDateIso = (_examDateValue ?? DateTime.Today).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        ExamRoom = ExamRoom.Trim(),
        IsSelected = IsSelected,
        AddedOrder = AddedOrder
    };

    public ExamPaperSubjectRequest ToRequest(string activeSemester) => new()
    {
        SubjectCode = SubjectCode,
        SubjectName = SubjectName.Trim(),
        Credits = Credits,
        Semester = string.IsNullOrWhiteSpace(activeSemester) ? Semester : activeSemester,
        ExamType = ExamType.Value,
        ExamDate = FormatExamDateForOutput(),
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
    private bool _suppressPersist;
    private long _lastTick;

    public ExamPaperExportDialog(AppShellController shell, SchoolClass schoolClass)
    {
        InitializeComponent();
        _shell = shell;
        _schoolClass = schoolClass;

        ClassInfoText.Text = $"Lớp: {_schoolClass.Name} — Khóa học: {_schoolClass.AcademicYears}";
        SubjectsGrid.ItemsSource = _rows;

        PopulateSemesterFilter();
        BuildCatalogSource();
        LoadSavedScheduleForCurrentSemester();
    }

    private long NextOrderTick()
    {
        long now = DateTime.UtcNow.Ticks;
        if (now <= _lastTick) now = _lastTick + 1;
        _lastTick = now;
        return now;
    }

    private void PopulateSemesterFilter()
    {
        _suppressFilterEvents = true;
        SemesterFilterCombo.Items.Clear();
        foreach (var sem in SemesterCatalog.All)
        {
            SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = sem.CanonicalName, Tag = sem.CanonicalName });
        }

        // Ưu tiên chọn học kỳ đã có lịch lưu gần đây nhất của lớp này để người dùng mở lại thấy ngay lịch đang soạn
        var latestSaved = _shell.Workspace.ExamPaperSchedules
            .Where(x => x.ClassId.Equals(_schoolClass.Id, StringComparison.OrdinalIgnoreCase))
            .OrderByDescending(x => x.AddedOrder)
            .FirstOrDefault();

        int targetSemNum = latestSaved is not null
            ? SemesterCatalog.GetSemesterNumber(latestSaved.Semester)
            : SemesterCatalog.GetSemesterNumber(_shell.SelectedSubject?.Semester);

        if (targetSemNum >= 1 && targetSemNum <= SemesterCatalog.All.Count)
            SemesterFilterCombo.SelectedIndex = targetSemNum - 1;
        else
            SemesterFilterCombo.SelectedIndex = 0;

        _suppressFilterEvents = false;
    }

    private string GetSelectedSemester()
        => (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Tag as string ?? SemesterCatalog.All[0].CanonicalName;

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

    private void LoadSavedScheduleForCurrentSemester()
    {
        var activeSem = GetSelectedSemester();
        int activeSemNum = SemesterCatalog.GetSemesterNumber(activeSem);

        _suppressPersist = true;
        _rows.Clear();

        var saved = _shell.Workspace.ExamPaperSchedules
            .Where(x => x.ClassId.Equals(_schoolClass.Id, StringComparison.OrdinalIgnoreCase) &&
                        SemesterCatalog.GetSemesterNumber(x.Semester) == activeSemNum)
            .OrderByDescending(x => x.AddedOrder)
            .ToList();

        foreach (var s in saved)
        {
            if (s.AddedOrder > _lastTick) _lastTick = s.AddedOrder;
            DateTime parsedDate = DateTime.TryParseExact(
                s.ExamDateIso,
                "yyyy-MM-dd",
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out var dt)
                ? dt
                : DateTime.Today;

            var examType = Enum.IsDefined(typeof(ExamPaperType), s.ExamType)
                ? (ExamPaperType)s.ExamType
                : ExamPaperExportService.SuggestExamType(s.SubjectName);

            _rows.Add(new ExamPaperRowItem(examType, OnRowEdited)
            {
                Id = string.IsNullOrWhiteSpace(s.Id) ? Guid.NewGuid().ToString("N") : s.Id,
                ClassId = _schoolClass.Id,
                SubjectCode = s.SubjectCode,
                SubjectName = s.SubjectName,
                Credits = s.Credits,
                Semester = activeSem,
                SourceLabel = string.IsNullOrWhiteSpace(s.SourceLabel) ? "DB" : s.SourceLabel,
                ExamSession = string.IsNullOrWhiteSpace(s.ExamSession) ? "Sáng" : s.ExamSession,
                ExamDateValue = parsedDate,
                ExamRoom = s.ExamRoom,
                IsSelected = s.IsSelected,
                AddedOrder = s.AddedOrder
            });
        }

        _suppressPersist = false;
        UpdateSummary(savedToDbHint: saved.Count > 0);
    }

    private void PersistCurrentSchedule()
    {
        if (_suppressPersist) return;
        var activeSem = GetSelectedSemester();
        int activeSemNum = SemesterCatalog.GetSemesterNumber(activeSem);

        _shell.Workspace.ExamPaperSchedules.RemoveAll(x =>
            x.ClassId.Equals(_schoolClass.Id, StringComparison.OrdinalIgnoreCase) &&
            SemesterCatalog.GetSemesterNumber(x.Semester) == activeSemNum);

        foreach (var row in _rows.OrderByDescending(r => r.AddedOrder))
        {
            row.ClassId = _schoolClass.Id;
            row.Semester = activeSem;
            _shell.Workspace.ExamPaperSchedules.Add(row.ToScheduleItem());
        }

        _shell.SaveExamPaperSchedules();
        UpdateSummary(savedToDbHint: true);
    }

    private void OnRowEdited()
    {
        if (_suppressPersist) return;
        PersistCurrentSchedule();
    }

    private void UpdateSummary(bool savedToDbHint = false)
    {
        if (SummaryStatusText is null) return;
        var selected = _rows.Where(r => r.IsSelected).ToList();
        int totalSheets = selected.Sum(r => ExamPaperExportService.GetSheetNamesForExamType(r.ExamType.Value).Count);
        var activeSem = GetSelectedSemester();
        int eligibleCount = ExamPaperExportService.GetEligibleStudents(_schoolClass, activeSem).Count;
        var dbHint = savedToDbHint ? " • 💾 Đã lưu lịch" : string.Empty;
        SummaryStatusText.Text = $"Đã chọn {selected.Count}/{_rows.Count} môn • {selected.Count} file Excel ({totalSheets} sheet) • HV dự thi: {eligibleCount} HV{dbHint}";
    }

    private void OnSemesterFilterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressFilterEvents) return;
        LoadSavedScheduleForCurrentSemester();
    }

    private void OnAppendClassSubjectsClick(object sender, RoutedEventArgs e)
    {
        var activeSem = GetSelectedSemester();
        int activeSemNum = SemesterCatalog.GetSemesterNumber(activeSem);
        var subjects = _schoolClass.Subjects
            .Where(s => SemesterCatalog.GetSemesterNumber(s.Semester) == activeSemNum)
            .ToList();

        if (subjects.Count == 0)
        {
            MessageBox.Show($"Lớp hiện chưa có môn học nào thuộc {activeSem}. Bạn có thể bấm 'Thêm môn từ Danh mục DB'.", "Không có môn của lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        int added = 0;
        _suppressPersist = true;
        foreach (var sub in subjects)
        {
            if (_rows.Any(r => r.SubjectName.Equals(sub.Name, StringComparison.OrdinalIgnoreCase)))
                continue;

            var item = new ExamPaperRowItem(ExamPaperExportService.SuggestExamType(sub.Name), OnRowEdited)
            {
                ClassId = _schoolClass.Id,
                SubjectCode = sub.SubjectCode,
                SubjectName = sub.Name,
                Credits = sub.Credits,
                Semester = activeSem,
                SourceLabel = "Lớp",
                ExamSession = "Sáng",
                ExamDateValue = DateTime.Today,
                ExamRoom = sub.ExamRoom ?? string.Empty,
                IsSelected = true,
                AddedOrder = NextOrderTick()
            };
            _rows.Insert(0, item); // Mới thêm nhất lên trên cùng
            added++;
        }
        _suppressPersist = false;
        PersistCurrentSchedule();
        _shell.StatusText = added > 0
            ? $"Đã nạp thêm {added} môn của lớp vào lịch thi {activeSem}."
            : $"Các môn của lớp trong {activeSem} đều đã có sẵn trong lịch thi.";
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        _suppressPersist = true;
        foreach (var r in _rows) r.IsSelected = true;
        _suppressPersist = false;
        PersistCurrentSchedule();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        _suppressPersist = true;
        foreach (var r in _rows) r.IsSelected = false;
        _suppressPersist = false;
        PersistCurrentSchedule();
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

        var activeSem = GetSelectedSemester();
        int added = 0;
        _suppressPersist = true;
        foreach (var cat in picked)
        {
            var item = new ExamPaperRowItem(ExamPaperExportService.SuggestExamType(cat.Name), OnRowEdited)
            {
                ClassId = _schoolClass.Id,
                SubjectCode = cat.SubjectCode,
                SubjectName = cat.Name,
                Credits = cat.Credits,
                Semester = activeSem,
                SourceLabel = "DB",
                ExamSession = "Sáng",
                ExamDateValue = DateTime.Today,
                IsSelected = true,
                AddedOrder = NextOrderTick()
            };
            _rows.Insert(0, item); // Mới thêm nhất lên trên cùng
            cat.IsSelected = false;
            added++;
        }
        _suppressPersist = false;

        ApplyCatalogFilter();
        PersistCurrentSchedule();
        CatalogPickerPanel.Visibility = Visibility.Collapsed;
        _shell.StatusText = $"Đã thêm {added} môn từ Danh mục DB vào lịch thi {activeSem} và lưu vào Database.";
    }

    private void OnIncrementDateClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.DataContext is not ExamPaperRowItem row) return;
        row.ExamDateValue = (row.ExamDateValue ?? DateTime.Today).AddDays(1);
    }

    private void OnRemoveRowClick(object sender, RoutedEventArgs e)
    {
        if (sender is not Button btn || btn.DataContext is not ExamPaperRowItem row) return;
        _rows.Remove(row);
        PersistCurrentSchedule();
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
            _suppressPersist = true;
            if (dlg.ApplyToAllSelected)
            {
                foreach (var r in _rows.Where(x => x.IsSelected))
                    r.ExamRoom = dlg.SelectedRoomName;
            }
            row.ExamRoom = dlg.SelectedRoomName;
            _suppressPersist = false;
            PersistCurrentSchedule();
        }
    }

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        var activeSem = GetSelectedSemester();
        var selected = _rows.Where(r => r.IsSelected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show("Vui lòng tích chọn ít nhất 1 môn học để xuất Excel.", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var requests = selected.Select(r => r.ToRequest(activeSem)).ToList();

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
        var activeSem = GetSelectedSemester();
        var selected = _rows.Where(r => r.IsSelected).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show("Vui lòng tích chọn ít nhất 1 môn học để Xem trước & In.", "Chưa chọn môn", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var choices = new List<PrintSheetChoice>();
        foreach (var row in selected)
        {
            var req = row.ToRequest(activeSem);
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
