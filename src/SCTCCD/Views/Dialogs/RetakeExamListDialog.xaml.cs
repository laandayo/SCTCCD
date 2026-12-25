using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;

namespace SCTCCD.Views.Dialogs;

public sealed class RetakeCandidateRowViewModel : INotifyPropertyChanged
{
    private readonly Action _onToggle;
    private bool _isIncluded;

    public int DisplayIndex { get; }
    public RetakeCandidate Source { get; }
    public string Key => Source.Key;
    public string SubjectName => Source.Subject.Name;
    public string SemesterShort => SemesterCatalog.GetShortTabName(Source.Subject.Semester);
    public string StudentCode => Source.Student.StudentCode;
    public string FullName => Source.Student.FullName;
    public string BirthDate => Source.Student.BirthDate;
    public bool IsLowTestAverage => Source.IsLowTestAverage;
    public string Reason => Source.Reason;
    public string TestAverageDisplay => Fmt(Source.Grade.TestAverage);
    public string Exam1Display => Fmt(Source.Grade.Exam1);
    public string Summary1Display => Fmt(Source.Grade.Summary1);

    public bool IsIncluded
    {
        get => _isIncluded;
        set
        {
            if (_isIncluded == value) return;
            _isIncluded = value;
            Source.IsIncluded = value;
            OnPropertyChanged();
            _onToggle();
        }
    }

    public RetakeCandidateRowViewModel(int displayIndex, RetakeCandidate source, Action onToggle)
    {
        DisplayIndex = displayIndex;
        Source = source;
        _isIncluded = source.IsIncluded;
        _onToggle = onToggle;
    }

    private static string Fmt(double? val)
        => val.HasValue ? val.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class RetakeExamListDialog : Window
{
    private readonly SchoolClass _schoolClass;
    private readonly SubjectModule? _initialSubject;
    private readonly AppSettings _settings;
    private readonly IReadOnlyList<string>? _semestersScope;
    private readonly bool _selectionOnlyMode;
    private readonly HashSet<string> _excludedKeys;
    private readonly ObservableCollection<RetakeCandidateRowViewModel> _rows = [];
    private bool _suppressScope;

    public HashSet<string> ExcludedRetakeKeys { get; private set; } = new(StringComparer.OrdinalIgnoreCase);
    public int SelectedCount => _rows.Count(r => r.IsIncluded);
    public string? ExportedFilePath { get; private set; }

    public RetakeExamListDialog(
        SchoolClass sc,
        SubjectModule? initialSubject,
        AppSettings settings,
        IReadOnlyList<string>? semestersScope = null,
        HashSet<string>? initialExcludedKeys = null,
        bool selectionOnlyMode = false)
    {
        _schoolClass = sc;
        _initialSubject = initialSubject;
        _settings = settings;
        _semestersScope = semestersScope;
        _selectionOnlyMode = selectionOnlyMode;
        _excludedKeys = initialExcludedKeys is not null
            ? new HashSet<string>(initialExcludedKeys, StringComparer.OrdinalIgnoreCase)
            : new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        InitializeComponent();

        ClassSubtitleText.Text = $"Lớp: {sc.Name} — Khóa học: {sc.AcademicYears}";
        RetakeGrid.ItemsSource = _rows;

        if (_initialSubject is not null)
        {
            ExamDateBox.Text = _initialSubject.ExamDate;
            ExamRoomBox.Text = _initialSubject.ExamRoom;
        }

        if (_selectionOnlyMode)
        {
            ScopePanel.Visibility = Visibility.Collapsed;
            ExamMetaPanel.Visibility = Visibility.Collapsed;
            ExportExcelBtn.Visibility = Visibility.Collapsed;
            ExportCombinedSummaryBtn.Visibility = Visibility.Collapsed;
            PrintBtn.Visibility = Visibility.Collapsed;
            ApplySelectionBtn.Visibility = Visibility.Visible;
            Title = "Xem trước & Bỏ tích Học viên Thi lại (Lần 2)";
        }

        _suppressScope = true;
        if (_semestersScope is not null)
            ScopeCombo.SelectedIndex = 2;
        else if (_initialSubject is not null)
            ScopeCombo.SelectedIndex = 0;
        else
            ScopeCombo.SelectedIndex = 2;
        _suppressScope = false;

        LoadCandidates();
    }

    private void OnScopeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressScope) return;
        LoadCandidates();
    }

    private void LoadCandidates()
    {
        _rows.Clear();
        List<RetakeCandidate> candidates;

        if (_semestersScope is not null)
        {
            candidates = GradeCalculator.BuildRetakeCandidatesForSemesters(_schoolClass, _semestersScope, _excludedKeys);
        }
        else
        {
            var tag = (ScopeCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
            if (tag == "CURRENT_SUB" && _initialSubject is not null)
            {
                candidates = GradeCalculator.BuildRetakeCandidatesForSubject(_schoolClass, _initialSubject, _excludedKeys);
            }
            else if (tag == "CURRENT_SEM" && _initialSubject is not null)
            {
                candidates = GradeCalculator.BuildRetakeCandidatesForSemesters(_schoolClass, [_initialSubject.Semester], _excludedKeys);
            }
            else
            {
                candidates = GradeCalculator.BuildRetakeCandidatesForSemesters(_schoolClass, [], _excludedKeys);
            }
        }

        int idx = 1;
        foreach (var c in candidates)
            _rows.Add(new RetakeCandidateRowViewModel(idx++, c, UpdateSummary));

        UpdateSummary();
    }

    private void UpdateSummary()
    {
        int total = _rows.Count;
        int checkedCount = _rows.Count(r => r.IsIncluded);
        int lowTbktCount = _rows.Count(r => r.IsLowTestAverage);
        int subjectCount = _rows.Where(r => r.IsIncluded).Select(r => r.Source.Subject.Id).Distinct().Count();
        CountSummaryText.Text = total == 0
            ? "Chưa có học viên nào thuộc diện thi lại trong phạm vi đã chọn."
            : $"Đã chọn {checkedCount}/{total} lượt thi lại ({subjectCount} môn) • TBKT < 5: {lowTbktCount}";
    }

    private void OnSelectOnlyLowTbktClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows)
            r.IsIncluded = r.IsLowTestAverage;
        UpdateSummary();
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows) r.IsIncluded = true;
        UpdateSummary();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows) r.IsIncluded = false;
        UpdateSummary();
    }

    private void SyncExcludedKeys()
    {
        foreach (var r in _rows)
        {
            if (r.IsIncluded) _excludedKeys.Remove(r.Key);
            else _excludedKeys.Add(r.Key);
        }
        ExcludedRetakeKeys = new HashSet<string>(_excludedKeys, StringComparer.OrdinalIgnoreCase);
    }

    private List<(SubjectModule Subject, List<StudentProfile> Students)> BuildSelectedGroups()
    {
        return _rows
            .Where(r => r.IsIncluded)
            .GroupBy(r => r.Source.Subject.Id)
            .Select(g => (g.First().Source.Subject, g.Select(x => x.Source.Student).ToList()))
            .ToList();
    }

    private void OnApplySelectionClick(object sender, RoutedEventArgs e)
    {
        SyncExcludedKeys();
        DialogResult = true;
        Close();
    }

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        var groups = BuildSelectedGroups();
        if (groups.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học viên để xuất Danh sách Thi lại.", "Chưa chọn học viên", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var shortCode = !string.IsNullOrWhiteSpace(_schoolClass.ClassCode)
            ? _schoolClass.ClassCode
            : ExcelImportService.BuildClassAcronym(_schoolClass.Name);
        var defaultName = groups.Count == 1
            ? $"DS_ThiLai_Lan2_{groups[0].Subject.Name}_{DateTime.Now:yyyyMMdd}.xlsx"
            : $"DS_ThiLai_Lan2_{shortCode}_{groups.Count}Mon_{DateTime.Now:yyyyMMdd}.xlsx";

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách học sinh dự thi KT (Lần 2)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = defaultName
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            BuiltInReportEngine.ExportRetakeExamListWorkbook(
                _schoolClass,
                groups,
                _settings,
                dlg.FileName,
                ExamDateBox.Text.Trim(),
                ExamRoomBox.Text.Trim());
            ExportedFilePath = dlg.FileName;
            MessageBox.Show(this, $"Đã xuất thành công Danh sách Thi lại ({groups.Count} môn, {SelectedCount} lượt HV) ra:\n\n{dlg.FileName}", "Xuất Excel hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Danh sách Thi lại: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnExportCombinedSummaryClick(object sender, RoutedEventArgs e)
    {
        var groups = BuildSelectedGroups();
        if (groups.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học viên để xuất Danh sách Thi lại gộp mọi môn.", "Chưa chọn học viên", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var shortCode = !string.IsNullOrWhiteSpace(_schoolClass.ClassCode)
            ? _schoolClass.ClassCode
            : ExcelImportService.BuildClassAcronym(_schoolClass.Name);

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách học viên thi lại gộp mọi môn trong lớp (1 Sheet)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DS_ThiLai_TongHop_{shortCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            BuiltInReportEngine.ExportCombinedClassRetakeSummaryWorkbook(
                _schoolClass,
                groups,
                dlg.FileName,
                settings: _settings);
            ExportedFilePath = dlg.FileName;

            var semTabs = groups
                .Select(g => SemesterCatalog.GetShortTabName(g.Subject.Semester))
                .Where(t => !string.IsNullOrWhiteSpace(t))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(t => SemesterCatalog.GetSemesterNumber(t))
                .ToList();

            MessageBox.Show(
                this,
                $"Đã xuất thành công Danh sách Thi lại ({groups.Count} môn, {SelectedCount} lượt HV) thành {semTabs.Count} Sheet ({string.Join(", ", semTabs)}):\n\n{dlg.FileName}",
                "Xuất Excel hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Danh sách Thi lại gộp: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnOpenRetakeStudyMenuClick(object sender, RoutedEventArgs e)
    {
        if (RetakeStudyMenuBtn.ContextMenu is null) return;
        RetakeStudyMenuBtn.ContextMenu.PlacementTarget = RetakeStudyMenuBtn;
        RetakeStudyMenuBtn.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Top;
        RetakeStudyMenuBtn.ContextMenu.IsOpen = true;
    }

    private void OnExportRetakeStudyExcelClick(object sender, RoutedEventArgs e)
    {
        var groups = BuildSelectedGroups();
        if (groups.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học viên để xuất Danh sách Học lại.", "Chưa chọn học viên", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var shortCode = !string.IsNullOrWhiteSpace(_schoolClass.ClassCode)
            ? _schoolClass.ClassCode
            : ExcelImportService.BuildClassAcronym(_schoolClass.Name);

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách học sinh học lại (1 lớp = 1 file, mỗi kỳ 1 Sheet)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DS_HocLai_{shortCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            BuiltInReportEngine.ExportRetakeStudyListWorkbook(
                _schoolClass,
                groups,
                dlg.FileName,
                settings: _settings);
            ExportedFilePath = dlg.FileName;

            var semTabs = groups
                .Select(g => SemesterCatalog.GetShortTabName(g.Subject.Semester))
                .Where(t => !string.IsNullOrWhiteSpace(t))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(t => SemesterCatalog.GetSemesterNumber(t))
                .ToList();

            MessageBox.Show(
                this,
                $"Đã xuất thành công Danh sách Học lại ({groups.Count} môn, {SelectedCount} lượt HV) thành {semTabs.Count} Sheet ({string.Join(", ", semTabs)}):\n\n{dlg.FileName}",
                "Xuất Excel hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Danh sách Học lại: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintRetakeStudyClick(object sender, RoutedEventArgs e)
    {
        var groups = BuildSelectedGroups();
        if (groups.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học viên để in Danh sách Học lại.", "Chưa chọn học viên", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var docs = BuiltInReportEngine.BuildRetakeStudyPrintableDocuments(_schoolClass, groups, _settings);
        if (docs.Count == 0) return;

        if (docs.Count > 1)
        {
            MessageBox.Show(
                this,
                $"Có {docs.Count} học kỳ có học viên học lại ({string.Join(", ", docs.Select(d => d.SemesterTab))}). Hệ thống sẽ mở lần lượt từng kỳ để bạn xem trước và in A4.",
                "In Danh sách Học lại theo từng kỳ",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }

        foreach (var (_, doc) in docs)
        {
            var win = new PrintPreviewWindow(doc) { Owner = this };
            win.ShowDialog();
        }
    }

    private void OnPrintClick(object sender, RoutedEventArgs e)
    {
        var groups = BuildSelectedGroups();
        if (groups.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học viên để in Danh sách Thi lại.", "Chưa chọn học viên", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var first = groups[0];
        if (groups.Count > 1)
        {
            MessageBox.Show(this, $"Bản in xem trước sẽ mở môn đầu tiên: '{first.Subject.Name}' ({first.Students.Count} HV). Nếu muốn xuất tất cả {groups.Count} môn cùng lúc, hãy nhấn 'Xuất Excel Riêng (Mẫu Lần 2)'.", "Thông báo in", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        var doc = BuiltInReportEngine.BuildRetakeExamPrintableDocument(
            _schoolClass,
            first.Subject,
            first.Students,
            _settings,
            ExamDateBox.Text.Trim(),
            ExamRoomBox.Text.Trim());
        var win = new PrintPreviewWindow(doc) { Owner = this };
        win.ShowDialog();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e)
    {
        SyncExcludedKeys();
        DialogResult = false;
        Close();
    }
}
