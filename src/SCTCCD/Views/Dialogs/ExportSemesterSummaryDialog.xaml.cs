using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;

namespace SCTCCD.Views.Dialogs;

public sealed class SelectableSemesterItem : INotifyPropertyChanged
{
    private bool _isSelected;

    public string CanonicalName { get; init; } = string.Empty;
    public string ShortTabName { get; init; } = string.Empty;
    public int SubjectCount { get; init; }
    public int ActiveStudentCount { get; init; }

    public bool IsSelected
    {
        get => _isSelected;
        set { _isSelected = value; OnPropertyChanged(); }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class ExportSemesterSummaryDialog : Window
{
    private readonly SchoolClass _schoolClass;
    private readonly AppSettings _settings;
    private readonly ObservableCollection<SelectableSemesterItem> _items = [];
    private HashSet<string> _excludedRetakeKeys = new(StringComparer.OrdinalIgnoreCase);

    public string? ExportedFilePath { get; private set; }
    public int ExportedSemesterCount { get; private set; }

    public ExportSemesterSummaryDialog(SchoolClass schoolClass, AppSettings settings)
    {
        _schoolClass = schoolClass;
        _settings = settings;
        InitializeComponent();

        ClassInfoText.Text = $"Lớp: {schoolClass.Name} (Tổng danh sách gốc: {schoolClass.Students.Count} học viên)";

        bool anyHasSub = schoolClass.Subjects.Count > 0;
        foreach (var opt in SemesterCatalog.All)
        {
            int subCount = schoolClass.Subjects.Count(s => SemesterCatalog.AreSameSemester(s.Semester, opt.CanonicalName));
            int enrolledCount = schoolClass.Students.Count(st => st.IsEnrolledInSemester(opt.CanonicalName));

            _items.Add(new SelectableSemesterItem
            {
                CanonicalName = opt.CanonicalName,
                ShortTabName = opt.ShortTabName,
                SubjectCount = subCount,
                ActiveStudentCount = enrolledCount,
                IsSelected = anyHasSub ? subCount > 0 : opt.Number <= 3
            });
        }

        // Bổ sung các học kỳ có tên tự đặt ngoài 6 kỳ chuẩn (nếu có)
        var extraSemesters = schoolClass.Subjects
            .Select(s => s.Semester)
            .Where(sem => !string.IsNullOrWhiteSpace(sem) && SemesterCatalog.GetSemesterNumber(sem) == 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        foreach (var extra in extraSemesters)
        {
            int subCount = schoolClass.Subjects.Count(s => string.Equals(s.Semester, extra, StringComparison.OrdinalIgnoreCase));
            int enrolledCount = schoolClass.Students.Count(st => st.IsEnrolledInSemester(extra));
            _items.Add(new SelectableSemesterItem
            {
                CanonicalName = extra,
                ShortTabName = extra.Length > 15 ? extra[..15] : extra,
                SubjectCount = subCount,
                ActiveStudentCount = enrolledCount,
                IsSelected = true
            });
        }

        SemestersGrid.ItemsSource = _items;
    }

    private void OnSelectWithSubjectsClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = item.SubjectCount > 0;
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = true;
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var item in _items) item.IsSelected = false;
    }

    private void OnPreviewRetakeCandidatesClick(object sender, RoutedEventArgs e)
    {
        var chosen = _items.Where(i => i.IsSelected).Select(i => i.CanonicalName).ToList();
        var dlg = new RetakeExamListDialog(
            _schoolClass,
            initialSubject: null,
            _settings,
            semestersScope: chosen,
            initialExcludedKeys: _excludedRetakeKeys,
            selectionOnlyMode: true)
        {
            Owner = this
        };
        if (dlg.ShowDialog() == true)
        {
            _excludedRetakeKeys = new HashSet<string>(dlg.ExcludedRetakeKeys, StringComparer.OrdinalIgnoreCase);
            IncludeRetakeExamSheetsCheck.IsChecked = true;
            RetakeHintText.Text = _excludedRetakeKeys.Count > 0
                ? $"📝 Đã tùy chỉnh Danh sách Thi lại: bỏ tích {_excludedRetakeKeys.Count} lượt học viên khi xuất kèm file Tổng hợp kỳ."
                : "📝 Đã xác nhận giữ toàn bộ học viên thi lại (bao gồm TBKT < 5) khi xuất kèm file Tổng hợp kỳ.";
        }
    }

    private void OnExportClick(object sender, RoutedEventArgs e)
    {
        var chosen = _items.Where(i => i.IsSelected).Select(i => i.CanonicalName).ToList();
        bool includeTk = IncludeCourseTotalTkCheck.IsChecked == true;
        bool highlightDropped = HighlightDroppedStudentsCheck.IsChecked == true;
        bool includeRetake = IncludeRetakeExamSheetsCheck.IsChecked == true;
        bool includeCombinedRetake = IncludeCombinedRetakeSummaryCheck.IsChecked == true;
        if (chosen.Count == 0 && !includeTk && !includeRetake && !includeCombinedRetake)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 học kỳ, Sheet 'TK' hoặc Danh sách Thi lại!", "Chưa chọn nội dung xuất", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var shortCode = !string.IsNullOrWhiteSpace(_schoolClass.ClassCode)
            ? _schoolClass.ClassCode
            : ExcelImportService.BuildClassAcronym(_schoolClass.Name);

        var fileSuffix = includeTk ? $"{chosen.Count}Ky_Va_TK" : $"{chosen.Count}Ky";
        if (includeRetake || includeCombinedRetake) fileSuffix += "_ThiLai";
        var dlg = new SaveFileDialog
        {
            Title = includeTk
                ? $"Xuất Bảng Tổng Hợp ({chosen.Count} Học kỳ + Sheet TK toàn khóa)"
                : $"Xuất Bảng Tổng Hợp Kết Quả Học Tập ({chosen.Count} Học kỳ)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"BangTongHopKetQuaHocTap_{shortCode}_{fileSuffix}_{DateTime.Now:yyyyMMdd}.xlsx"
        };

        if (dlg.ShowDialog(this) != true)
            return;

        try
        {
            BuiltInReportEngine.ExportMultiSemesterSynthesisWorkbook(
                _schoolClass,
                chosen,
                _settings,
                dlg.FileName,
                includeCourseTotalTkSheet: includeTk,
                highlightFlaggedDroppedInsteadOfHiding: highlightDropped,
                includeRetakeExamSheets: includeRetake,
                excludedRetakeKeys: _excludedRetakeKeys,
                includeCombinedRetakeSummarySheet: includeCombinedRetake);
            ExportedFilePath = dlg.FileName;
            ExportedSemesterCount = chosen.Count + (includeTk ? 1 : 0);
            DialogResult = true;
            Close();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Bảng tổng hợp: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
