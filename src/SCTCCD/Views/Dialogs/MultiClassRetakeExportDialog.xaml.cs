using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;

namespace SCTCCD.Views.Dialogs;

public sealed class MultiClassRetakeRow : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private bool _isSelected;

    public SchoolClass SchoolClass { get; init; } = new();
    public List<(SubjectModule Subject, List<StudentProfile> Students)> Groups { get; init; } = [];

    public string ClassName => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public int SubjectCount => Groups.Count;
    public int RetakeCount => Groups.Sum(g => g.Students.Count);
    public string SemestersSummary => string.Join(", ",
        Groups.Select(g => SemesterCatalog.GetShortTabName(g.Subject.Semester))
              .Where(s => !string.IsNullOrWhiteSpace(s))
              .Distinct(StringComparer.OrdinalIgnoreCase)
              .OrderBy(s => SemesterCatalog.GetSemesterNumber(s)));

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

    public MultiClassRetakeRow(Action onChanged)
    {
        _onChanged = onChanged;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class MultiClassRetakeExportDialog : Window
{
    private readonly AppSettings _settings;
    private readonly List<MultiClassRetakeRow> _allRows = [];
    private List<MultiClassRetakeRow> _filteredRows = [];
    private bool _suppressFilter;

    public MultiClassRetakeExportDialog(
        IReadOnlyList<SchoolClass> allClasses,
        SchoolClass? preferredClass,
        AppSettings settings)
    {
        InitializeComponent();
        _settings = settings;

        BuildRows(allClasses, preferredClass);
        PopulateCohortFilter();
        ApplyFilter();
    }

    private void BuildRows(IReadOnlyList<SchoolClass> allClasses, SchoolClass? preferredClass)
    {
        _allRows.Clear();
        foreach (var sc in allClasses)
        {
            var candidates = GradeCalculator.BuildRetakeCandidatesForSemesters(sc, []);
            if (candidates.Count == 0) continue;

            var groups = candidates
                .GroupBy(c => c.Subject.Id)
                .Select(g => (g.First().Subject, g.Select(x => x.Student).ToList()))
                .ToList();

            if (groups.Count == 0) continue;

            _allRows.Add(new MultiClassRetakeRow(UpdateSummary)
            {
                SchoolClass = sc,
                Groups = groups,
                IsSelected = preferredClass is null || sc.Id.Equals(preferredClass.Id, StringComparison.OrdinalIgnoreCase)
            });
        }
    }

    private void PopulateCohortFilter()
    {
        _suppressFilter = true;
        CohortFilterCombo.Items.Clear();
        CohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "" });

        var cohorts = _allRows
            .Select(r => r.SchoolClass.CohortLabel)
            .Where(c => !string.IsNullOrWhiteSpace(c))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(c => c, StringComparer.OrdinalIgnoreCase)
            .ToList();

        foreach (var c in cohorts)
            CohortFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });

        CohortFilterCombo.SelectedIndex = 0;
        _suppressFilter = false;
    }

    private void ApplyFilter()
    {
        var cohort = (CohortFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        var kw = SearchClassBox?.Text?.Trim() ?? string.Empty;

        _filteredRows = _allRows
            .Where(r =>
                (string.IsNullOrWhiteSpace(cohort) || r.SchoolClass.CohortLabel.Equals(cohort, StringComparison.OrdinalIgnoreCase)) &&
                (string.IsNullOrWhiteSpace(kw) ||
                 r.ClassName.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                 r.SchoolClass.ClassCode.Contains(kw, StringComparison.OrdinalIgnoreCase)))
            .ToList();

        if (ClassesGrid is not null)
            ClassesGrid.ItemsSource = _filteredRows;

        UpdateSummary();
    }

    private void UpdateSummary()
    {
        if (SummaryText is null) return;
        if (_allRows.Count == 0)
        {
            SummaryText.Text = "Hiện chưa có lớp nào có học viên thi lại.";
            return;
        }
        var selected = _allRows.Where(r => r.IsSelected).ToList();
        int totalSubjects = selected.Sum(r => r.SubjectCount);
        int totalStudents = selected.Sum(r => r.RetakeCount);
        SummaryText.Text = $"Đã chọn {selected.Count}/{_allRows.Count} lớp có thi lại • {totalSubjects} môn • {totalStudents} lượt HV";
    }

    private void OnFilterChanged(object sender, EventArgs e)
    {
        if (_suppressFilter) return;
        ApplyFilter();
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _filteredRows) r.IsSelected = true;
        UpdateSummary();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _filteredRows) r.IsSelected = false;
        UpdateSummary();
    }

    private List<(SchoolClass SchoolClass, List<(SubjectModule Subject, List<StudentProfile> Students)> Groups)> GetSelectedEntries()
        => _allRows
            .Where(r => r.IsSelected)
            .Select(r => (r.SchoolClass, r.Groups))
            .ToList();

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        var entries = GetSelectedEntries();
        if (entries.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 lớp để xuất Excel.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách học sinh thi lại gộp nhiều lớp (1 Sheet)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DS_ThiLai_NhieuLop_{entries.Count}Lop_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            BuiltInReportEngine.ExportMultiClassRetakeSingleSheetWorkbook(entries, dlg.FileName, _settings);
            MessageBox.Show(
                this,
                $"Đã xuất thành công Danh sách Thi lại của {entries.Count} lớp vào chung 1 Sheet:\n\n{dlg.FileName}",
                "Xuất Excel hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Danh sách Thi lại: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintPreviewClick(object sender, RoutedEventArgs e)
    {
        var entries = GetSelectedEntries();
        if (entries.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 lớp để xem trước và in.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var doc = BuiltInReportEngine.BuildMultiClassRetakePrintableDocument(entries, _settings);
        new PrintPreviewWindow(doc) { Owner = this }.ShowDialog();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
