using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Dialogs;

public sealed class SemesterChoiceOption
{
    public int Number { get; init; }
    public string DisplayName { get; init; } = string.Empty;

    public override bool Equals(object? obj) => obj is SemesterChoiceOption other && other.Number == Number;
    public override int GetHashCode() => Number.GetHashCode();
}

public sealed class AcademicConductClassRow : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    private bool _isSelected = true;
    private SemesterChoiceOption _selectedSemesterChoice;

    public static IReadOnlyList<SemesterChoiceOption> SemesterChoiceOptions { get; } =
    [
        new() { Number = 1, DisplayName = "Kỳ 1" },
        new() { Number = 2, DisplayName = "Kỳ 2" },
        new() { Number = 3, DisplayName = "Kỳ 3" },
        new() { Number = 4, DisplayName = "Kỳ 4" },
        new() { Number = 5, DisplayName = "Kỳ 5" },
        new() { Number = 6, DisplayName = "Kỳ 6" }
    ];

    public IReadOnlyList<SemesterChoiceOption> AvailableSemesterChoices => SemesterChoiceOptions;

    public SchoolClass SchoolClass { get; init; } = new();
    public string DepartmentId { get; init; } = string.Empty;
    public string DepartmentName { get; init; } = "CHƯA PHÂN NGÀNH";
    public int SelectedSemesterNumber { get; set; } = 1;
    public string ConductAcademicYear { get; set; } = string.Empty;

    public string ClassName => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public string AcademicYears => SchoolClass.AcademicYears;
    public string SemesterDisplay => $"Kỳ {SelectedSemesterNumber}";
    public string ConductYearDisplay => ConductAcademicYear;
    public int StudentCount => SchoolClass.Students.Count(s => s.IsEnrolledInSemester($"Kỳ {SelectedSemesterNumber}") && !s.IsFlaggedDropped);

    public SemesterChoiceOption SelectedSemesterChoice
    {
        get => _selectedSemesterChoice;
        set
        {
            if (value is null || Equals(_selectedSemesterChoice, value)) return;
            _selectedSemesterChoice = value;
            SelectedSemesterNumber = value.Number;
            ConductAcademicYear = ConductAndDepartmentService.ResolveConductAcademicYearForSemester(SchoolClass.AcademicYears, SelectedSemesterNumber);
            OnPropertyChanged();
            OnPropertyChanged(nameof(SemesterDisplay));
            OnPropertyChanged(nameof(ConductYearDisplay));
            OnPropertyChanged(nameof(StudentCount));
            _onChanged();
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

    public AcademicConductClassRow(Action onChanged)
    {
        _onChanged = onChanged;
        _selectedSemesterChoice = SemesterChoiceOptions[0];
    }

    public void RefreshSemesterPreview(int? forcedSemester)
    {
        SelectedSemesterNumber = forcedSemester ?? ConductAndDepartmentService.ResolveLatestNonEmptySemester(SchoolClass);
        _selectedSemesterChoice = SemesterChoiceOptions.FirstOrDefault(o => o.Number == SelectedSemesterNumber) ?? SemesterChoiceOptions[0];
        ConductAcademicYear = ConductAndDepartmentService.ResolveConductAcademicYearForSemester(SchoolClass.AcademicYears, SelectedSemesterNumber);
        OnPropertyChanged(nameof(SelectedSemesterChoice));
        OnPropertyChanged(nameof(SemesterDisplay));
        OnPropertyChanged(nameof(ConductYearDisplay));
        OnPropertyChanged(nameof(StudentCount));
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class AcademicConductSummaryExportDialog : Window
{
    private readonly AppShellController _shell;
    private readonly List<AcademicConductClassRow> _allRows = [];
    private List<AcademicConductClassRow> _filteredRows = [];
    private bool _suppressEvents = true;

    public AcademicConductSummaryExportDialog(AppShellController shell)
    {
        InitializeComponent();
        _shell = shell;

        BuildRows();
        PopulateFilters();
        RestoreLastExportPreferences();
        ApplyFilter();
        _suppressEvents = false;
    }

    private int? GetForcedSemesterNumber()
    {
        var tag = (SemesterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "AUTO";
        return int.TryParse(tag, out var n) ? n : null;
    }

    private void BuildRows()
    {
        _allRows.Clear();
        var forced = GetForcedSemesterNumber();
        foreach (var sc in _shell.Workspace.Classes.OrderBy(c => c.CohortLabel).ThenBy(c => c.Name))
        {
            var dep = ConductAndDepartmentService.FindDepartmentForClass(_shell.Workspace.Departments, sc.Id);
            var row = new AcademicConductClassRow(UpdateSummary)
            {
                SchoolClass = sc,
                DepartmentId = dep?.Id ?? string.Empty,
                DepartmentName = dep?.Name ?? "CHƯA PHÂN NGÀNH",
                IsSelected = true
            };
            row.RefreshSemesterPreview(forced);
            _allRows.Add(row);
        }
    }

    private void PopulateFilters()
    {
        _suppressEvents = true;
        DepartmentFilterCombo.Items.Clear();
        DepartmentFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả ngành", Tag = "ALL" });
        foreach (var dep in _shell.Workspace.Departments)
            DepartmentFilterCombo.Items.Add(new ComboBoxItem { Content = dep.Name, Tag = dep.Id });
        if (_allRows.Any(r => string.IsNullOrEmpty(r.DepartmentId)))
            DepartmentFilterCombo.Items.Add(new ComboBoxItem { Content = "CHƯA PHÂN NGÀNH", Tag = "" });
        DepartmentFilterCombo.SelectedIndex = 0;

        CohortFilterCombo.Items.Clear();
        CohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "ALL" });
        foreach (var c in CohortCatalogHelper.GetDistinctCohortLabels(_shell.Workspace.Classes))
            CohortFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });
        CohortFilterCombo.SelectedIndex = 0;
    }

    private static void SelectComboItemByTag(ComboBox combo, string? tag)
    {
        if (combo.Items.Count == 0) return;
        if (!string.IsNullOrEmpty(tag))
        {
            foreach (var item in combo.Items)
            {
                if (item is ComboBoxItem cbi && string.Equals(cbi.Tag?.ToString(), tag, StringComparison.OrdinalIgnoreCase))
                {
                    combo.SelectedItem = cbi;
                    return;
                }
            }
        }
        else
        {
            foreach (var item in combo.Items)
            {
                if (item is ComboBoxItem cbi && string.Equals(cbi.Tag?.ToString(), string.Empty, StringComparison.OrdinalIgnoreCase))
                {
                    combo.SelectedItem = cbi;
                    return;
                }
            }
        }
        combo.SelectedIndex = 0;
    }

    private static string NormalizeSearch(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return string.Empty;
        var formD = text.Trim().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (var ch in formD)
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(ch switch
            {
                'đ' or 'Đ' => 'd',
                _ => char.ToLowerInvariant(ch)
            });
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    private void RestoreLastExportPreferences()
    {
        var prefs = _shell.SettingsService.Current.LastAcademicConductExport;
        if (prefs is not { HasSavedState: true }) return;

        SelectComboItemByTag(SemesterCombo, prefs.SemesterTag);
        SelectComboItemByTag(DepartmentFilterCombo, prefs.DepartmentFilter);
        SelectComboItemByTag(CohortFilterCombo, prefs.CohortFilter);

        var forcedSem = GetForcedSemesterNumber();
        var perClassMap = prefs.PerClassSemesters is { Count: > 0 }
            ? new Dictionary<string, int>(prefs.PerClassSemesters, StringComparer.OrdinalIgnoreCase)
            : null;
        var selectedSet = prefs.SelectedClassIds is { Count: > 0 }
            ? new HashSet<string>(prefs.SelectedClassIds, StringComparer.OrdinalIgnoreCase)
            : null;

        foreach (var row in _allRows)
        {
            if (perClassMap is not null &&
                perClassMap.TryGetValue(row.SchoolClass.Id, out var savedSem) &&
                savedSem is >= 1 and <= 6)
            {
                row.RefreshSemesterPreview(savedSem);
            }
            else
            {
                row.RefreshSemesterPreview(forcedSem);
            }

            if (selectedSet is not null)
            {
                row.IsSelected = selectedSet.Contains(row.SchoolClass.Id);
            }
        }
    }

    private void SaveCurrentExportPreferences()
    {
        _shell.SettingsService.Current.LastAcademicConductExport = new AcademicConductExportPreferences
        {
            HasSavedState = true,
            SemesterTag = (SemesterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "AUTO",
            CohortFilter = (CohortFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL",
            DepartmentFilter = (DepartmentFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL",
            SelectedClassIds = _allRows.Where(r => r.IsSelected).Select(r => r.SchoolClass.Id).ToList(),
            PerClassSemesters = _allRows.ToDictionary(r => r.SchoolClass.Id, r => r.SelectedSemesterNumber, StringComparer.OrdinalIgnoreCase)
        };
        _shell.SettingsService.Save();
    }

    private void ApplyFilter()
    {
        var depTag = (DepartmentFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        var cohortTag = (CohortFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        var keyword = NormalizeSearch(SearchClassBox?.Text);

        _filteredRows = _allRows
            .Where(r =>
                (depTag == "ALL" || r.DepartmentId.Equals(depTag, StringComparison.OrdinalIgnoreCase)) &&
                (cohortTag == "ALL" || r.SchoolClass.CohortLabel.Equals(cohortTag, StringComparison.OrdinalIgnoreCase)) &&
                (keyword.Length == 0 ||
                 NormalizeSearch(r.ClassName).Contains(keyword, StringComparison.Ordinal) ||
                 NormalizeSearch(r.SchoolClass.ClassCode).Contains(keyword, StringComparison.Ordinal) ||
                 NormalizeSearch(r.DepartmentName).Contains(keyword, StringComparison.Ordinal)))
            .ToList();

        if (ClassesGrid is not null)
            ClassesGrid.ItemsSource = _filteredRows;
        UpdateSummary();
    }

    private void UpdateSummary()
    {
        if (SummaryText is null) return;
        var selected = _allRows.Where(r => r.IsSelected).ToList();
        int depCount = selected.Select(r => r.DepartmentName).Distinct(StringComparer.OrdinalIgnoreCase).Count();
        int studentCount = selected.Sum(r => r.StudentCount);
        SummaryText.Text = $"Đã chọn {selected.Count}/{_allRows.Count} lớp ({depCount} khoa/ngành) • {studentCount} HV • Dữ liệu RL: {_shell.Workspace.ConductRecords.Count} bản ghi";
    }

    private void OnSemesterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        var forced = GetForcedSemesterNumber();
        var targets = _filteredRows.Count > 0 ? _filteredRows : _allRows;
        foreach (var r in targets)
            r.RefreshSemesterPreview(forced);
        UpdateSummary();
    }

    private Dictionary<string, int> BuildPerClassSemesterOverrides()
        => _allRows
            .Where(r => r.IsSelected)
            .ToDictionary(r => r.SchoolClass.Id, r => r.SelectedSemesterNumber, StringComparer.OrdinalIgnoreCase);

    private void OnFilterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        ApplyFilter();
    }

    private void OnSearchTextChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEvents) return;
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

    private void OnExportExcelClick(object sender, RoutedEventArgs e)
    {
        var selected = _allRows.Where(r => r.IsSelected).Select(r => r.SchoolClass).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 lớp học để xuất báo cáo.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Tổng hợp Kết quả Học tập - Rèn luyện (theo Khoa & Tổng hợp)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"TongHop_KQHT_RenLuyen_{selected.Count}Lop_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog(this) != true) return;

        try
        {
            AcademicConductReportService.ExportAcademicConductSummaryWorkbook(
                selected,
                _shell.Workspace,
                dlg.FileName,
                GetForcedSemesterNumber(),
                _shell.SettingsService.Current,
                BuildPerClassSemesterOverrides());

            SaveCurrentExportPreferences();

            MessageBox.Show(
                this,
                $"Đã xuất thành công Báo cáo Tổng hợp Kết quả Học tập - Rèn luyện ({selected.Count} lớp):\n\n{dlg.FileName}",
                "Xuất Excel hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Lỗi xuất Excel:\n{ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintPreviewClick(object sender, RoutedEventArgs e)
    {
        var selected = _allRows.Where(r => r.IsSelected).Select(r => r.SchoolClass).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(this, "Vui lòng tích chọn ít nhất 1 lớp học để xem trước & in.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        SaveCurrentExportPreferences();

        var docs = AcademicConductReportService.BuildPrintableDocuments(
            selected,
            _shell.Workspace,
            GetForcedSemesterNumber(),
            _shell.SettingsService.Current,
            BuildPerClassSemesterOverrides());

        foreach (var (_, doc) in docs)
        {
            new PrintPreviewWindow(doc) { Owner = this }.ShowDialog();
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
