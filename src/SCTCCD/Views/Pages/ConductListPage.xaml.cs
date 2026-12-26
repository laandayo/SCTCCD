using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public sealed class ConductGridRow
{
    public int Index { get; init; }
    public ConductRecord Raw { get; init; } = new();
    public string StudentCode => Raw.StudentCode;
    public string FirstName => Raw.FirstName;
    public string LastName => Raw.LastName;
    public string BirthDate => Raw.BirthDate;
    public string Gender => Raw.Gender;
    public string ClassDisplay => string.IsNullOrWhiteSpace(Raw.ClassName) ? "—" : Raw.ClassName;
    public string AcademicYear => Raw.AcademicYear;
    public string ScoreDisplay => Raw.Score.HasValue ? Raw.Score.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
    public string Classification => Raw.Classification;
    public string OverallScoreDisplay => Raw.OverallScore.HasValue ? Raw.OverallScore.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
    public string OverallClassification => Raw.OverallClassification;
}

public partial class ConductListPage : UserControl
{
    private readonly AppShellController _shell;
    private List<ConductGridRow> _filteredRows = [];
    private bool _suppressFilter;

    public ConductListPage(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();
        _shell.WorkspaceChanged += (_, _) => ReloadFiltersAndRows();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        ReloadFiltersAndRows();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        bool edit = _shell.IsEditMode;
        ImportConductBtn.IsEnabled = edit;
        ClearFilteredBtn.IsEnabled = edit;
    }

    private void ReloadFiltersAndRows()
    {
        _suppressFilter = true;

        var prevYear = (YearFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        var prevClass = (ClassFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;

        YearFilterCombo.Items.Clear();
        YearFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả năm học", Tag = "" });
        var years = _shell.Workspace.ConductRecords
            .Select(r => r.AcademicYear)
            .Where(y => !string.IsNullOrWhiteSpace(y))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(y => y, StringComparer.OrdinalIgnoreCase)
            .ToList();
        foreach (var y in years)
            YearFilterCombo.Items.Add(new ComboBoxItem { Content = y, Tag = y });
        SelectComboByTag(YearFilterCombo, prevYear);

        ClassFilterCombo.Items.Clear();
        ClassFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả các lớp", Tag = "" });
        var classes = _shell.Workspace.ConductRecords
            .Select(r => r.ClassName)
            .Where(c => !string.IsNullOrWhiteSpace(c))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(c => c, StringComparer.OrdinalIgnoreCase)
            .ToList();
        foreach (var c in classes)
            ClassFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });
        SelectComboByTag(ClassFilterCombo, prevClass);

        _suppressFilter = false;
        ApplyFilter();
    }

    private static void SelectComboByTag(ComboBox combo, string tag)
    {
        for (int i = 0; i < combo.Items.Count; i++)
        {
            if (combo.Items[i] is ComboBoxItem item &&
                string.Equals(item.Tag?.ToString() ?? string.Empty, tag, StringComparison.OrdinalIgnoreCase))
            {
                combo.SelectedIndex = i;
                return;
            }
        }
        if (combo.Items.Count > 0) combo.SelectedIndex = 0;
    }

    private void ApplyFilter()
    {
        var year = (YearFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        var cls = (ClassFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        var rankBucket = (RankFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        var kw = SearchBox?.Text?.Trim() ?? string.Empty;

        var query = _shell.Workspace.ConductRecords.AsEnumerable();
        if (!string.IsNullOrWhiteSpace(year))
            query = query.Where(r => r.AcademicYear.Equals(year, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(cls))
            query = query.Where(r => r.ClassName.Equals(cls, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(rankBucket))
            query = query.Where(r => string.Equals(ConductAndDepartmentService.NormalizeConductBucket(r.Classification, r.Score), rankBucket, StringComparison.OrdinalIgnoreCase));
        if (!string.IsNullOrWhiteSpace(kw))
            query = query.Where(r =>
                r.StudentCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                r.FullName.Contains(kw, StringComparison.OrdinalIgnoreCase));

        int idx = 1;
        _filteredRows = query
            .OrderBy(r => r.AcademicYear, StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.ClassName, StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.LastName, StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.FirstName, StringComparer.OrdinalIgnoreCase)
            .Select(r => new ConductGridRow { Index = idx++, Raw = r })
            .ToList();

        if (ConductGrid is not null)
            ConductGrid.ItemsSource = _filteredRows;
        if (SummaryBadgeText is not null)
            SummaryBadgeText.Text = $"Hiển thị: {_filteredRows.Count}/{_shell.Workspace.ConductRecords.Count} bản ghi";
    }

    private void OnFilterChanged(object sender, EventArgs e)
    {
        if (_suppressFilter) return;
        ApplyFilter();
    }

    private void OnImportConductClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("import danh sách rèn luyện")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Chọn file Excel (.xlsx) Danh sách Rèn luyện",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            Multiselect = true
        };
        if (dlg.ShowDialog() != true || dlg.FileNames.Length == 0) return;

        int totalNew = 0;
        int totalUpdated = 0;
        var allYears = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        try
        {
            foreach (var file in dlg.FileNames)
            {
                var res = ConductAndDepartmentService.ImportConductExcel(_shell.Workspace, file);
                totalNew += res.ImportedCount;
                totalUpdated += res.UpdatedCount;
                foreach (var y in res.YearsDetected) allYears.Add(y);
            }

            _shell.SaveConductRecords();
            ReloadFiltersAndRows();

            var summary = $"Đã nạp {dlg.FileNames.Length} file rèn luyện: +{totalNew} mới, cập nhật {totalUpdated} bản ghi" +
                          (allYears.Count > 0 ? $" (Năm học: {string.Join(", ", allYears.OrderBy(x => x))})." : ".");
            MessageBox.Show(summary, "Import Rèn luyện hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Lỗi import file Excel rèn luyện:\n{ex.Message}", "Lỗi Import", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnClearFilteredClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa danh sách rèn luyện")) return;
        if (_filteredRows.Count == 0) return;

        if (MessageBox.Show(
                $"Xóa {_filteredRows.Count} bản ghi rèn luyện đang hiển thị theo bộ lọc?",
                "Xác nhận xóa",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        var ids = _filteredRows.Select(r => r.Raw.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);
        _shell.Workspace.ConductRecords.RemoveAll(r => ids.Contains(r.Id));
        _shell.SaveConductRecords();
        ReloadFiltersAndRows();
    }

    private void OnOpenAcademicConductReportClick(object sender, RoutedEventArgs e)
    {
        var dlg = new AcademicConductSummaryExportDialog(_shell)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
    }
}
