using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public sealed class ConductGridRow : INotifyPropertyChanged
{
    public int Index { get; init; }
    public ConductRecord Raw { get; init; } = new();

    public string StudentCode
    {
        get => Raw.StudentCode;
        set => Raw.StudentCode = value?.Trim() ?? string.Empty;
    }

    public string FirstName
    {
        get => Raw.FirstName;
        set => Raw.FirstName = value?.Trim() ?? string.Empty;
    }

    public string LastName
    {
        get => Raw.LastName;
        set => Raw.LastName = value?.Trim() ?? string.Empty;
    }

    public string BirthDate
    {
        get => Raw.BirthDate;
        set => Raw.BirthDate = value?.Trim() ?? string.Empty;
    }

    public string Gender
    {
        get => Raw.Gender;
        set => Raw.Gender = value?.Trim() ?? string.Empty;
    }

    public string ClassDisplay => string.IsNullOrWhiteSpace(Raw.ClassName) ? "—" : Raw.ClassName;

    public string AcademicYear
    {
        get => Raw.AcademicYear;
        set => Raw.AcademicYear = ConductAndDepartmentService.NormalizeAcademicYear(value);
    }

    public string ScoreDisplay
    {
        get => Raw.Score.HasValue ? Raw.Score.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
        set
        {
            var s = value?.Trim().Replace(',', '.');
            if (string.IsNullOrWhiteSpace(s)) Raw.Score = null;
            else if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) Raw.Score = Math.Round(d, 2);
            Raw.Classification = ConductAndDepartmentService.ClassifyConductScore(Raw.Score);
            OnPropertyChanged();
            OnPropertyChanged(nameof(Classification));
        }
    }

    public string Classification
    {
        get => Raw.Classification;
        set
        {
            Raw.Classification = value?.Trim() ?? string.Empty;
            OnPropertyChanged();
        }
    }

    public string OverallScoreDisplay
    {
        get => Raw.OverallScore.HasValue ? Raw.OverallScore.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
        set
        {
            var s = value?.Trim().Replace(',', '.');
            if (string.IsNullOrWhiteSpace(s)) Raw.OverallScore = null;
            else if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) Raw.OverallScore = Math.Round(d, 2);
            Raw.OverallClassification = ConductAndDepartmentService.ClassifyConductScore(Raw.OverallScore);
            OnPropertyChanged();
            OnPropertyChanged(nameof(OverallClassification));
        }
    }

    public string OverallClassification
    {
        get => Raw.OverallClassification;
        set
        {
            Raw.OverallClassification = value?.Trim() ?? string.Empty;
            OnPropertyChanged();
        }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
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
        AddYearBtn.IsEnabled = edit;
        NewYearBox.IsReadOnly = !edit;
        CreateBlankRowsBtn.IsEnabled = edit;
        AutoEstimateBtn.IsEnabled = edit;
        ConductGrid.IsReadOnly = !edit;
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
            .Concat(_shell.Workspace.ConductAcademicYears)
            .Where(y => !string.IsNullOrWhiteSpace(y))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(y => y, StringComparer.OrdinalIgnoreCase)
            .ToList();
        foreach (var y in years)
            YearFilterCombo.Items.Add(new ComboBoxItem { Content = y, Tag = y });
        SelectComboByTag(YearFilterCombo, prevYear);

        ClassFilterCombo.Items.Clear();
        ClassFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả các lớp", Tag = "" });
        var classes = _shell.Workspace.Classes
            .Select(c => c.Name)
            .Concat(_shell.Workspace.ConductRecords.Select(r => r.ClassName))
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

    private void OnConductCellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
    {
        if (!_shell.IsEditMode) return;
        Dispatcher.BeginInvoke(() => _shell.SaveConductRecords());
    }

    private SchoolClass? ResolveTargetClass()
    {
        var selectedClassTag = (ClassFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        var match = !string.IsNullOrWhiteSpace(selectedClassTag)
            ? _shell.Workspace.Classes.FirstOrDefault(c => c.Name.Equals(selectedClassTag, StringComparison.OrdinalIgnoreCase))
            : null;
        return match ?? _shell.SelectedClass ?? _shell.Workspace.Classes.FirstOrDefault();
    }

    private void OnAddAcademicYearClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("tạo năm học rèn luyện")) return;
        var raw = NewYearBox.Text?.Trim() ?? string.Empty;
        var norm = ConductAndDepartmentService.NormalizeAcademicYear(raw);
        if (string.IsNullOrWhiteSpace(norm))
        {
            MessageBox.Show("Vui lòng nhập năm học theo định dạng YYYY-YYYY (VD: 2026-2027).", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            NewYearBox.Focus();
            return;
        }

        _shell.AddConductAcademicYear(norm);
        var targetClass = ResolveTargetClass();
        int created = 0;
        if (targetClass is not null)
        {
            created = ConductAndDepartmentService.EnsureBlankConductRowsForClassAndYear(_shell.Workspace, targetClass, norm);
            _shell.SaveConductRecords();
        }

        NewYearBox.Clear();
        ReloadFiltersAndRows();
        SelectComboByTag(YearFilterCombo, norm);
        if (targetClass is not null)
        {
            SelectComboByTag(ClassFilterCombo, targetClass.Name);
            _shell.StatusText = $"Đã tạo năm học {norm} và nạp {created} học viên của lớp '{targetClass.Name}'.";
        }
    }

    private void OnCreateBlankRowsClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("tạo dòng nhập tay rèn luyện")) return;
        var targetClass = ResolveTargetClass();
        if (targetClass is null)
        {
            MessageBox.Show("Vui lòng chọn một lớp ở bộ lọc hoặc thanh trên cùng trước.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var selectedYear = (YearFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        if (string.IsNullOrWhiteSpace(selectedYear))
            selectedYear = ConductAndDepartmentService.NormalizeAcademicYear(NewYearBox.Text);
        if (string.IsNullOrWhiteSpace(selectedYear))
        {
            MessageBox.Show("Hãy chọn một Năm học ở bộ lọc (hoặc tạo năm học mới như 2026-2027) trước khi tạo dòng nhập tay.", "Chưa chọn năm học", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        int created = ConductAndDepartmentService.EnsureBlankConductRowsForClassAndYear(_shell.Workspace, targetClass, selectedYear);
        _shell.SaveConductRecords();
        ReloadFiltersAndRows();
        SelectComboByTag(YearFilterCombo, selectedYear);
        SelectComboByTag(ClassFilterCombo, targetClass.Name);
        _shell.StatusText = $"Đã tạo {created} dòng rèn luyện trống cho lớp '{targetClass.Name}' năm {selectedYear}. Bạn có thể sửa tay trực tiếp trên bảng.";
    }

    private void OnAutoEstimateConductClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("tính điểm rèn luyện tự động")) return;

        var initialClass = ResolveTargetClass();
        if (initialClass is null)
        {
            MessageBox.Show("Chưa có lớp học nào trong cơ sở dữ liệu.", "Thiếu lớp học", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var initialYear = (YearFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        if (string.IsNullOrWhiteSpace(initialYear))
            initialYear = ConductAndDepartmentService.NormalizeAcademicYear(NewYearBox.Text);

        var dlg = new AutoEstimateConductDialog(_shell.Workspace, initialClass, initialYear)
        {
            Owner = Window.GetWindow(this)
        };

        if (dlg.ShowDialog() == true && dlg.Result is not null)
        {
            _shell.SaveConductRecords();
            ReloadFiltersAndRows();
            SelectComboByTag(YearFilterCombo, dlg.Result.AcademicYear);
            SelectComboByTag(ClassFilterCombo, dlg.SelectedClassName);
            _shell.StatusText = dlg.Result.Message;
            MessageBox.Show(dlg.Result.Message, "Tính điểm rèn luyện tự động", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void OnImportConductClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("import danh sách rèn luyện")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Chọn file Word (.docx) hoặc Excel (.xlsx) Đánh giá Rèn luyện",
            Filter = "Word / Excel (*.xlsx;*.xlsm;*.docx)|*.xlsx;*.xlsm;*.docx|Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Word (*.docx)|*.docx",
            Multiselect = true
        };
        if (dlg.ShowDialog() != true || dlg.FileNames.Length == 0) return;

        try
        {
            var excelSheets = ConductAndDepartmentService.GetExcelSheetsForFiles(dlg.FileNames);
            bool hasMultiSheet = excelSheets
                .GroupBy(s => s.FilePath, StringComparer.OrdinalIgnoreCase)
                .Any(g => g.Count() > 1);

            Dictionary<string, HashSet<string>>? selectedSheetsByFile = null;
            if (hasMultiSheet)
            {
                var sheetDlg = new ExcelSheetPickerDialog(excelSheets)
                {
                    Owner = Window.GetWindow(this)
                };
                if (sheetDlg.ShowDialog() != true) return;
                selectedSheetsByFile = sheetDlg.SelectedSheetsByFile;
            }

            var previewRows = ConductAndDepartmentService.ParseConductFilesForPreview(_shell.Workspace, dlg.FileNames, selectedSheetsByFile);
            if (previewRows.Count == 0)
            {
                MessageBox.Show(
                    "Không tìm thấy dữ liệu đánh giá rèn luyện hợp lệ trong các file đã chọn.\nHỗ trợ file Excel bảng tổng hợp năm học, Excel Bảng đánh giá năm học và Word (.docx) Bảng đánh giá học kỳ.",
                    "Không đọc được dữ liệu",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
                return;
            }

            var previewDlg = new ConductImportPreviewDialog(_shell.Workspace, previewRows)
            {
                Owner = Window.GetWindow(this)
            };

            if (previewDlg.ShowDialog() == true && previewDlg.ImportResult is not null)
            {
                _shell.SaveConductRecords();
                ReloadFiltersAndRows();
                MessageBox.Show(previewDlg.ImportResult.Message, "Import Rèn luyện hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Lỗi đọc file Word / Excel rèn luyện:\n{ex.Message}", "Lỗi Import", MessageBoxButton.OK, MessageBoxImage.Error);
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
