using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;
using SCTCCD.Services;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Pages;

public partial class SqlQueryAuditPage : UserControl
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<CrossSchoolGradeRow> _searchRows = [];
    private readonly ObservableCollection<AppSyncLogRow> _logRows = [];
    private bool _logsLoadedOnce;

    public SqlQueryAuditPage(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();

        CrossSearchGrid.ItemsSource = _searchRows;
        SyncLogsGrid.ItemsSource = _logRows;

        _shell.WorkspaceChanged += (_, _) => RefreshClassFilterItems();
        RefreshClassFilterItems();
        Loaded += async (_, _) => await RunSearchAsync();
    }

    private void RefreshClassFilterItems()
    {
        var previous = ClassFilterCombo.SelectedItem?.ToString();
        ClassFilterCombo.Items.Clear();
        ClassFilterCombo.Items.Add("Tất cả các lớp");
        foreach (var sc in _shell.Workspace.Classes)
        {
            ClassFilterCombo.Items.Add(sc.Name);
        }

        if (!string.IsNullOrWhiteSpace(previous) && ClassFilterCombo.Items.Contains(previous))
            ClassFilterCombo.SelectedItem = previous;
        else
            ClassFilterCombo.SelectedIndex = 0;
    }

    private CrossSchoolGradeSearchFilter BuildSearchFilter()
    {
        string? classFilter = ClassFilterCombo.SelectedIndex > 0
            ? ClassFilterCombo.SelectedItem?.ToString()
            : null;

        string? semesterFilter = null;
        if (SemesterFilterCombo.SelectedItem is ComboBoxItem semItem &&
            semItem.Tag?.ToString() is { } semNum &&
            semNum != "ALL")
        {
            semesterFilter = $"Kỳ {semNum}";
        }

        string resultMode = (ResultFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";

        return new CrossSchoolGradeSearchFilter(
            Keyword: KeywordBox.Text?.Trim(),
            ClassFilter: classFilter,
            SemesterFilter: semesterFilter,
            ResultFilter: resultMode,
            MaxRows: 1500);
    }

    private async Task RunSearchAsync()
    {
        SearchGradesBtn.IsEnabled = false;
        try
        {
            var filter = BuildSearchFilter();
            List<CrossSchoolGradeRow> results;
            bool usedSql = false;

            if (_shell.IsSqlServerMode &&
                (_shell.SettingsService.Current.SqlUseWindowsAuth || !string.IsNullOrEmpty(_shell.SqlStorageService.RuntimeSqlPassword)))
            {
                try
                {
                    results = await _shell.SqlStorageService.QueryCrossSchoolGradesAsync(_shell.SettingsService.Current, filter);
                    usedSql = true;
                }
                catch (Exception ex)
                {
                    results = SqlServerStorageService.QueryLocalWorkspaceGrades(_shell.Workspace, filter);
                    SearchSourceBadgeText.Text = "⚠️ Local JSON (SQL lỗi)";
                    SearchSummaryText.Text = $"Không truy vấn được SQL Server ({ex.Message}) — đang hiển thị {results.Count} dòng từ cache cục bộ.";
                    PopulateSearchGrid(results);
                    return;
                }
            }
            else
            {
                results = SqlServerStorageService.QueryLocalWorkspaceGrades(_shell.Workspace, filter);
            }

            SearchSourceBadgeText.Text = usedSql
                ? $"🗄️ Nguồn: SQL Server ({_shell.SettingsService.Current.SqlDatabaseName})"
                : "💾 Nguồn: Dữ liệu cục bộ";

            PopulateSearchGrid(results);
        }
        finally
        {
            SearchGradesBtn.IsEnabled = true;
        }
    }

    private void PopulateSearchGrid(List<CrossSchoolGradeRow> results)
    {
        _searchRows.Clear();
        foreach (var row in results)
            _searchRows.Add(row);

        int distinctStudents = results.Select(r => $"{r.ClassCode}|{r.StudentCode}").Distinct(StringComparer.OrdinalIgnoreCase).Count();
        int passed = results.Count(r => string.IsNullOrWhiteSpace(r.DropoutFromSemester) && (r.FinalScore ?? -1) >= 5.0);
        int retake = results.Count(r => string.IsNullOrWhiteSpace(r.DropoutFromSemester) && r.FinalScore.HasValue && r.FinalScore.Value < 5.0);

        SearchSummaryText.Text = $"Tìm thấy {results.Count} bản ghi điểm ({distinctStudents} học viên) | Đạt: {passed} | Thi lại: {retake}.";
    }

    private async void OnSearchGradesClick(object sender, RoutedEventArgs e)
        => await RunSearchAsync();

    private async void OnKeywordKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter)
            await RunSearchAsync();
    }

    private async void OnResetSearchClick(object sender, RoutedEventArgs e)
    {
        KeywordBox.Text = string.Empty;
        ClassFilterCombo.SelectedIndex = 0;
        SemesterFilterCombo.SelectedIndex = 0;
        ResultFilterCombo.SelectedIndex = 0;
        await RunSearchAsync();
    }

    private void OnExportSearchExcelClick(object sender, RoutedEventArgs e)
    {
        if (_searchRows.Count == 0)
        {
            MessageBox.Show("Chưa có kết quả tra cứu nào để xuất Excel.", "Xuất Excel", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new SaveFileDialog
        {
            Title = "Lưu kết quả tra cứu chéo toàn trường",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"TraCuuToanTruong_{DateTime.Now:yyyyMMdd_HHmm}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        SqlServerStorageService.ExportCrossSchoolSearchToExcel(_searchRows.ToList(), dlg.FileName);
        _shell.StatusText = $"Đã xuất {_searchRows.Count} dòng tra cứu chéo ra Excel: {dlg.FileName}";
        MessageBox.Show($"Đã xuất {_searchRows.Count} dòng kết quả tra cứu ra tệp:\n{dlg.FileName}", "Xuất Excel thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private async void OnMainTabChanged(object sender, SelectionChangedEventArgs e)
    {
        if (sender is TabControl tc && tc.SelectedIndex == 1 && !_logsLoadedOnce)
        {
            _logsLoadedOnce = true;
            await LoadSyncLogsAsync();
        }
    }

    private async void OnLoadLogsClick(object sender, RoutedEventArgs e)
        => await LoadSyncLogsAsync();

    private async Task LoadSyncLogsAsync()
    {
        if (!_shell.SettingsService.Current.SqlUseWindowsAuth &&
            string.IsNullOrEmpty(_shell.SqlStorageService.RuntimeSqlPassword))
        {
            LogsStatusText.Text = "Đang dùng SQL Login nhưng chưa nhập mật khẩu trong phiên chạy (hãy vào Cài đặt để nhập mật khẩu SQL Server).";
            return;
        }

        LoadLogsBtn.IsEnabled = false;
        try
        {
            var action = (LogActionFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
            int limit = int.TryParse((LogLimitCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString(), out var n) ? n : 200;

            LogsStatusText.Text = "Đang tải nhật ký đồng bộ từ SQL Server...";
            var logs = await _shell.SqlStorageService.GetSyncLogsAsync(_shell.SettingsService.Current, limit, action);

            _logRows.Clear();
            foreach (var l in logs)
                _logRows.Add(l);

            LogsStatusText.Text = $"Đã tải {logs.Count} dòng nhật ký gần nhất từ bảng dbo.AppSyncLogs ({_shell.SettingsService.Current.SqlServerInstance} / {_shell.SettingsService.Current.SqlDatabaseName}).";
        }
        catch (Exception ex)
        {
            LogsStatusText.Text = $"Chưa đọc được nhật ký SQL Server: {ex.Message}";
        }
        finally
        {
            LoadLogsBtn.IsEnabled = true;
        }
    }
}
