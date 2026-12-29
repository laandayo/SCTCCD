using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Services;
using SCTCCD.Settings;
using SCTCCD.Themes;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Pages;

public partial class SettingsPage : UserControl
{
    private readonly AppShellController _shell;
    private UpdateCheckResult? _latestUpdate;
    private bool _suppressEvents;

    public SettingsPage(AppShellController shell)
    {
        _shell = shell;
        _suppressEvents = true;
        InitializeComponent();
        _suppressEvents = false;

        AboutTitleText.Text = $"{AppMetadata.AppName} — Phiên bản {AppMetadata.VersionTag} ({AppMetadata.AuthorLabel})";
        AboutRepoText.Text = $"Kho lưu trữ chính thức: {AppMetadata.RepositoryUrl}";

        LoadFormValues();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        bool edit = _shell.IsEditMode;
        SaveSqlBtn.IsEnabled = edit;
        PushSqlBtn.IsEnabled = edit;
    }

    private void LoadFormValues()
    {
        _suppressEvents = true;
        var cfg = _shell.SettingsService.Current;

        ThemeCombo.SelectedIndex = string.Equals(cfg.Theme, "Dark", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        FontSizeCombo.SelectedIndex = cfg.BaseFontSize switch
        {
            <= 12.8 => 0,
            >= 14.2 => 2,
            _ => 1
        };
        SkipIntroCheck.IsChecked = cfg.SkipIntroAnimation;

        GovBodyBox.Text = cfg.GoverningBody;
        SchoolNameBox.Text = cfg.SchoolName;
        ProvinceBox.Text = cfg.ProvinceName;
        PrincipalBox.Text = cfg.PrincipalName;
        VicePrincipalBox.Text = cfg.VicePrincipalName;
        TrainingHeadBox.Text = cfg.TrainingHeadName;
        DeptHeadBox.Text = cfg.DepartmentHeadName;
        CompilerBox.Text = cfg.CompilerName;

        TestWeightBox.Text = cfg.TestWeight.ToString("0.##", CultureInfo.InvariantCulture);
        ExamWeightBox.Text = cfg.ExamWeight.ToString("0.##", CultureInfo.InvariantCulture);
        MinTbktBox.Text = cfg.MinEligibleTestAverage.ToString("0.#", CultureInfo.InvariantCulture);
        MaxAbsenceBox.Text = cfg.MaxAllowedAbsencePercent.ToString("0.#", CultureInfo.InvariantCulture);

        StorageModeCombo.SelectedIndex = string.Equals(cfg.StorageMode, "SqlServer", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        SqlServerBox.Text = cfg.SqlServerInstance;
        SqlDatabaseBox.Text = cfg.SqlDatabaseName;
        SqlAuthModeCombo.SelectedIndex = cfg.SqlUseWindowsAuth ? 0 : 1;
        SqlUserBox.Text = cfg.SqlUsername;
        SqlPasswordBox.Password = _shell.SqlStorageService.RuntimeSqlPassword ?? string.Empty;
        SqlTrustCertCheck.IsChecked = cfg.SqlTrustServerCertificate;
        UpdateSqlAuthInputsState();
        SqlStatusText.Text = _shell.IsSqlServerMode
            ? $"Đang chọn chế độ SQL Server ({cfg.SqlServerInstance} / {cfg.SqlDatabaseName}). Nhấn 'Kiểm Tra Kết Nối' để xác nhận."
            : "Chế độ hiện tại: Local JSON. Chọn 'SQL Server (SSMS 2022)' nếu muốn lưu tập trung trên SQL Server.";
        _suppressEvents = false;
    }

    private void OnThemeComboChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        if (ThemeCombo.SelectedItem is ComboBoxItem item)
        {
            var theme = item.Tag?.ToString() ?? "Light";
            _shell.SettingsService.Current.Theme = theme;
            _shell.SettingsService.Save();
            ThemeManager.ApplyTheme(theme, _shell.IsInspectMode);
        }
    }

    private void OnFontSizeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        if (FontSizeCombo.SelectedItem is ComboBoxItem item &&
            double.TryParse(item.Tag?.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out var fs))
        {
            _shell.SettingsService.Current.BaseFontSize = fs;
            _shell.SettingsService.Save();
            if (Application.Current?.MainWindow is not null)
                Application.Current.MainWindow.FontSize = fs;
        }
    }

    private void OnSaveConfigEvent(object sender, RoutedEventArgs e)
    {
        if (_suppressEvents) return;
        _shell.SettingsService.Current.SkipIntroAnimation = SkipIntroCheck.IsChecked == true;
        _shell.SettingsService.Save();
    }

    private void OnSaveUnitSettingsClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("lưu cấu hình đơn vị")) return;
        var cfg = _shell.SettingsService.Current;
        cfg.GoverningBody = GovBodyBox.Text.Trim();
        cfg.SchoolName = SchoolNameBox.Text.Trim();
        cfg.ProvinceName = ProvinceBox.Text.Trim();
        cfg.PrincipalName = PrincipalBox.Text.Trim();
        cfg.VicePrincipalName = VicePrincipalBox.Text.Trim();
        cfg.TrainingHeadName = TrainingHeadBox.Text.Trim();
        cfg.DepartmentHeadName = DeptHeadBox.Text.Trim();
        cfg.CompilerName = CompilerBox.Text.Trim();

        if (double.TryParse(TestWeightBox.Text.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var tw))
            cfg.TestWeight = tw;
        if (double.TryParse(ExamWeightBox.Text.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var ew))
            cfg.ExamWeight = ew;
        if (double.TryParse(MinTbktBox.Text.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var minTb))
            cfg.MinEligibleTestAverage = minTb;
        if (double.TryParse(MaxAbsenceBox.Text.Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var maxAb))
            cfg.MaxAllowedAbsencePercent = maxAb;

        _shell.SettingsService.Save();
        _shell.NotifyWorkspaceMutated();
        _shell.StatusText = "Đã lưu thông tin đơn vị đào tạo & quy chế xét điểm.";
        MessageBox.Show("Đã lưu cấu hình đơn vị ký biểu mẫu & quy chế tính điểm thành công!", "Cài đặt", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private async void OnCheckUpdateClick(object sender, RoutedEventArgs e)
    {
        CheckUpdateBtn.IsEnabled = false;
        ApplyUpdateBtn.IsEnabled = false;
        UpdateProgressBar.Visibility = Visibility.Visible;
        UpdateProgressBar.IsIndeterminate = true;
        UpdateStatusText.Text = "Đang kết nối tới GitHub Releases API...";

        var res = await _shell.UpdateService.CheckForUpdatesAsync();
        _latestUpdate = res;

        UpdateProgressBar.IsIndeterminate = false;
        UpdateProgressBar.Visibility = Visibility.Collapsed;
        CheckUpdateBtn.IsEnabled = true;

        UpdateStatusText.Text = res.IsUpdateAvailable
            ? $"{res.StatusMessage} — Gói tải: {res.AssetName} ({res.AssetSizeFormatted})"
            : res.StatusMessage;

        if (!string.IsNullOrWhiteSpace(res.ReleaseNotes))
        {
            ReleaseNotesBox.Visibility = Visibility.Visible;
            ReleaseNotesBox.Text = $"Ghi chú phát hành ({res.ReleaseTitle}):\n{res.ReleaseNotes}";
        }

        ApplyUpdateBtn.IsEnabled = res.IsUpdateAvailable;
    }

    private async void OnApplyUpdateClick(object sender, RoutedEventArgs e)
    {
        if (_latestUpdate is null || !_latestUpdate.IsUpdateAvailable) return;

        ApplyUpdateBtn.IsEnabled = false;
        CheckUpdateBtn.IsEnabled = false;
        UpdateProgressBar.Visibility = Visibility.Visible;
        UpdateProgressBar.IsIndeterminate = false;
        UpdateProgressBar.Value = 0;

        var progress = new Progress<(double Percent, string Detail)>(p =>
        {
            UpdateProgressBar.Value = p.Percent;
            UpdateStatusText.Text = $"Đang tải bản cập nhật: {p.Detail}";
            _shell.SetBusy($"Đang tải bản cập nhật v{_latestUpdate.LatestVersion}: {p.Detail}", indeterminate: false, progress: p.Percent);
        });

        try
        {
            await _shell.UpdateService.DownloadAndApplyUpdateAsync(_latestUpdate, progress);
        }
        catch (Exception ex)
        {
            _shell.ClearBusy("Lỗi cập nhật.");
            UpdateStatusText.Text = $"Lỗi khi tải cập nhật: {ex.Message}";
            ApplyUpdateBtn.IsEnabled = true;
            CheckUpdateBtn.IsEnabled = true;
        }
    }

    private void OnSqlAuthModeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        UpdateSqlAuthInputsState();
    }

    private void UpdateSqlAuthInputsState()
    {
        bool useWinAuth = SqlAuthModeCombo.SelectedIndex != 1;
        SqlUserBox.IsEnabled = !useWinAuth;
        SqlPasswordBox.IsEnabled = !useWinAuth;
    }

    private AppSettings BuildCandidateSqlSettingsFromInputs()
    {
        var current = _shell.SettingsService.Current;
        return new AppSettings
        {
            StorageMode = StorageModeCombo.SelectedIndex == 1 ? "SqlServer" : "LocalJson",
            SqlServerInstance = string.IsNullOrWhiteSpace(SqlServerBox.Text) ? @".\SQLEXPRESS" : SqlServerBox.Text.Trim(),
            SqlDatabaseName = string.IsNullOrWhiteSpace(SqlDatabaseBox.Text) ? "SCTCCD_DB" : SqlDatabaseBox.Text.Trim(),
            SqlUseWindowsAuth = SqlAuthModeCombo.SelectedIndex != 1,
            SqlUsername = SqlUserBox.Text.Trim(),
            SqlTrustServerCertificate = SqlTrustCertCheck.IsChecked == true,
            SqlConnectionTimeoutSeconds = current.SqlConnectionTimeoutSeconds
        };
    }

    private void CommitSqlInputsToSettings()
    {
        var cfg = _shell.SettingsService.Current;
        var candidate = BuildCandidateSqlSettingsFromInputs();
        cfg.StorageMode = candidate.StorageMode;
        cfg.SqlServerInstance = candidate.SqlServerInstance;
        cfg.SqlDatabaseName = candidate.SqlDatabaseName;
        cfg.SqlUseWindowsAuth = candidate.SqlUseWindowsAuth;
        cfg.SqlUsername = candidate.SqlUsername;
        cfg.SqlTrustServerCertificate = candidate.SqlTrustServerCertificate;

        if (cfg.SqlUseWindowsAuth)
        {
            _shell.SqlStorageService.RuntimeSqlPassword = null;
            cfg.SqlEncryptedPassword = string.Empty;
        }
        else
        {
            _shell.SqlStorageService.RuntimeSqlPassword = SqlPasswordBox.Password;
            cfg.SqlEncryptedPassword = SqlSecretProtector.Protect(SqlPasswordBox.Password);
        }
        _shell.SettingsService.Save();
        _shell.RefreshStorageModeSummary();
    }

    private void SetSqlButtonsEnabled(bool enabled)
    {
        bool edit = _shell.IsEditMode;
        TestSqlBtn.IsEnabled = enabled;
        SaveSqlBtn.IsEnabled = enabled && edit;
        PushSqlBtn.IsEnabled = enabled && edit;
        PullSqlBtn.IsEnabled = enabled;
        BackupSqlDbBtn.IsEnabled = enabled;
    }

    private async void OnTestSqlConnectionClick(object sender, RoutedEventArgs e)
    {
        SetSqlButtonsEnabled(false);
        try
        {
            var candidate = BuildCandidateSqlSettingsFromInputs();
            var pwd = candidate.SqlUseWindowsAuth ? null : SqlPasswordBox.Password;
            SqlStatusText.Text = $"Đang kiểm tra kết nối tới {candidate.SqlServerInstance} / {candidate.SqlDatabaseName}...";

            var check = await _shell.SqlStorageService.TestConnectionAsync(candidate, pwd);
            SqlStatusText.Text = check.Message;
            MessageBox.Show(
                check.Message,
                "Kiểm tra kết nối SQL Server",
                MessageBoxButton.OK,
                check.Success && check.SchemaReady ? MessageBoxImage.Information : MessageBoxImage.Warning);
        }
        finally
        {
            SetSqlButtonsEnabled(true);
        }
    }

    private async void OnSaveSqlSettingsClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("lưu cấu hình SQL Server")) return;
        CommitSqlInputsToSettings();
        var cfg = _shell.SettingsService.Current;
        var rtStatus = await _shell.StartOrRestartRealtimeSyncAsync();
        SqlStatusText.Text = _shell.IsSqlServerMode
            ? $"Đã lưu cấu hình SQL Server ({cfg.SqlServerInstance} / {cfg.SqlDatabaseName}). {rtStatus}"
            : "Đã chuyển sang chế độ lưu cục bộ (Local JSON).";
        _shell.StatusText = SqlStatusText.Text;
        MessageBox.Show(
            $"{SqlStatusText.Text}\n(Tài khoản và mật khẩu SQL Login đã được mã hóa AES-256 và lưu tự động cho các lần mở sau.)",
            "Lưu cấu hình SQL Server",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private async void OnPushToSqlClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("đẩy dữ liệu lên SQL Server")) return;
        CommitSqlInputsToSettings();
        SetSqlButtonsEnabled(false);
        try
        {
            var (ok, message) = await _shell.PushWorkspaceToSqlAsync();
            SqlStatusText.Text = message;
            MessageBox.Show(message, "Đẩy dữ liệu lên SQL Server", MessageBoxButton.OK, ok ? MessageBoxImage.Information : MessageBoxImage.Warning);
        }
        finally
        {
            SetSqlButtonsEnabled(true);
        }
    }

    private async void OnPullFromSqlClick(object sender, RoutedEventArgs e)
    {
        var confirm = MessageBox.Show(
            "Tải dữ liệu từ SQL Server sẽ thay thế danh sách lớp, học viên và bảng điểm đang hiển thị trên màn hình bằng dữ liệu trong CSDL.\nBạn có muốn tiếp tục không?",
            "Xác nhận tải từ SQL Server",
            MessageBoxButton.YesNo,
            MessageBoxImage.Question);
        if (confirm != MessageBoxResult.Yes) return;

        CommitSqlInputsToSettings();
        SetSqlButtonsEnabled(false);
        try
        {
            var (ok, message) = await _shell.PullWorkspaceFromSqlAsync();
            SqlStatusText.Text = message;
            MessageBox.Show(message, "Tải dữ liệu từ SQL Server", MessageBoxButton.OK, ok ? MessageBoxImage.Information : MessageBoxImage.Warning);
        }
        finally
        {
            SetSqlButtonsEnabled(true);
        }
    }

    private void OnExportSqlScriptClick(object sender, RoutedEventArgs e)
    {
        try
        {
            var script = SqlServerStorageService.GetInitScriptContent();
            var dlg = new SaveFileDialog
            {
                Title = "Lưu script khởi tạo Database cho SSMS 2022",
                Filter = "SQL Script (*.sql)|*.sql",
                FileName = "SCTCCD_Init_SSMS2022.sql"
            };
            if (dlg.ShowDialog() == true)
            {
                File.WriteAllText(dlg.FileName, script);
                SqlStatusText.Text = $"Đã xuất script SSMS 2022 ra tệp: {dlg.FileName}";
                MessageBox.Show(
                    $"Đã lưu tệp script thành công!\nHãy mở tệp này trong SSMS 2022 và nhấn F5 để khởi tạo CSDL SCTCCD_DB.",
                    "Xuất Script SSMS 2022",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Không thể xuất script SQL: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private async void OnBackupSqlDatabaseClick(object sender, RoutedEventArgs e)
    {
        var candidate = BuildCandidateSqlSettingsFromInputs();
        var pwd = candidate.SqlUseWindowsAuth ? null : (string.IsNullOrEmpty(SqlPasswordBox.Password) ? _shell.SqlStorageService.RuntimeSqlPassword : SqlPasswordBox.Password);
        var dbName = string.IsNullOrWhiteSpace(candidate.SqlDatabaseName) ? "SCTCCD_DB" : candidate.SqlDatabaseName.Trim();

        string? initialDir = await _shell.SqlStorageService.GetDefaultBackupDirectoryAsync(candidate, pwd);
        if (string.IsNullOrWhiteSpace(initialDir) || !Directory.Exists(initialDir))
            initialDir = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

        var dlg = new SaveFileDialog
        {
            Title = $"Sao lưu Database '{dbName}' ra tệp .bak",
            Filter = "SQL Server Backup (*.bak)|*.bak",
            DefaultExt = ".bak",
            InitialDirectory = initialDir,
            FileName = $"{dbName}_{DateTime.Now:yyyyMMdd_HHmmss}.bak"
        };
        if (dlg.ShowDialog() != true || string.IsNullOrWhiteSpace(dlg.FileName))
            return;

        SetSqlButtonsEnabled(false);
        _shell.SetBusy($"Đang sao lưu Database '{dbName}' ra tệp .bak...");
        SqlStatusText.Text = $"Đang sao lưu '{dbName}' tới {dlg.FileName}...";

        try
        {
            var res = await _shell.SqlStorageService.BackupDatabaseAsync(candidate, dlg.FileName, pwd);
            SqlStatusText.Text = res.Success
                ? $"✅ Backup thành công: {res.BackupFilePath}"
                : $"❌ Backup thất bại: {res.Message.Split('\n')[0]}";

            MessageBox.Show(
                res.Message,
                res.Success ? "Backup Database (.bak) thành công" : "Backup Database thất bại",
                MessageBoxButton.OK,
                res.Success ? MessageBoxImage.Information : MessageBoxImage.Warning);
        }
        finally
        {
            _shell.ClearBusy(SqlStatusText.Text);
            SetSqlButtonsEnabled(true);
        }
    }

    private void OnCopySqlScriptClick(object sender, RoutedEventArgs e)
    {
        try
        {
            var script = SqlServerStorageService.GetInitScriptContent();
            Clipboard.SetText(script);
            SqlStatusText.Text = "Đã sao chép toàn bộ script SCTCCD_Init_SSMS2022.sql vào Clipboard! Hãy dán vào SSMS 2022 và nhấn F5.";
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Không thể sao chép script SQL: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}
