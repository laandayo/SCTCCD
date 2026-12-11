using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using SCTCCD.Services;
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
            ThemeManager.ApplyTheme(theme);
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
}
