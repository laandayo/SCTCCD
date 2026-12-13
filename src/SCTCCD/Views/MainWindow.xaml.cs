using System.Windows;
using System.Windows.Controls;
using SCTCCD.Models;
using SCTCCD.Themes;
using SCTCCD.ViewModels;
using SCTCCD.Views.Pages;

namespace SCTCCD.Views;

public partial class MainWindow : Window
{
    private readonly AppShellController _shell;
    private readonly OverviewImportPage _overviewPage;
    private readonly StudentsProfilePage _studentsPage;
    private readonly GradeEntryPage _gradesPage;
    private readonly BuiltInReportsPage _reportsPage;
    private readonly CustomTemplateStudioPage _templatesPage;
    private readonly SettingsPage _settingsPage;

    private bool _isCompact;
    private bool _suppressClassCombo;

    public MainWindow(AppShellController shell)
    {
        InitializeComponent();
        _shell = shell;
        DataContext = _shell;

        Title = AppMetadata.WindowTitle;
        FontSize = _shell.SettingsService.Current.BaseFontSize;
        SidebarAppCodeText.Text = AppMetadata.AppShortCode;
        SidebarVersionText.Text = AppMetadata.VersionTag;
        SidebarAuthorText.Text = AppMetadata.AuthorLabel;
        FooterRepoHintText.Text = $"{AppMetadata.GitHubOwner}/{AppMetadata.GitHubRepo} • {AppMetadata.VersionTag}";

        _overviewPage = new OverviewImportPage(_shell);
        _studentsPage = new StudentsProfilePage(_shell);
        _gradesPage = new GradeEntryPage(_shell);
        _reportsPage = new BuiltInReportsPage(_shell);
        _templatesPage = new CustomTemplateStudioPage(_shell);
        _settingsPage = new SettingsPage(_shell);

        PageHost.Content = _overviewPage;

        _shell.PropertyChanged += (_, args) =>
        {
            if (args.PropertyName == nameof(AppShellController.IsBusy))
            {
                GlobalProgressBar.Visibility = _shell.IsBusy ? Visibility.Visible : Visibility.Collapsed;
            }
        };

        _shell.WorkspaceChanged += (_, _) => RefreshGlobalClassCombo();
        _shell.NavigateRequested += NavigateByKey;

        ApplySidebarState(_shell.SettingsService.Current.SidebarCollapsed);
        UpdateThemeButtonLabel();
        RefreshGlobalClassCombo();
    }

    private void RefreshGlobalClassCombo()
    {
        _suppressClassCombo = true;
        GlobalClassCombo.ItemsSource = null;
        GlobalClassCombo.ItemsSource = _shell.Workspace.Classes;
        GlobalClassCombo.SelectedItem = _shell.SelectedClass;
        _suppressClassCombo = false;
    }

    private void OnGlobalClassSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressClassCombo) return;
        if (GlobalClassCombo.SelectedItem is SchoolClass sc)
        {
            _shell.SelectedClass = sc;
        }
    }

    private void OnNavChecked(object sender, RoutedEventArgs e)
    {
        if (PageHost is null || sender is not RadioButton rb) return;

        if (rb == NavOverview)
        {
            CurrentPageTitleText.Text = "Tổng Quan & Thu Thập Dữ Liệu (Danh Sách Học Viên & Điểm Môn)";
            PageHost.Content = _overviewPage;
        }
        else if (rb == NavStudents)
        {
            CurrentPageTitleText.Text = "Danh Sách Học Viên & Biên Chế Lớp";
            PageHost.Content = _studentsPage;
        }
        else if (rb == NavGrades)
        {
            CurrentPageTitleText.Text = "Danh Sách Điểm Môn Học — Nhập Điểm & Xuất Nhiều Môn Ra Từng Sheet";
            PageHost.Content = _gradesPage;
        }
        else if (rb == NavReports)
        {
            CurrentPageTitleText.Text = "Kho 12 Biểu Mẫu Đào Tạo Chuẩn — Xuất Excel & In A4";
            PageHost.Content = _reportsPage;
        }
        else if (rb == NavTemplates)
        {
            CurrentPageTitleText.Text = "Trình Thiết Kế & Lưu Mẫu Excel Tùy Biến";
            PageHost.Content = _templatesPage;
        }
        else if (rb == NavSettings)
        {
            CurrentPageTitleText.Text = "Cài Đặt Hệ Thống & Cập Nhật Từ GitHub";
            PageHost.Content = _settingsPage;
        }
    }

    private void NavigateByKey(string key)
    {
        switch (key)
        {
            case "Students": NavStudents.IsChecked = true; break;
            case "Grades": NavGrades.IsChecked = true; break;
            case "Reports": NavReports.IsChecked = true; break;
            case "Templates": NavTemplates.IsChecked = true; break;
            case "Settings": NavSettings.IsChecked = true; break;
            default: NavOverview.IsChecked = true; break;
        }
    }

    private void OnToggleSidebarClick(object sender, RoutedEventArgs e)
    {
        ApplySidebarState(!_isCompact);
        _shell.SettingsService.Current.SidebarCollapsed = _isCompact;
        _shell.SettingsService.Save();
    }

    private void ApplySidebarState(bool compact)
    {
        _isCompact = compact;
        SidebarColumn.Width = new GridLength(compact ? 68 : 248);
        BrandTextPanel.Visibility = compact ? Visibility.Collapsed : Visibility.Visible;
        SidebarAuthorText.Text = compact ? AppMetadata.VersionTag : AppMetadata.AuthorLabel;

        var styleKey = compact ? "NavRadioCompactStyle" : "NavRadioStyle";
        if (Application.Current.TryFindResource(styleKey) is Style navStyle)
        {
            NavOverview.Style = navStyle;
            NavStudents.Style = navStyle;
            NavGrades.Style = navStyle;
            NavReports.Style = navStyle;
            NavTemplates.Style = navStyle;
            NavSettings.Style = navStyle;
        }
    }

    private void OnQuickToggleThemeClick(object sender, RoutedEventArgs e)
    {
        var next = string.Equals(ThemeManager.CurrentTheme, "Dark", StringComparison.OrdinalIgnoreCase) ? "Light" : "Dark";
        ThemeManager.ApplyTheme(next);
        _shell.SettingsService.Current.Theme = next;
        _shell.SettingsService.Save();
        UpdateThemeButtonLabel();
    }

    private void UpdateThemeButtonLabel()
    {
        QuickThemeLabel.Text = string.Equals(ThemeManager.CurrentTheme, "Dark", StringComparison.OrdinalIgnoreCase)
            ? "Tông Sáng"
            : "Tông Tối";
    }
}
