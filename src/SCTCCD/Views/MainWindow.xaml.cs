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
    private readonly SubjectCatalogPage _catalogPage;
    private readonly BuiltInReportsPage _reportsPage;
    private readonly CustomTemplateStudioPage _templatesPage;
    private readonly SqlQueryAuditPage _sqlQueryPage;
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
        CurrentPageTitleText.ToolTip = CurrentPageTitleText.Text;

        _overviewPage = new OverviewImportPage(_shell);
        _studentsPage = new StudentsProfilePage(_shell);
        _gradesPage = new GradeEntryPage(_shell);
        _catalogPage = new SubjectCatalogPage(_shell);
        _reportsPage = new BuiltInReportsPage(_shell);
        _templatesPage = new CustomTemplateStudioPage(_shell);
        _sqlQueryPage = new SqlQueryAuditPage(_shell);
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
        _shell.SqlSyncConflictDetected += OnSqlSyncConflictDetected;

        ApplySidebarState(_shell.SettingsService.Current.SidebarCollapsed);
        UpdateThemeButtonLabel();
        RefreshGlobalClassCombo();
        Loaded += OnMainWindowLoaded;
    }

    private async void OnMainWindowLoaded(object sender, RoutedEventArgs e)
    {
        await _shell.TryLoadFromSqlOnStartupAsync();
    }

    private void OnSqlSyncConflictDetected(SchoolClass sc, string conflictMessage)
    {
        Dispatcher.InvokeAsync(async () =>
        {
            var choice = MessageBox.Show(
                $"{conflictMessage}\n\n" +
                "• Nhấn [YES] để Tải dữ liệu mới nhất từ SQL Server về máy (khuyên dùng nếu máy khác vừa nhập điểm).\n" +
                "• Nhấn [NO] để Ghi đè dữ liệu của lớp này lên SQL Server bằng bản trên máy bạn.\n" +
                "• Nhấn [CANCEL] để tạm giữ bản Local JSON và tự xử lý sau.",
                "Phát hiện xung đột đồng bộ SQL Server (RowVersion)",
                MessageBoxButton.YesNoCancel,
                MessageBoxImage.Warning);

            if (choice == MessageBoxResult.Yes)
            {
                await _shell.PullWorkspaceFromSqlAsync();
            }
            else if (choice == MessageBoxResult.No)
            {
                await _shell.ForceSyncSelectedClassToSqlAsync(sc);
            }
        });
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
            SetPageTitle("Tổng Quan & Thu Thập Dữ Liệu (Danh Sách Học Viên & Điểm Môn)");
            PageHost.Content = _overviewPage;
        }
        else if (rb == NavStudents)
        {
            SetPageTitle("Danh Sách Học Viên & Biên Chế Lớp");
            PageHost.Content = _studentsPage;
        }
        else if (rb == NavGrades)
        {
            SetPageTitle("Danh Sách Điểm Môn Học — Nhập Điểm & Xuất Nhiều Môn Ra Từng Sheet");
            PageHost.Content = _gradesPage;
        }
        else if (rb == NavCatalog)
        {
            SetPageTitle("Danh Mục Môn Học Chuẩn — Mã Môn, Tên Môn & ĐVHT / Tín Chỉ");
            PageHost.Content = _catalogPage;
        }
        else if (rb == NavReports)
        {
            SetPageTitle("Kho 12 Biểu Mẫu Đào Tạo Chuẩn — Xuất Excel & In A4");
            PageHost.Content = _reportsPage;
        }
        else if (rb == NavTemplates)
        {
            SetPageTitle("Trình Thiết Kế & Lưu Mẫu Excel Tùy Biến");
            PageHost.Content = _templatesPage;
        }
        else if (rb == NavSqlQuery)
        {
            SetPageTitle("Tra Cứu Chéo Toàn Trường & Nhật Ký Đồng Bộ SQL Server");
            PageHost.Content = _sqlQueryPage;
        }
        else if (rb == NavSettings)
        {
            SetPageTitle("Cài Đặt Hệ Thống, SQL Server & Cập Nhật");
            PageHost.Content = _settingsPage;
        }
    }

    private void SetPageTitle(string fullTitle)
    {
        CurrentPageTitleText.Text = fullTitle;
        CurrentPageTitleText.ToolTip = fullTitle;
    }

    private void NavigateByKey(string key)
    {
        switch (key)
        {
            case "Students": NavStudents.IsChecked = true; break;
            case "Grades": NavGrades.IsChecked = true; break;
            case "Catalog": NavCatalog.IsChecked = true; break;
            case "Reports": NavReports.IsChecked = true; break;
            case "Templates": NavTemplates.IsChecked = true; break;
            case "SqlQuery": NavSqlQuery.IsChecked = true; break;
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
            NavCatalog.Style = navStyle;
            NavReports.Style = navStyle;
            NavTemplates.Style = navStyle;
            NavSqlQuery.Style = navStyle;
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
