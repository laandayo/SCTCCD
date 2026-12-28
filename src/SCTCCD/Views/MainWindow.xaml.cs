using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using SCTCCD.Models;
using SCTCCD.Themes;
using SCTCCD.ViewModels;
using SCTCCD.Views.Pages;

namespace SCTCCD.Views;

public partial class MainWindow : Window
{
    private const double HoldDurationSeconds = 2.0;
    private const string LockIconPathData = "M 7,11 L 7,7 A 5,5 0 0 1 17,7 L 17,11 M 5,11 L 19,11 A 2,2 0 0 1 21,13 L 21,20 A 2,2 0 0 1 19,22 L 5,22 A 2,2 0 0 1 3,20 L 3,13 A 2,2 0 0 1 5,11 Z";
    private const string EditIconPathData = "M 12,20 L 21,20 M 16.5,3.5 A 2.12,2.12 0 0 1 19.5,6.5 L 7,19 L 3,20 L 4,16 Z";

    private readonly AppShellController _shell;
    private readonly OverviewImportPage _overviewPage;
    private readonly StudentsProfilePage _studentsPage;
    private readonly StudentDetailPage _studentDetailPage;
    private readonly GradeEntryPage _gradesPage;
    private readonly SubjectCatalogPage _catalogPage;
    private readonly ConductListPage _conductPage;
    private readonly DepartmentsPage _departmentsPage;
    private readonly TeachersPage _teachersPage;
    private readonly BuiltInReportsPage _reportsPage;
    private readonly CustomTemplateStudioPage _templatesPage;
    private readonly SqlQueryAuditPage _sqlQueryPage;
    private readonly SettingsPage _settingsPage;

    private readonly DispatcherTimer _holdTimer;
    private readonly Stopwatch _holdStopwatch = new();
    private bool _isHoldingInspectBtn;
    private bool _isCompact;
    private bool _suppressClassCombo;
    private string _selectedCohortFilter = "ALL";

    public MainWindow(AppShellController shell)
    {
        InitializeComponent();
        _shell = shell;
        _shell.UiDispatcher = action => Dispatcher.InvokeAsync(action);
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
        _studentDetailPage = new StudentDetailPage(_shell);
        _gradesPage = new GradeEntryPage(_shell);
        _catalogPage = new SubjectCatalogPage(_shell);
        _conductPage = new ConductListPage(_shell);
        _departmentsPage = new DepartmentsPage(_shell);
        _teachersPage = new TeachersPage(_shell);
        _reportsPage = new BuiltInReportsPage(_shell);
        _templatesPage = new CustomTemplateStudioPage(_shell);
        _sqlQueryPage = new SqlQueryAuditPage(_shell);
        _settingsPage = new SettingsPage(_shell);

        PageHost.Content = _overviewPage;

        _holdTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(16) };
        _holdTimer.Tick += OnInspectHoldTimerTick;

        _shell.PropertyChanged += (_, args) =>
        {
            if (args.PropertyName == nameof(AppShellController.IsBusy))
            {
                GlobalProgressBar.Visibility = _shell.IsBusy ? Visibility.Visible : Visibility.Collapsed;
            }
        };

        _shell.WorkspaceChanged += (_, _) => RefreshGlobalClassCombo();
        _shell.NavigateRequested += NavigateByKey;
        _shell.StudentDetailRequested += OnStudentDetailRequested;
        _shell.InspectModeChanged += (_, _) => UpdateInspectModeVisuals();
        _shell.SqlSyncConflictDetected += OnSqlSyncConflictDetected;

        ApplySidebarState(_shell.SettingsService.Current.SidebarCollapsed);
        UpdateThemeButtonLabel();
        UpdateInspectModeVisuals();
        RefreshGlobalClassCombo();
        Loaded += OnMainWindowLoaded;
        Closed += (_, _) => _shell.ShutdownRealtimeSync();
    }

    private async void OnMainWindowLoaded(object sender, RoutedEventArgs e)
    {
        await _shell.TryLoadFromSqlOnStartupAsync();
    }

    private void OnStudentDetailRequested(SchoolClass sc, StudentProfile st)
    {
        _studentDetailPage.LoadStudent(sc, st);
        PageHost.Content = _studentDetailPage;
        SetPageTitle($"Tổng Hợp Điểm & Hồ Sơ — {st.FullName} ({st.StudentCode})");
    }

    private void OnSqlSyncConflictDetected(SchoolClass sc, string conflictMessage)
    {
        if (_shell.IsInspectMode)
        {
            _shell.StatusText = "🔒 Phát hiện xung đột SQL nhưng đang ở Chế độ Dò (Chỉ xem). Hãy giữ nút tròn 3s để mở khóa nếu muốn đồng bộ.";
            return;
        }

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

    private void OnCohortFilterBtnClick(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu();
        int totalCount = _shell.Workspace.Classes.Count;

        var allItem = new MenuItem
        {
            Header = $"Tất cả khóa ({totalCount} lớp)",
            IsCheckable = true,
            IsChecked = string.Equals(_selectedCohortFilter, "ALL", StringComparison.OrdinalIgnoreCase)
        };
        allItem.Click += (_, _) => ApplyCohortFilter("ALL");
        menu.Items.Add(allItem);

        var cohorts = CohortCatalogHelper.GetDistinctCohortLabels(_shell.Workspace.Classes);
        if (cohorts.Count > 0)
            menu.Items.Add(new Separator());

        foreach (var cohort in cohorts)
        {
            int count = CohortCatalogHelper.FilterClassesByCohort(_shell.Workspace.Classes, cohort).Count;
            var item = new MenuItem
            {
                Header = $"{cohort} ({count} lớp)",
                IsCheckable = true,
                IsChecked = string.Equals(_selectedCohortFilter, cohort, StringComparison.OrdinalIgnoreCase)
            };
            var captured = cohort;
            item.Click += (_, _) => ApplyCohortFilter(captured);
            menu.Items.Add(item);
        }

        menu.PlacementTarget = CohortFilterBtn;
        menu.IsOpen = true;
    }

    private void ApplyCohortFilter(string cohortFilter)
    {
        _selectedCohortFilter = cohortFilter;
        CohortFilterLabel.Text = string.Equals(cohortFilter, "ALL", StringComparison.OrdinalIgnoreCase)
            ? "Khóa: Tất cả ▾"
            : $"{cohortFilter} ▾";
        RefreshGlobalClassCombo();
    }

    private void RefreshGlobalClassCombo()
    {
        _suppressClassCombo = true;

        if (!string.Equals(_selectedCohortFilter, "ALL", StringComparison.OrdinalIgnoreCase))
        {
            var available = CohortCatalogHelper.GetDistinctCohortLabels(_shell.Workspace.Classes);
            if (!available.Any(c => string.Equals(c, _selectedCohortFilter, StringComparison.OrdinalIgnoreCase)))
            {
                _selectedCohortFilter = "ALL";
                CohortFilterLabel.Text = "Khóa: Tất cả ▾";
            }
        }

        var filtered = CohortCatalogHelper.FilterClassesByCohort(_shell.Workspace.Classes, _selectedCohortFilter);
        var searchRaw = GlobalClassSearchBox?.Text?.Trim();
        if (!string.IsNullOrWhiteSpace(searchRaw))
        {
            var kw = NormalizeSearchText(searchRaw);
            filtered = filtered
                .Where(c =>
                    NormalizeSearchText(c.Name).Contains(kw) ||
                    NormalizeSearchText(c.ClassCode).Contains(kw) ||
                    NormalizeSearchText(c.CohortLabel).Contains(kw))
                .ToList();
        }
        GlobalClassCombo.ItemsSource = null;
        GlobalClassCombo.ItemsSource = filtered;

        var currentSelected = _shell.SelectedClass;
        if (currentSelected is not null && filtered.Contains(currentSelected))
        {
            GlobalClassCombo.SelectedItem = currentSelected;
        }
        else if (filtered.Count > 0)
        {
            GlobalClassCombo.SelectedItem = filtered[0];
            _suppressClassCombo = false;
            _shell.SelectedClass = filtered[0];
            return;
        }
        else
        {
            GlobalClassCombo.SelectedItem = null;
        }

        _suppressClassCombo = false;
    }

    private static string NormalizeSearchText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var formD = raw.Trim().ToLowerInvariant().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (var ch in formD)
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(ch == 'đ' ? 'd' : ch);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    private void OnGlobalClassSearchChanged(object sender, TextChangedEventArgs e)
    {
        if (GlobalClassCombo is null) return;
        RefreshGlobalClassCombo();
    }

    private void OnGlobalClassSearchKeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            GlobalClassSearchBox.Clear();
            e.Handled = true;
        }
        else if (e.Key is Key.Down or Key.Enter)
        {
            GlobalClassCombo.Focus();
            GlobalClassCombo.IsDropDownOpen = true;
            e.Handled = true;
        }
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
        else if (rb == NavConduct)
        {
            SetPageTitle("Danh Sách Kết Quả Rèn Luyện Theo Năm Học");
            PageHost.Content = _conductPage;
        }
        else if (rb == NavDepartments)
        {
            SetPageTitle("Danh Sách Ngành / Khoa — Phân Chia Lớp Học");
            PageHost.Content = _departmentsPage;
        }
        else if (rb == NavTeachers)
        {
            SetPageTitle("Danh Sách Giáo Viên & Phân Công Chủ Nhiệm Lớp");
            PageHost.Content = _teachersPage;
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
            case "Students":
                if (NavStudents.IsChecked == true)
                {
                    SetPageTitle("Danh Sách Học Viên & Biên Chế Lớp");
                    PageHost.Content = _studentsPage;
                }
                else
                {
                    NavStudents.IsChecked = true;
                }
                break;
            case "Grades": NavGrades.IsChecked = true; break;
            case "Catalog": NavCatalog.IsChecked = true; break;
            case "Conduct": NavConduct.IsChecked = true; break;
            case "Departments": NavDepartments.IsChecked = true; break;
            case "Teachers": NavTeachers.IsChecked = true; break;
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
        InspectModeLabel.Visibility = compact ? Visibility.Collapsed : Visibility.Visible;
        SidebarAuthorText.Text = compact ? AppMetadata.VersionTag : AppMetadata.AuthorLabel;

        var styleKey = compact ? "NavRadioCompactStyle" : "NavRadioStyle";
        if (Application.Current.TryFindResource(styleKey) is Style navStyle)
        {
            NavOverview.Style = navStyle;
            NavStudents.Style = navStyle;
            NavGrades.Style = navStyle;
            NavCatalog.Style = navStyle;
            NavConduct.Style = navStyle;
            NavDepartments.Style = navStyle;
            NavTeachers.Style = navStyle;
            NavReports.Style = navStyle;
            NavTemplates.Style = navStyle;
            NavSqlQuery.Style = navStyle;
            NavSettings.Style = navStyle;
        }
    }

    private void OnQuickToggleThemeClick(object sender, RoutedEventArgs e)
    {
        var next = string.Equals(ThemeManager.CurrentTheme, "Dark", StringComparison.OrdinalIgnoreCase) ? "Light" : "Dark";
        AnimateThemeChange(() =>
        {
            ThemeManager.ApplyTheme(next, _shell.IsInspectMode);
            _shell.SettingsService.Current.Theme = next;
            _shell.SettingsService.Save();
            UpdateThemeButtonLabel();
        });
    }

    private void UpdateThemeButtonLabel()
    {
        QuickThemeLabel.Text = string.Equals(ThemeManager.CurrentTheme, "Dark", StringComparison.OrdinalIgnoreCase)
            ? "Tông Sáng"
            : "Tông Tối";
    }

    private void UpdateInspectModeVisuals()
    {
        bool inspect = _shell.IsInspectMode;
        InspectHoldIcon.Data = Geometry.Parse(inspect ? LockIconPathData : EditIconPathData);
        InspectModeLabel.Text = inspect ? "Chế độ Dò (Giữ 2s)" : "Chế độ Sửa (Giữ 2s)";
        InspectModeBanner.Visibility = inspect ? Visibility.Visible : Visibility.Collapsed;
    }

    // === Hold 2 giây để bật / tắt Chế độ Dò ===
    private void OnInspectHoldMouseDown(object sender, MouseButtonEventArgs e)
    {
        _isHoldingInspectBtn = true;
        _holdStopwatch.Restart();
        InspectHoldButton.CaptureMouse();
        InspectHoldProgressRing.Data = null;
        _holdTimer.Start();
        e.Handled = true;
    }

    private void OnInspectHoldMouseUp(object sender, MouseButtonEventArgs e)
        => CancelInspectHold();

    private void OnInspectHoldMouseLeave(object sender, MouseEventArgs e)
    {
        if (_isHoldingInspectBtn && e.LeftButton != MouseButtonState.Pressed)
            CancelInspectHold();
    }

    private void OnInspectHoldLostCapture(object sender, MouseEventArgs e)
        => CancelInspectHold();

    private void CancelInspectHold()
    {
        if (!_isHoldingInspectBtn) return;
        _isHoldingInspectBtn = false;
        _holdTimer.Stop();
        _holdStopwatch.Reset();
        InspectHoldProgressRing.Data = null;
        if (InspectHoldButton.IsMouseCaptured)
            InspectHoldButton.ReleaseMouseCapture();
        UpdateInspectModeVisuals();
    }

    private void OnInspectHoldTimerTick(object? sender, EventArgs e)
    {
        if (!_isHoldingInspectBtn) return;

        double elapsed = _holdStopwatch.Elapsed.TotalSeconds;
        double progress = Math.Clamp(elapsed / HoldDurationSeconds, 0.0, 1.0);
        InspectHoldProgressRing.Data = BuildCircularArcGeometry(25, 25, 22, progress);
        InspectModeLabel.Text = $"Đang giữ... {Math.Min(elapsed, HoldDurationSeconds):0.0}s";

        if (elapsed >= HoldDurationSeconds)
        {
            _isHoldingInspectBtn = false;
            _holdTimer.Stop();
            _holdStopwatch.Reset();
            InspectHoldProgressRing.Data = null;
            if (InspectHoldButton.IsMouseCaptured)
                InspectHoldButton.ReleaseMouseCapture();

            bool nextInspect = !_shell.IsInspectMode;
            AnimateThemeChange(() =>
            {
                _shell.IsInspectMode = nextInspect;
                ThemeManager.ApplyTheme(ThemeManager.CurrentTheme, nextInspect);
                UpdateInspectModeVisuals();
            });
        }
    }

    private static Geometry? BuildCircularArcGeometry(double cx, double cy, double radius, double progress)
    {
        if (progress <= 0.005) return null;
        double angle = Math.Min(progress, 0.9999) * 360.0;
        double startRad = -Math.PI / 2.0;
        double endRad = startRad + angle * Math.PI / 180.0;

        var startPt = new Point(cx + radius * Math.Cos(startRad), cy + radius * Math.Sin(startRad));
        var endPt = new Point(cx + radius * Math.Cos(endRad), cy + radius * Math.Sin(endRad));
        bool isLargeArc = angle > 180.0;

        var fig = new PathFigure { StartPoint = startPt, IsClosed = false, IsFilled = false };
        fig.Segments.Add(new ArcSegment(endPt, new Size(radius, radius), 0, isLargeArc, SweepDirection.Clockwise, true));
        return new PathGeometry([fig]);
    }

    private void AnimateThemeChange(Action applyTheme)
    {
        try
        {
            double w = RootLayoutGrid.ActualWidth;
            double h = RootLayoutGrid.ActualHeight;
            if (w <= 0 || h <= 0)
            {
                applyTheme();
                return;
            }

            var dpi = VisualTreeHelper.GetDpi(this);
            int pxW = Math.Max(1, (int)Math.Ceiling(w * dpi.DpiScaleX));
            int pxH = Math.Max(1, (int)Math.Ceiling(h * dpi.DpiScaleY));

            var rtb = new RenderTargetBitmap(pxW, pxH, dpi.PixelsPerInchX, dpi.PixelsPerInchY, PixelFormats.Pbgra32);
            rtb.Render(RootLayoutGrid);

            ThemeTransitionOverlay.Source = rtb;
            ThemeTransitionOverlay.Opacity = 1.0;
            ThemeTransitionOverlay.Visibility = Visibility.Visible;

            applyTheme();

            var anim = new DoubleAnimation(1.0, 0.0, TimeSpan.FromMilliseconds(480))
            {
                EasingFunction = new CubicEase { EasingMode = EasingMode.EaseOut }
            };
            anim.Completed += (_, _) =>
            {
                ThemeTransitionOverlay.Visibility = Visibility.Collapsed;
                ThemeTransitionOverlay.Source = null;
            };
            ThemeTransitionOverlay.BeginAnimation(OpacityProperty, anim);
        }
        catch
        {
            ThemeTransitionOverlay.Visibility = Visibility.Collapsed;
            ThemeTransitionOverlay.Source = null;
            applyTheme();
        }
    }
}
