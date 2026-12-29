using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public sealed class OverviewClassRow
{
    public SchoolClass SchoolClass { get; init; } = new();
    public string Name => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public string AcademicYears => SchoolClass.AcademicYears;
    public string HomeroomTeacher { get; init; } = "—";
    public string StudentDisplay { get; init; } = "0";
    public int SubjectCount { get; init; }
    public int ExamScheduleCount { get; init; }
}

public partial class OverviewImportPage : UserControl
{
    private readonly AppShellController _shell;
    private bool _suppressOverviewFilter = true;

    public OverviewImportPage(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();
        _shell.WorkspaceChanged += (_, _) => RefreshStats();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        _suppressOverviewFilter = false;
        RefreshStats();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        // Các thao tác tạo/nạp/xóa dữ liệu sẽ bị khóa bởi GuardEditMode trong từng hàm xử lý.
    }

    public void RefreshStats()
    {
        var ws = _shell.Workspace;
        int totalStudents = ws.Classes.Sum(c => c.Students.Count);
        int activeStudents = ws.Classes.Sum(c => c.Students.Count(s => !s.IsWithdrawnOrDropped));
        int droppedStudents = totalStudents - activeStudents;
        int totalSubjects = ws.Classes.Sum(c => c.Subjects.Count);
        int totalGrades = ws.Classes.Sum(c => c.Subjects.Sum(s => s.Grades.Count));
        int totalSchedules = ws.ExamPaperSchedules.Count;
        int cohortCount = CohortCatalogHelper.GetDistinctCohortLabels(ws.Classes).Count;
        int depCount = ws.Departments.Count;
        int totalTemplates = BuiltInReportEngine.Catalog.Count + ws.CustomTemplates.Count;

        StatClassesText.Text = ws.Classes.Count.ToString();
        StatClassesSubText.Text = $"{cohortCount} khóa • {depCount} ngành";
        StatStudentsText.Text = totalStudents.ToString();
        StatActiveStudentsSubText.Text = $"{activeStudents} đang học • {droppedStudents} nghỉ";
        StatSubjectsText.Text = totalSubjects.ToString();
        StatGradeRowsSubText.Text = $"{totalGrades:N0} điểm • {totalSchedules} lịch thi";
        StatConductText.Text = ws.ConductRecords.Count.ToString();
        StatTeachersSubText.Text = $"{ws.Teachers.Count} giáo viên • {totalTemplates} biểu mẫu";

        _suppressOverviewFilter = true;
        var prevCohort = (OverviewCohortFilterCombo.SelectedItem as ComboBoxItem)?.Tag as string ?? "ALL";
        OverviewCohortFilterCombo.Items.Clear();
        OverviewCohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "ALL" });
        int selectIdx = 0;
        foreach (var ch in CohortCatalogHelper.GetDistinctCohortLabels(ws.Classes))
        {
            OverviewCohortFilterCombo.Items.Add(new ComboBoxItem { Content = ch, Tag = ch });
            if (string.Equals(ch, prevCohort, StringComparison.OrdinalIgnoreCase))
                selectIdx = OverviewCohortFilterCombo.Items.Count - 1;
        }
        OverviewCohortFilterCombo.SelectedIndex = selectIdx;
        _suppressOverviewFilter = false;

        ApplyOverviewClassFilter();
    }

    private void OnOverviewFilterChanged(object sender, EventArgs e)
    {
        if (_suppressOverviewFilter) return;
        ApplyOverviewClassFilter();
    }

    private void ApplyOverviewClassFilter()
    {
        if (ClassesOverviewGrid is null) return;
        var ws = _shell.Workspace;
        var cohort = (OverviewCohortFilterCombo?.SelectedItem as ComboBoxItem)?.Tag as string ?? "ALL";
        var kw = OverviewSearchBox?.Text?.Trim() ?? string.Empty;

        var scheduleCounts = ws.ExamPaperSchedules
            .Where(s => !string.IsNullOrWhiteSpace(s.ClassId))
            .GroupBy(s => s.ClassId, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);

        var rows = CohortCatalogHelper.FilterClassesByCohort(ws.Classes, cohort)
            .Select(c =>
            {
                var teacher = ConductAndDepartmentService.FindHomeroomTeacherForClass(ws.Teachers, c);
                var gvcn = teacher?.FullName ?? c.HomeroomTeacher;
                int active = c.Students.Count(s => !s.IsWithdrawnOrDropped);
                int total = c.Students.Count;
                scheduleCounts.TryGetValue(c.Id, out var schCount);
                return new OverviewClassRow
                {
                    SchoolClass = c,
                    HomeroomTeacher = string.IsNullOrWhiteSpace(gvcn) ? "—" : gvcn,
                    StudentDisplay = total == active ? $"{total}" : $"{active}/{total}",
                    SubjectCount = c.Subjects.Count,
                    ExamScheduleCount = schCount
                };
            })
            .Where(r => string.IsNullOrWhiteSpace(kw) ||
                        r.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                        r.SchoolClass.ClassCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                        r.HomeroomTeacher.Contains(kw, StringComparison.OrdinalIgnoreCase))
            .OrderBy(r => r.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        ClassesOverviewGrid.ItemsSource = rows;
        if (OverviewCountText is not null)
            OverviewCountText.Text = $"Hiển thị {rows.Count}/{ws.Classes.Count} lớp";
    }

    private void OnOverviewClassDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
    {
        if (ClassesOverviewGrid.SelectedItem is not OverviewClassRow row) return;
        _shell.SelectedClass = row.SchoolClass;
        _shell.NavigateTo("Students");
    }

    private void OnImportCohortComboChanged(object sender, SelectionChangedEventArgs e)
    {
        if (ImportAcademicYearsBox is null) return;
        if (ImportCohortCombo.SelectedItem is ComboBoxItem item)
        {
            var tag = item.Tag?.ToString();
            if (string.IsNullOrWhiteSpace(tag) || tag == "AUTO")
            {
                ImportAcademicYearsBox.Text = string.Empty;
            }
            else
            {
                ImportAcademicYearsBox.Text = CohortCatalogHelper.ResolveAcademicYearsForCohort(
                    tag,
                    _shell.SettingsService.Current.CohortAcademicYearMap);
            }
        }
    }

    private async void OnAutoFixCohortsBulkClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("cập nhật hàng loạt khóa & niên khóa")) return;
        var map = _shell.SettingsService.Current.CohortAcademicYearMap;
        var (_, _, msg) = await _shell.BulkUpdateCohortYearsAsync(map, detectFromNameFirst: true);
        RefreshStats();
        MessageBox.Show(msg, "Nhận diện Khóa & Niên khóa", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnOpenBulkCohortDialogClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("sửa niên khóa hàng loạt")) return;
        var dlg = new BulkCohortYearsDialog(_shell)
        {
            Owner = Window.GetWindow(this)
        };
        if (dlg.ShowDialog() == true)
        {
            RefreshStats();
        }
    }

    private void OnImportFile3Click(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nhập danh sách học viên")) return;
        RunExcelImport("Chọn Mẫu 1 - Danh sách học viên (.xlsx; .xls; .csv)");
    }

    private void OnOpenBulkImportManagerClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nạp điểm hàng loạt")) return;
        ShowBulkImportDialog();
    }

    private void OnQuickImportFolderClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nạp thư mục điểm")) return;
        var folderDlg = new OpenFolderDialog
        {
            Title = "Chọn thư mục chứa các file Excel danh sách điểm của nhiều môn",
            Multiselect = true
        };
        if (folderDlg.ShowDialog() == true && folderDlg.FolderNames.Length > 0)
        {
            ShowBulkImportDialog(folderDlg.FolderNames);
        }
    }

    private void ShowBulkImportDialog(IEnumerable<string>? initialPaths = null)
    {
        var dlg = new BulkImportGradesDialog(_shell, initialPaths)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
        if (dlg.LatestSummary is { } res)
        {
            var lines = new List<string>
            {
                $"[{DateTime.Now:HH:mm:ss}] Bulk Import hoàn tất:",
                $"  • Môn học mới: +{res.ImportedSubjects} | Học viên mới: +{res.ImportedStudents} | Cập nhật: {res.UpdatedStudents} | Bản ghi điểm: {res.ImportedGradeRecords}"
            };
            lines.AddRange(res.Messages.Select(m => "  • " + m));
            ImportLogBox.Text = string.Join(Environment.NewLine, lines) + Environment.NewLine + Environment.NewLine + ImportLogBox.Text;
            RefreshStats();
        }
    }

    private void OnDropZoneDragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
    }

    private void OnDropZoneDrop(object sender, DragEventArgs e)
    {
        if (!_shell.GuardEditMode("kéo thả nạp file")) return;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] paths && paths.Length > 0)
        {
            e.Handled = true;
            ShowBulkImportDialog(paths);
        }
    }

    private void RunExcelImport(string dialogTitle)
    {
        var dlg = new OpenFileDialog
        {
            Title = dialogTitle,
            Filter = "Tệp bảng tính Excel & CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả tệp (*.*)|*.*",
            Multiselect = true
        };

        if (dlg.ShowDialog() != true || dlg.FileNames.Length == 0)
            return;

        try
        {
            _shell.SetBusy("Đang đọc và hợp nhất dữ liệu từ tệp Excel...");
            var targetSem = (ImportSemesterCombo.SelectedItem as ComboBoxItem)?.Content?.ToString();
            var cohortTag = (ImportCohortCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
            var overrideCohort = string.IsNullOrWhiteSpace(cohortTag) || cohortTag == "AUTO" ? null : cohortTag;
            var overrideYears = string.IsNullOrWhiteSpace(ImportAcademicYearsBox.Text) ? null : ImportAcademicYearsBox.Text.Trim();

            var res = _shell.ImportService.ImportFiles(
                _shell.Workspace,
                dlg.FileNames,
                targetSem,
                overrideCohortLabel: overrideCohort,
                overrideAcademicYears: overrideYears,
                cohortYearMap: _shell.SettingsService.Current.CohortAcademicYearMap);
            _shell.SaveWorkspace(allClassesDirty: true);

            var lines = new List<string>
            {
                $"[{DateTime.Now:HH:mm:ss}] Thu thập thành công {dlg.FileNames.Length} tệp:",
                $"  • Hồ sơ mới: +{res.ImportedStudents} | Hồ sơ cập nhật: {res.UpdatedStudents} | Môn học mới: +{res.ImportedSubjects} | Bản ghi điểm: {res.ImportedGradeRecords}"
            };
            lines.AddRange(res.Messages.Select(m => "  • " + m));
            ImportLogBox.Text = string.Join(Environment.NewLine, lines) + Environment.NewLine + Environment.NewLine + ImportLogBox.Text;
            _shell.ClearBusy($"Đã nạp thành công {dlg.FileNames.Length} tệp Excel.");
        }
        catch (Exception ex)
        {
            _shell.ClearBusy("Lỗi khi nạp tệp Excel.");
            MessageBox.Show($"Không thể đọc tệp: {ex.Message}", "Lỗi nạp dữ liệu", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnLoadSampleDataClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("nạp dữ liệu mẫu")) return;
        SampleDataSeeder.SeedRealisticCohortData(_shell.Workspace);
        _shell.SaveWorkspace(allClassesDirty: true);
        ImportLogBox.Text = $"[{DateTime.Now:HH:mm:ss}] Đã nạp bộ dữ liệu mẫu Khóa 28A (File 1 + File 3) và Khóa 29B (Tổng hợp học kỳ File 2).\n" + ImportLogBox.Text;
    }

    private void OnCreateNewClassClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("tạo lớp mới")) return;
        var newClass = new SchoolClass
        {
            Name = $"Lớp Trung cấp mới ({_shell.Workspace.Classes.Count + 1})",
            ClassCode = $"TCK29_{_shell.Workspace.Classes.Count + 1}",
            CohortLabel = "Khóa 29",
            AcademicYears = "2025 - 2027",
            MajorName = "Kỹ thuật chế biến món ăn"
        };
        _shell.Workspace.Classes.Add(newClass);
        _shell.SelectedClass = newClass;
        _shell.SaveWorkspace();
        _shell.NavigateTo("Students");
    }

    private void OnExportProjectClick(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog
        {
            Title = "Sao lưu toàn bộ dữ liệu khóa học & mẫu biểu (.sctccd)",
            Filter = "Tệp dự án SCTCCD (*.sctccd)|*.sctccd|JSON (*.json)|*.json",
            FileName = $"DuLieuKhoaHoc_{DateTime.Now:yyyyMMdd}.sctccd"
        };
        if (dlg.ShowDialog() == true)
        {
            _shell.StorageService.Save(_shell.Workspace, dlg.FileName);
            _shell.StatusText = $"Đã sao lưu dự án ra: {dlg.FileName}";
        }
    }

    private void OnOpenProjectClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("mở tệp dự án")) return;
        var dlg = new OpenFileDialog
        {
            Title = "Mở tệp dự án khóa học (.sctccd)",
            Filter = "Tệp dự án SCTCCD (*.sctccd;*.json)|*.sctccd;*.json|Tất cả tệp (*.*)|*.*"
        };
        if (dlg.ShowDialog() == true)
        {
            var loaded = _shell.StorageService.Load(dlg.FileName);
            _shell.ReplaceWorkspace(loaded, dlg.FileName);
            _shell.StatusText = $"Đã mở dự án: {dlg.FileName}";
        }
    }

    private void OnClearWorkspaceClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa trắng dữ liệu")) return;
        if (MessageBox.Show("Bạn có chắc muốn xóa danh sách lớp và điểm hiện tại để bắt đầu khóa mới? (Các mẫu Excel tùy biến đã lưu vẫn được giữ nguyên)",
                "Xác nhận làm mới dữ liệu", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        _shell.Workspace.Classes.Clear();
        _shell.SaveWorkspace();
    }

    private void OnGoGradesClick(object sender, RoutedEventArgs e) => _shell.NavigateTo("Grades");
    private void OnGoReportsClick(object sender, RoutedEventArgs e) => _shell.NavigateTo("Reports");
    private void OnGoCustomTemplatesClick(object sender, RoutedEventArgs e) => _shell.NavigateTo("Templates");
    private void OnGoStudentsClick(object sender, RoutedEventArgs e) => _shell.NavigateTo("Students");
}
