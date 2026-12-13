using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public partial class StudentsProfilePage : UserControl
{
    private readonly AppShellController _shell;
    private bool _suppressMetaEvents;

    public StudentsProfilePage(AppShellController shell)
    {
        _shell = shell;
        _suppressMetaEvents = true;
        InitializeComponent();
        _suppressMetaEvents = false;
        _shell.WorkspaceChanged += (_, _) => LoadClassData();
        LoadClassData();
    }

    private void LoadClassData()
    {
        var sc = _shell.SelectedClass;
        _suppressMetaEvents = true;
        if (sc is null)
        {
            ClassQuickBadge.Text = "(Chưa chọn lớp)";
            StudentsGrid.ItemsSource = null;
            _suppressMetaEvents = false;
            return;
        }

        ClassNameBox.Text = sc.Name;
        ClassCodeBox.Text = sc.ClassCode;
        AcademicYearsBox.Text = sc.AcademicYears;
        MajorNameBox.Text = sc.MajorName;
        DecisionNoBox.Text = sc.DecisionNumber;
        DecisionDateBox.Text = sc.DecisionDate;
        HomeroomBox.Text = sc.HomeroomTeacher;
        ClassQuickBadge.Text = $"— {sc.Name} ({sc.Students.Count} HS)";
        _suppressMetaEvents = false;

        ApplyFilter();
    }

    private void ApplyFilter()
    {
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        IEnumerable<StudentProfile> query = sc.Students;
        var kw = SearchBox?.Text?.Trim();
        if (!string.IsNullOrWhiteSpace(kw))
        {
            query = query.Where(s =>
                s.StudentCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                s.FullName.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                s.PermanentAddress.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                s.Phone.Contains(kw, StringComparison.OrdinalIgnoreCase));
        }

        int filterIdx = StatusFilterCombo?.SelectedIndex ?? 0;
        if (filterIdx == 1)
            query = query.Where(s => !s.IsWithdrawnOrDropped);
        else if (filterIdx == 2)
            query = query.Where(s => s.IsWithdrawnOrDropped);

        if (StudentsGrid is not null)
            StudentsGrid.ItemsSource = query.ToList();
    }

    private void OnFilterChanged(object sender, EventArgs e) => ApplyFilter();

    private void OnClassMetaChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressMetaEvents || _shell.SelectedClass is null) return;
        var sc = _shell.SelectedClass;
        sc.Name = ClassNameBox.Text.Trim();
        sc.ClassCode = ClassCodeBox.Text.Trim();
        sc.AcademicYears = AcademicYearsBox.Text.Trim();
        sc.MajorName = MajorNameBox.Text.Trim();
        sc.DecisionNumber = DecisionNoBox.Text.Trim();
        sc.DecisionDate = DecisionDateBox.Text.Trim();
        sc.HomeroomTeacher = HomeroomBox.Text.Trim();
        _shell.SaveWorkspace();
    }

    private void OnAddStudentClick(object sender, RoutedEventArgs e)
    {
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        int nextNo = sc.Students.Count + 1;
        var prefix = string.IsNullOrWhiteSpace(sc.ClassCode) ? "SV" : sc.ClassCode;
        var st = new StudentProfile
        {
            StudentCode = $"{prefix}{nextNo:D2}",
            FirstName = "Nguyễn Văn",
            LastName = "Mới",
            Gender = "Nam",
            BirthDate = "01/01/2010",
            Ethnicity = "Kinh",
            GraduationSystem = "THCS",
            ClassName = sc.Name,
            Status = "Đang học"
        };
        sc.Students.Add(st);
        _shell.SaveWorkspace();
        ApplyFilter();
        StudentsGrid.SelectedItem = st;
        StudentsGrid.ScrollIntoView(st);
    }

    private void OnSaveClick(object sender, RoutedEventArgs e) => _shell.SaveWorkspace();

    private void OnCellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
    {
        Dispatcher.BeginInvoke(() => _shell.SaveWorkspace());
    }

    private void OnSetStatusActiveClick(object sender, RoutedEventArgs e) => UpdateSelectedStatus("Đang học");
    private void OnSetStatusGraduatedClick(object sender, RoutedEventArgs e) => UpdateSelectedStatus("Tốt nghiệp");
    private void OnSetStatusDroppedClick(object sender, RoutedEventArgs e) => UpdateSelectedStatus("Thôi học");

    private void UpdateSelectedStatus(string status)
    {
        var targets = GetTargetStudents();
        foreach (var s in targets) s.Status = status;
        _shell.SaveWorkspace();
        ApplyFilter();
    }

    private void OnDeleteSelectedStudentClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var targets = GetTargetStudents();
        if (targets.Count == 0) return;

        if (MessageBox.Show($"Xóa {targets.Count} học sinh đang chọn khỏi lớp?", "Xác nhận xóa", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        foreach (var t in targets)
        {
            _shell.SelectedClass.Students.Remove(t);
            foreach (var sub in _shell.SelectedClass.Subjects)
                sub.Grades.RemoveAll(g => g.StudentCode.Equals(t.StudentCode, StringComparison.OrdinalIgnoreCase));
        }
        _shell.SaveWorkspace();
        ApplyFilter();
    }

    private List<StudentProfile> GetTargetStudents()
    {
        if (_shell.SelectedClass is null) return [];
        var checkedList = _shell.SelectedClass.Students.Where(s => s.IsSelected).ToList();
        if (checkedList.Count > 0) return checkedList;
        if (StudentsGrid.SelectedItem is StudentProfile single) return [single];
        return [];
    }

    private void OnDeleteClassClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        if (MessageBox.Show($"Xóa toàn bộ lớp '{_shell.SelectedClass.Name}'?", "Xác nhận", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        _shell.Workspace.Classes.Remove(_shell.SelectedClass);
        _shell.SelectedClass = _shell.Workspace.Classes.FirstOrDefault();
        _shell.SaveWorkspace();
    }

    private void OnExportFile3Click(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách học viên 51 cột (Mẫu 1)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DanhSachHocVien_{_shell.SelectedClass.ClassCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            ExcelImportService.ExportStudentRosterExcel(_shell.SelectedClass, dlg.FileName);
            _shell.StatusText = $"Đã xuất Danh sách học viên (Mẫu 1): {dlg.FileName}";
        }
    }

    private void OnPrintRosterClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var doc = BuiltInReportEngine.BuildDocument(
            BuiltInTemplateKind.TrungTuyenBienCheLop,
            _shell.SelectedClass,
            _shell.SelectedSubject,
            null,
            _shell.SettingsService.Current);

        var preview = new PrintPreviewWindow(doc) { Owner = Window.GetWindow(this) };
        preview.ShowDialog();
    }
}
