using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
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
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        LoadClassData();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        bool edit = _shell.IsEditMode;
        StudentsGrid.IsReadOnly = !edit;
        ClassNameBox.IsReadOnly = !edit;
        ClassCodeBox.IsReadOnly = !edit;
        CohortLabelBox.IsReadOnly = !edit;
        AcademicYearsBox.IsReadOnly = !edit;
        DecisionNoBox.IsReadOnly = !edit;
        DecisionDateBox.IsReadOnly = !edit;
        HomeroomCombo.IsEnabled = edit;
        DeleteClassBtn.IsEnabled = edit;
        AddStudentBtn.IsEnabled = edit;
        SaveStudentsBtn.IsEnabled = edit;
        BulkCohortBtn.IsEnabled = edit;

        CtxDropoutNone.IsEnabled = edit;
        CtxDropoutSem1.IsEnabled = edit;
        CtxDropoutSem2.IsEnabled = edit;
        CtxDropoutSem3.IsEnabled = edit;
        CtxDropoutSem4.IsEnabled = edit;
        CtxGraduated.IsEnabled = edit;
        CtxDeleteStudent.IsEnabled = edit;
    }

    private void OnViewStudentDetailClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var target = StudentsGrid.SelectedItem as StudentProfile ?? GetTargetStudents().FirstOrDefault();
        if (target is null) return;
        _shell.OpenStudentDetail(_shell.SelectedClass, target);
    }

    private void LoadClassData()
    {
        var sc = _shell.SelectedClass;
        _suppressMetaEvents = true;
        if (sc is null)
        {
            ClassQuickBadge.Text = "(Chưa chọn lớp)";
            HomeroomQuickBadge.Text = string.Empty;
            CopyHomeroomPhoneBtn.Visibility = Visibility.Collapsed;
            HomeroomCombo.Items.Clear();
            StudentsGrid.ItemsSource = null;
            _suppressMetaEvents = false;
            return;
        }

        ClassNameBox.Text = sc.Name;
        ClassCodeBox.Text = sc.ClassCode;
        CohortLabelBox.Text = sc.CohortLabel;
        AcademicYearsBox.Text = sc.AcademicYears;
        DecisionNoBox.Text = sc.DecisionNumber;
        DecisionDateBox.Text = sc.DecisionDate;

        var matchedTeacher = ConductAndDepartmentService.FindHomeroomTeacherForClass(_shell.Workspace.Teachers, sc);
        PopulateHomeroomCombo(sc, matchedTeacher);
        UpdateHomeroomQuickDisplay(sc, matchedTeacher);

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
        query = filterIdx switch
        {
            1 => query.Where(s => s.IsEnrolledInSemester("Kỳ 1")),
            2 => query.Where(s => s.IsEnrolledInSemester("Kỳ 2")),
            3 => query.Where(s => s.IsEnrolledInSemester("Kỳ 3")),
            4 => query.Where(s => s.IsEnrolledInSemester("Kỳ 4")),
            5 => query.Where(s => s.IsWithdrawnOrDropped),
            _ => query
        };

        var list = query.ToList();
        if (StudentsGrid is not null)
        {
            CommitPendingGridEdits();
            StudentsGrid.ItemsSource = list;
        }

        if (ClassQuickBadge is not null)
            ClassQuickBadge.Text = $"— {sc.Name} (Hiển thị: {list.Count}/{sc.Students.Count} HV)";
    }

    private void CommitPendingGridEdits()
    {
        if (StudentsGrid is null) return;
        try
        {
            StudentsGrid.CommitEdit(DataGridEditingUnit.Cell, true);
            StudentsGrid.CommitEdit(DataGridEditingUnit.Row, true);
        }
        catch
        {
            try { StudentsGrid.CancelEdit(DataGridEditingUnit.Row); } catch { }
        }
    }

    private void OnStudentsGridPreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
    {
        CommitPendingGridEdits();
        var dep = e.OriginalSource as DependencyObject;
        while (dep is not null && dep is not DataGridRow)
            dep = VisualTreeHelper.GetParent(dep);

        if (dep is DataGridRow row && !row.IsSelected)
        {
            StudentsGrid.SelectedItems.Clear();
            StudentsGrid.SelectedItem = row.Item;
            row.IsSelected = true;
        }
    }

    private void OnFilterChanged(object sender, EventArgs e) => ApplyFilter();

    private void OnBulkUpdateCohortsClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("sửa niên khóa hàng loạt")) return;
        var dlg = new BulkCohortYearsDialog(_shell)
        {
            Owner = Window.GetWindow(this)
        };
        if (dlg.ShowDialog() == true)
        {
            LoadClassData();
        }
    }

    private void OnClassMetaChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressMetaEvents || _shell.SelectedClass is null) return;
        if (!_shell.GuardEditMode("sửa thông tin lớp")) return;
        var sc = _shell.SelectedClass;
        sc.Name = ClassNameBox.Text.Trim();
        sc.ClassCode = ClassCodeBox.Text.Trim();
        sc.CohortLabel = CohortCatalogHelper.NormalizeCohortLabel(CohortLabelBox.Text.Trim());
        sc.AcademicYears = AcademicYearsBox.Text.Trim();
        sc.DecisionNumber = DecisionNoBox.Text.Trim();
        sc.DecisionDate = DecisionDateBox.Text.Trim();
        _shell.SaveWorkspace();
    }

    private void PopulateHomeroomCombo(SchoolClass sc, TeacherProfile? matchedTeacher)
    {
        HomeroomCombo.Items.Clear();
        HomeroomCombo.Items.Add(new ComboBoxItem { Content = "(Chưa phân công)", Tag = string.Empty });

        int selectedIdx = 0;
        var teachers = _shell.Workspace.Teachers
            .OrderBy(t => t.FullName, StringComparer.OrdinalIgnoreCase)
            .ToList();
        foreach (var t in teachers)
        {
            var label = string.IsNullOrWhiteSpace(t.Phone) ? t.FullName : $"{t.FullName} — {t.Phone}";
            HomeroomCombo.Items.Add(new ComboBoxItem { Content = label, Tag = t.Id });
            if (matchedTeacher is not null && string.Equals(t.Id, matchedTeacher.Id, StringComparison.OrdinalIgnoreCase))
                selectedIdx = HomeroomCombo.Items.Count - 1;
        }

        if (matchedTeacher is null && !string.IsNullOrWhiteSpace(sc.HomeroomTeacher))
        {
            HomeroomCombo.Items.Add(new ComboBoxItem
            {
                Content = sc.HomeroomTeacher,
                Tag = "LEGACY:" + sc.HomeroomTeacher
            });
            selectedIdx = HomeroomCombo.Items.Count - 1;
        }

        HomeroomCombo.SelectedIndex = selectedIdx;
    }

    private void UpdateHomeroomQuickDisplay(SchoolClass sc, TeacherProfile? matchedTeacher)
    {
        var gvcnName = matchedTeacher?.FullName ?? sc.HomeroomTeacher;
        HomeroomQuickBadge.Text = string.IsNullOrWhiteSpace(gvcnName) ? string.Empty : $"• GVCN: {gvcnName}";
        if (matchedTeacher is not null && !string.IsNullOrWhiteSpace(matchedTeacher.Phone))
        {
            CopyHomeroomPhoneBtn.Content = $"📞 {matchedTeacher.Phone}";
            CopyHomeroomPhoneBtn.Tag = matchedTeacher.Phone;
            CopyHomeroomPhoneBtn.Visibility = Visibility.Visible;
        }
        else
        {
            CopyHomeroomPhoneBtn.Visibility = Visibility.Collapsed;
        }
    }

    private void OnHomeroomTeacherChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressMetaEvents || _shell.SelectedClass is null) return;
        if (!_shell.GuardEditMode("đổi giáo viên chủ nhiệm"))
        {
            LoadClassData();
            return;
        }

        var tag = (HomeroomCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? string.Empty;
        if (tag.StartsWith("LEGACY:", StringComparison.OrdinalIgnoreCase))
            return;

        var sc = _shell.SelectedClass;
        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(
            _shell.Workspace,
            string.IsNullOrWhiteSpace(tag) ? null : tag,
            [sc.Id]);
        _shell.SaveTeachers(triggerClassSync: true);

        var matchedTeacher = ConductAndDepartmentService.FindHomeroomTeacherForClass(_shell.Workspace.Teachers, sc);
        UpdateHomeroomQuickDisplay(sc, matchedTeacher);
    }

    private void OnAddStudentClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm học viên")) return;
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
        Dispatcher.BeginInvoke(() => _shell.SaveWorkspaceQuiet());
    }

    private void OnDropoutComboSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressMetaEvents) return;
        if (sender is not ComboBox cb || !cb.IsLoaded || e.RemovedItems.Count == 0) return;
        if (!cb.IsDropDownOpen && !cb.IsKeyboardFocusWithin) return;
        if (!_shell.GuardEditMode("đổi tình trạng bỏ học")) return;

        _shell.SaveWorkspaceQuiet();
    }

    private void OnSetDropoutNoneClick(object sender, RoutedEventArgs e) => UpdateSelectedDropout("Đang học đủ các kỳ");
    private void OnSetDropoutSem1Click(object sender, RoutedEventArgs e) => UpdateSelectedDropout("Bỏ học từ Kỳ 1");
    private void OnSetDropoutSem2Click(object sender, RoutedEventArgs e) => UpdateSelectedDropout("Bỏ học từ Kỳ 2");
    private void OnSetDropoutSem3Click(object sender, RoutedEventArgs e) => UpdateSelectedDropout("Bỏ học từ Kỳ 3");
    private void OnSetDropoutSem4Click(object sender, RoutedEventArgs e) => UpdateSelectedDropout("Bỏ học từ Kỳ 4");
    private void OnSetStatusGraduatedClick(object sender, RoutedEventArgs e) => UpdateSelectedStatus("Tốt nghiệp");

    private void UpdateSelectedDropout(string dropoutChoice)
    {
        if (!_shell.GuardEditMode("cập nhật bỏ học")) return;
        CommitPendingGridEdits();
        var targets = GetTargetStudents();
        if (targets.Count == 0) return;
        foreach (var s in targets) s.DropoutDisplayChoice = dropoutChoice;
        _shell.SaveWorkspaceQuiet();
        ApplyFilter();
    }

    private void UpdateSelectedStatus(string status)
    {
        if (!_shell.GuardEditMode("cập nhật trạng thái")) return;
        CommitPendingGridEdits();
        var targets = GetTargetStudents();
        if (targets.Count == 0) return;
        foreach (var s in targets) s.Status = status;
        _shell.SaveWorkspaceQuiet();
        ApplyFilter();
    }

    private void OnDeleteSelectedStudentClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa học viên")) return;
        CommitPendingGridEdits();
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
        var selectedList = StudentsGrid.SelectedItems.OfType<StudentProfile>().ToList();
        if (selectedList.Count > 0) return selectedList;
        if (StudentsGrid.SelectedItem is StudentProfile single) return [single];
        return [];
    }

    private void OnDeleteClassClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa lớp")) return;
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

    private void OnCopyHomeroomPhoneClick(object sender, RoutedEventArgs e)
    {
        if (CopyHomeroomPhoneBtn.Tag is string phone && !string.IsNullOrWhiteSpace(phone))
        {
            Clipboard.SetText(phone.Trim());
            _shell.StatusText = $"✅ Đã sao chép SĐT GVCN '{phone}' vào Clipboard!";
        }
    }

    private void OnOpenExamPaperDialogClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null)
        {
            MessageBox.Show("Vui lòng chọn một lớp học trước khi xuất/in Biên bản thi.", "Chưa chọn lớp", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new ExamPaperExportDialog(_shell, _shell.SelectedClass)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
    }
}
