using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Pages;

public sealed class TeacherListEntry
{
    public TeacherProfile Raw { get; init; } = new();
    public string FullName => string.IsNullOrWhiteSpace(Raw.FullName) ? "(Chưa đặt tên)" : Raw.FullName;
    public string Subtitle
    {
        get
        {
            var phone = string.IsNullOrWhiteSpace(Raw.Phone) ? "Chưa có SĐT" : Raw.Phone;
            return $"{phone} • CN {Raw.HomeroomClassIds.Count} lớp";
        }
    }
}

public sealed class HomeroomAssignmentRow : INotifyPropertyChanged
{
    private readonly Action<SchoolClass, bool> _onToggle;
    private bool _isAssignedToActive;

    public SchoolClass SchoolClass { get; init; } = new();
    public string ClassName => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public string AcademicYears => SchoolClass.AcademicYears;
    public int StudentCount => SchoolClass.Students.Count;
    public string CurrentTeacherName { get; set; } = "(Chưa có)";

    public bool IsAssignedToActive
    {
        get => _isAssignedToActive;
        set
        {
            if (_isAssignedToActive == value) return;
            _isAssignedToActive = value;
            OnPropertyChanged();
            _onToggle(SchoolClass, value);
        }
    }

    public HomeroomAssignmentRow(bool initialAssigned, Action<SchoolClass, bool> onToggle)
    {
        _isAssignedToActive = initialAssigned;
        _onToggle = onToggle;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class TeachersPage : UserControl
{
    private readonly AppShellController _shell;
    private TeacherProfile? _activeTeacher;
    private List<HomeroomAssignmentRow> _visibleRows = [];
    private bool _suppressEvents;

    public TeachersPage(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();
        DataContext = _shell;
        _shell.WorkspaceChanged += (_, _) => ReloadAll();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        ReloadAll();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        bool edit = _shell.IsEditMode;
        AddTeacherBtn.IsEnabled = edit;
        DeleteTeacherBtn.IsEnabled = edit;
        SaveTeacherBtn.IsEnabled = edit;
        AssignAllVisibleBtn.IsEnabled = edit;
        UnassignAllVisibleBtn.IsEnabled = edit;
        TeacherNameBox.IsReadOnly = !edit;
        TeacherPhoneBox.IsReadOnly = !edit;
        TeacherDeptBox.IsReadOnly = !edit;
        TeacherNoteBox.IsReadOnly = !edit;
    }

    private void ReloadAll()
    {
        _suppressEvents = true;
        var prevId = _activeTeacher?.Id;
        var kw = TeacherSearchBox?.Text?.Trim() ?? string.Empty;

        var entries = _shell.Workspace.Teachers
            .Where(t => string.IsNullOrWhiteSpace(kw) ||
                        t.FullName.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                        t.Phone.Contains(kw, StringComparison.OrdinalIgnoreCase))
            .OrderBy(t => t.FullName, StringComparer.OrdinalIgnoreCase)
            .Select(t => new TeacherListEntry { Raw = t })
            .ToList();

        TeachersListBox.ItemsSource = entries;
        var match = entries.FirstOrDefault(e => e.Raw.Id == prevId) ?? entries.FirstOrDefault();
        TeachersListBox.SelectedItem = match;
        _activeTeacher = match?.Raw;

        var prevCohort = (CohortFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        CohortFilterCombo.Items.Clear();
        CohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "ALL" });
        foreach (var c in CohortCatalogHelper.GetDistinctCohortLabels(_shell.Workspace.Classes))
            CohortFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });
        SelectCohortByTag(prevCohort);

        BindActiveProfile();
        _suppressEvents = false;
        RefreshClassesGrid();
    }

    private void BindActiveProfile()
    {
        if (_activeTeacher is null)
        {
            ProfileNameHeader.Text = "Chưa có giáo viên nào được chọn";
            CopyPhoneBtn.Visibility = Visibility.Collapsed;
            HomeroomCountBadge.Text = string.Empty;
            TeacherNameBox.Text = string.Empty;
            TeacherPhoneBox.Text = string.Empty;
            TeacherDeptBox.Text = string.Empty;
            TeacherNoteBox.Text = string.Empty;
            return;
        }

        ProfileNameHeader.Text = _activeTeacher.FullName;
        if (!string.IsNullOrWhiteSpace(_activeTeacher.Phone))
        {
            CopyPhoneBtn.Visibility = Visibility.Visible;
            CopyPhoneBtnText.Text = $"📞 {_activeTeacher.Phone} (Bấm để Copy)";
        }
        else
        {
            CopyPhoneBtn.Visibility = Visibility.Collapsed;
        }

        HomeroomCountBadge.Text = $"• Đang chủ nhiệm {_activeTeacher.HomeroomClassIds.Count} lớp";
        TeacherNameBox.Text = _activeTeacher.FullName;
        TeacherPhoneBox.Text = _activeTeacher.Phone;
        TeacherDeptBox.Text = _activeTeacher.Department;
        TeacherNoteBox.Text = _activeTeacher.Note;
    }

    private void SelectCohortByTag(string tag)
    {
        for (int i = 0; i < CohortFilterCombo.Items.Count; i++)
        {
            if (CohortFilterCombo.Items[i] is ComboBoxItem item &&
                string.Equals(item.Tag?.ToString(), tag, StringComparison.OrdinalIgnoreCase))
            {
                CohortFilterCombo.SelectedIndex = i;
                return;
            }
        }
        if (CohortFilterCombo.Items.Count > 0) CohortFilterCombo.SelectedIndex = 0;
    }

    private void RefreshClassesGrid()
    {
        var cohort = (CohortFilterCombo?.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        var kw = ClassSearchBox?.Text?.Trim() ?? string.Empty;
        bool onlyUnassigned = OnlyNoHomeroomCheck?.IsChecked == true;

        var query = CohortCatalogHelper.FilterClassesByCohort(_shell.Workspace.Classes, cohort).AsEnumerable();
        if (!string.IsNullOrWhiteSpace(kw))
            query = query.Where(c => c.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) || c.ClassCode.Contains(kw, StringComparison.OrdinalIgnoreCase));

        var rows = new List<HomeroomAssignmentRow>();
        foreach (var sc in query.OrderBy(c => c.CohortLabel).ThenBy(c => c.Name))
        {
            var currentTeacher = ConductAndDepartmentService.FindHomeroomTeacherForClass(_shell.Workspace.Teachers, sc);
            var label = currentTeacher?.FullName ?? (string.IsNullOrWhiteSpace(sc.HomeroomTeacher) ? "(Chưa có)" : sc.HomeroomTeacher);
            bool hasTeacher = currentTeacher is not null || !string.IsNullOrWhiteSpace(sc.HomeroomTeacher);
            if (onlyUnassigned && hasTeacher) continue;

            bool isMine = _activeTeacher is not null &&
                          (currentTeacher?.Id == _activeTeacher.Id || _activeTeacher.HomeroomClassIds.Contains(sc.Id, StringComparer.OrdinalIgnoreCase));
            rows.Add(new HomeroomAssignmentRow(isMine, OnToggleHomeroomAssigned)
            {
                SchoolClass = sc,
                CurrentTeacherName = label
            });
        }

        _visibleRows = rows;
        ClassesGrid.ItemsSource = _visibleRows;
    }

    private void OnToggleHomeroomAssigned(SchoolClass sc, bool assign)
    {
        if (_activeTeacher is null || _suppressEvents) return;
        if (!_shell.GuardEditMode("phân công giáo viên chủ nhiệm")) return;

        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(
            _shell.Workspace,
            assign ? _activeTeacher.Id : null,
            [sc.Id]);
        _shell.SaveTeachers(triggerClassSync: true);
        ReloadAll();
    }

    private void OnTeacherSearchChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEvents) return;
        ReloadAll();
    }

    private void OnTeacherSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        _activeTeacher = (TeachersListBox.SelectedItem as TeacherListEntry)?.Raw;
        BindActiveProfile();
        RefreshClassesGrid();
    }

    private void OnClassFilterChanged(object sender, EventArgs e)
    {
        if (_suppressEvents) return;
        RefreshClassesGrid();
    }

    private void OnCopyPhoneClick(object sender, RoutedEventArgs e)
    {
        if (_activeTeacher is null || string.IsNullOrWhiteSpace(_activeTeacher.Phone)) return;
        Clipboard.SetText(_activeTeacher.Phone.Trim());
        _shell.StatusText = $"✅ Đã sao chép SĐT '{_activeTeacher.Phone}' của GV {_activeTeacher.FullName} vào Clipboard!";
    }

    private void OnAddTeacherClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm giáo viên mới")) return;
        var teacher = new TeacherProfile
        {
            FullName = "Giáo viên mới",
            Phone = string.Empty,
            Department = string.Empty
        };
        _shell.Workspace.Teachers.Add(teacher);
        _activeTeacher = teacher;
        _shell.SaveTeachers();
        ReloadAll();
        TeacherNameBox.Focus();
        TeacherNameBox.SelectAll();
    }

    private void OnSaveTeacherClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("lưu hồ sơ giáo viên")) return;
        if (_activeTeacher is null) return;
        var name = TeacherNameBox.Text?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Vui lòng nhập họ và tên giáo viên.", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            TeacherNameBox.Focus();
            return;
        }

        _activeTeacher.FullName = name;
        _activeTeacher.Phone = TeacherPhoneBox.Text?.Trim() ?? string.Empty;
        _activeTeacher.Department = TeacherDeptBox.Text?.Trim() ?? string.Empty;
        _activeTeacher.Note = TeacherNoteBox.Text?.Trim() ?? string.Empty;

        // Cập nhật đồng bộ tên GVCN cho tất cả các lớp giáo viên này đang chủ nhiệm
        bool touchedClass = false;
        foreach (var cid in _activeTeacher.HomeroomClassIds)
        {
            var cls = _shell.Workspace.Classes.FirstOrDefault(c => c.Id.Equals(cid, StringComparison.OrdinalIgnoreCase));
            if (cls is not null && cls.HomeroomTeacher != name)
            {
                cls.HomeroomTeacher = name;
                cls.IsDirtyForSql = true;
                touchedClass = true;
            }
        }

        _shell.SaveTeachers(triggerClassSync: touchedClass);
        ReloadAll();
    }

    private void OnDeleteTeacherClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa giáo viên")) return;
        if (_activeTeacher is null) return;

        if (MessageBox.Show($"Xóa giáo viên '{_activeTeacher.FullName}' khỏi danh sách?", "Xác nhận xóa", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        bool touchedClass = _activeTeacher.HomeroomClassIds.Count > 0;
        foreach (var cid in _activeTeacher.HomeroomClassIds)
        {
            var cls = _shell.Workspace.Classes.FirstOrDefault(c => c.Id.Equals(cid, StringComparison.OrdinalIgnoreCase));
            if (cls is not null && cls.HomeroomTeacher.Equals(_activeTeacher.FullName, StringComparison.OrdinalIgnoreCase))
            {
                cls.HomeroomTeacher = string.Empty;
                cls.IsDirtyForSql = true;
            }
        }

        _shell.Workspace.Teachers.Remove(_activeTeacher);
        _activeTeacher = _shell.Workspace.Teachers.FirstOrDefault();
        _shell.SaveTeachers(triggerClassSync: touchedClass);
        ReloadAll();
    }

    private void OnAssignAllVisibleClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("phân chủ nhiệm hàng loạt")) return;
        if (_activeTeacher is null || _visibleRows.Count == 0) return;

        var ids = _visibleRows.Select(r => r.SchoolClass.Id).ToList();
        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(_shell.Workspace, _activeTeacher.Id, ids);
        _shell.SaveTeachers(triggerClassSync: true);
        ReloadAll();
    }

    private void OnUnassignAllVisibleClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("bỏ phân chủ nhiệm hàng loạt")) return;
        if (_activeTeacher is null || _visibleRows.Count == 0) return;

        var ids = _visibleRows.Where(r => r.IsAssignedToActive).Select(r => r.SchoolClass.Id).ToList();
        if (ids.Count == 0) return;
        ConductAndDepartmentService.AssignHomeroomClassesToTeacher(_shell.Workspace, null, ids);
        _shell.SaveTeachers(triggerClassSync: true);
        ReloadAll();
    }
}
