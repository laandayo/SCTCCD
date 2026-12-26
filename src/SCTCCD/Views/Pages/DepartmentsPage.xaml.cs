using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public sealed class DepartmentListEntry
{
    public DepartmentGroup Raw { get; init; } = new();
    public string Name => Raw.Name;
    public string Subtitle => $"{Raw.DisplayShort} • {Raw.ClassIds.Count} lớp";
}

public sealed class ClassAssignmentRow : INotifyPropertyChanged
{
    private readonly Action<SchoolClass, bool> _onToggle;
    private bool _isAssignedToActive;

    public SchoolClass SchoolClass { get; init; } = new();
    public string ClassName => SchoolClass.Name;
    public string CohortLabel => string.IsNullOrWhiteSpace(SchoolClass.CohortLabel) ? "—" : SchoolClass.CohortLabel;
    public string AcademicYears => SchoolClass.AcademicYears;
    public int StudentCount => SchoolClass.Students.Count;
    public string CurrentDepartmentName { get; set; } = "(Chưa phân ngành)";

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

    public ClassAssignmentRow(bool initialAssigned, Action<SchoolClass, bool> onToggle)
    {
        _isAssignedToActive = initialAssigned;
        _onToggle = onToggle;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class DepartmentsPage : UserControl
{
    private readonly AppShellController _shell;
    private DepartmentGroup? _activeDep;
    private List<ClassAssignmentRow> _visibleRows = [];
    private bool _suppressEvents;

    public DepartmentsPage(AppShellController shell)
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
        AddDepBtn.IsEnabled = edit;
        RenameDepBtn.IsEnabled = edit;
        DeleteDepBtn.IsEnabled = edit;
        AssignAllVisibleBtn.IsEnabled = edit;
        UnassignAllVisibleBtn.IsEnabled = edit;
        DepNameBox.IsReadOnly = !edit;
        DepShortNameBox.IsReadOnly = !edit;
    }

    private void ReloadAll()
    {
        _suppressEvents = true;
        var prevDepId = _activeDep?.Id;

        var entries = _shell.Workspace.Departments
            .Select(d => new DepartmentListEntry { Raw = d })
            .ToList();
        DepartmentsListBox.ItemsSource = entries;

        var match = entries.FirstOrDefault(e => e.Raw.Id == prevDepId) ?? entries.FirstOrDefault();
        DepartmentsListBox.SelectedItem = match;
        _activeDep = match?.Raw;

        DepNameBox.Text = _activeDep?.Name ?? string.Empty;
        DepShortNameBox.Text = _activeDep?.ShortName ?? string.Empty;
        ActiveDepTitle.Text = _activeDep is null
            ? "Hãy tạo một ngành/khoa ở cột bên trái"
            : $"Gán lớp vào: {_activeDep.Name} ({_activeDep.ClassIds.Count} lớp)";

        var prevCohort = (CohortFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        CohortFilterCombo.Items.Clear();
        CohortFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả khóa", Tag = "ALL" });
        foreach (var c in CohortCatalogHelper.GetDistinctCohortLabels(_shell.Workspace.Classes))
            CohortFilterCombo.Items.Add(new ComboBoxItem { Content = c, Tag = c });
        SelectCohortByTag(prevCohort);

        _suppressEvents = false;
        RefreshClassesGrid();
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
        var cohort = (CohortFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "ALL";
        var kw = ClassSearchBox?.Text?.Trim() ?? string.Empty;
        bool onlyUnassigned = OnlyUnassignedCheck?.IsChecked == true;

        var query = CohortCatalogHelper.FilterClassesByCohort(_shell.Workspace.Classes, cohort).AsEnumerable();
        if (!string.IsNullOrWhiteSpace(kw))
            query = query.Where(c => c.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) || c.ClassCode.Contains(kw, StringComparison.OrdinalIgnoreCase));

        var rows = new List<ClassAssignmentRow>();
        foreach (var sc in query.OrderBy(c => c.CohortLabel).ThenBy(c => c.Name))
        {
            var currentDep = ConductAndDepartmentService.FindDepartmentForClass(_shell.Workspace.Departments, sc.Id);
            if (onlyUnassigned && currentDep is not null) continue;

            bool isMine = _activeDep is not null && currentDep?.Id == _activeDep.Id;
            rows.Add(new ClassAssignmentRow(isMine, OnToggleClassAssigned)
            {
                SchoolClass = sc,
                CurrentDepartmentName = currentDep?.Name ?? "(Chưa phân ngành)"
            });
        }

        _visibleRows = rows;
        ClassesGrid.ItemsSource = _visibleRows;
    }

    private void OnToggleClassAssigned(SchoolClass sc, bool assign)
    {
        if (_activeDep is null || _suppressEvents) return;
        if (!_shell.GuardEditMode("phân chia lớp vào ngành")) return;

        ConductAndDepartmentService.AssignClassesToDepartment(
            _shell.Workspace.Departments,
            assign ? _activeDep.Id : null,
            [sc.Id]);
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnDepartmentSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        _activeDep = (DepartmentsListBox.SelectedItem as DepartmentListEntry)?.Raw;
        DepNameBox.Text = _activeDep?.Name ?? string.Empty;
        DepShortNameBox.Text = _activeDep?.ShortName ?? string.Empty;
        ActiveDepTitle.Text = _activeDep is null
            ? "Hãy chọn một ngành bên trái"
            : $"Gán lớp vào: {_activeDep.Name} ({_activeDep.ClassIds.Count} lớp)";
        RefreshClassesGrid();
    }

    private void OnFilterChanged(object sender, EventArgs e)
    {
        if (_suppressEvents) return;
        RefreshClassesGrid();
    }

    private void OnAddDepartmentClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("tạo ngành mới")) return;
        var name = DepNameBox.Text?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(name))
        {
            MessageBox.Show("Vui lòng nhập tên ngành / khoa.", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (_shell.Workspace.Departments.Any(d => d.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show($"Ngành '{name}' đã tồn tại.", "Trùng tên", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var shortName = string.IsNullOrWhiteSpace(DepShortNameBox.Text) ? name : DepShortNameBox.Text.Trim();
        var dep = new DepartmentGroup
        {
            Name = name,
            ShortName = shortName,
            SortOrder = _shell.Workspace.Departments.Count
        };
        _shell.Workspace.Departments.Add(dep);
        _activeDep = dep;
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnRenameDepartmentClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("sửa tên ngành")) return;
        if (_activeDep is null) return;
        var name = DepNameBox.Text?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(name)) return;

        _activeDep.Name = name;
        _activeDep.ShortName = string.IsNullOrWhiteSpace(DepShortNameBox.Text) ? name : DepShortNameBox.Text.Trim();
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnDeleteDepartmentClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa ngành")) return;
        if (_activeDep is null) return;

        if (MessageBox.Show($"Xóa ngành '{_activeDep.Name}'? (Các lớp sẽ không bị xóa, chỉ chuyển về Chưa phân ngành.)", "Xác nhận xóa", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        _shell.Workspace.Departments.Remove(_activeDep);
        _activeDep = _shell.Workspace.Departments.FirstOrDefault();
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnAssignAllVisibleClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("gán hàng loạt lớp vào ngành")) return;
        if (_activeDep is null || _visibleRows.Count == 0) return;

        var ids = _visibleRows.Select(r => r.SchoolClass.Id).ToList();
        ConductAndDepartmentService.AssignClassesToDepartment(_shell.Workspace.Departments, _activeDep.Id, ids);
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnUnassignAllVisibleClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("bỏ gán hàng loạt lớp")) return;
        if (_activeDep is null || _visibleRows.Count == 0) return;

        var ids = _visibleRows.Where(r => r.IsAssignedToActive).Select(r => r.SchoolClass.Id).ToList();
        if (ids.Count == 0) return;
        ConductAndDepartmentService.AssignClassesToDepartment(_shell.Workspace.Departments, null, ids);
        _shell.SaveDepartments();
        ReloadAll();
    }

    private void OnOpenReportClick(object sender, RoutedEventArgs e)
    {
        var dlg = new AcademicConductSummaryExportDialog(_shell)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
    }
}
