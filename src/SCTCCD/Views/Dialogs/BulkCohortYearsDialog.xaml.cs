using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using SCTCCD.Models;
using SCTCCD.ViewModels;

namespace SCTCCD.Views.Dialogs;

public sealed class CohortYearRuleRow : INotifyPropertyChanged
{
    private string _cohortLabel = string.Empty;
    private string _academicYears = string.Empty;
    private int _classCount;

    public string CohortLabel
    {
        get => _cohortLabel;
        set { _cohortLabel = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string AcademicYears
    {
        get => _academicYears;
        set { _academicYears = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public int ClassCount
    {
        get => _classCount;
        set { _classCount = value; OnPropertyChanged(); }
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public sealed class ClassCohortEditRow : INotifyPropertyChanged
{
    public SchoolClass Model { get; }
    public string ClassCode => Model.ClassCode;
    public string ClassName => Model.Name;
    public int StudentCount => Model.Students.Count;

    public string CohortLabel
    {
        get => Model.CohortLabel;
        set
        {
            Model.CohortLabel = CohortCatalogHelper.NormalizeCohortLabel(value);
            Model.IsDirtyForSql = true;
            OnPropertyChanged();
        }
    }

    public string AcademicYears
    {
        get => Model.AcademicYears;
        set
        {
            Model.AcademicYears = value?.Trim() ?? string.Empty;
            Model.IsDirtyForSql = true;
            OnPropertyChanged();
        }
    }

    public ClassCohortEditRow(SchoolClass model) => Model = model;

    public void NotifyRefreshed()
    {
        OnPropertyChanged(nameof(CohortLabel));
        OnPropertyChanged(nameof(AcademicYears));
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class BulkCohortYearsDialog : Window
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<CohortYearRuleRow> _rules = [];
    private readonly ObservableCollection<ClassCohortEditRow> _classRows = [];

    public BulkCohortYearsDialog(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();

        LoadData();
        CohortMapGrid.ItemsSource = _rules;
        ClassesCohortGrid.ItemsSource = _classRows;
    }

    private void LoadData()
    {
        _rules.Clear();
        _classRows.Clear();

        var map = _shell.SettingsService.Current.CohortAcademicYearMap
                  ?? CohortCatalogHelper.CreateDefaultCohortYearMap();

        // Bổ sung tự động các khóa phát hiện thêm từ tên các lớp đang có
        var allLabels = new Dictionary<string, string>(map, StringComparer.OrdinalIgnoreCase);
        foreach (var sc in _shell.Workspace.Classes)
        {
            var detected = !string.IsNullOrWhiteSpace(sc.CohortLabel)
                ? CohortCatalogHelper.NormalizeCohortLabel(sc.CohortLabel)
                : CohortCatalogHelper.ExtractCohortLabel(sc.Name);
            if (!string.IsNullOrWhiteSpace(detected) && !allLabels.ContainsKey(detected))
            {
                allLabels[detected] = CohortCatalogHelper.ResolveAcademicYearsForCohort(detected, allLabels);
            }
        }

        foreach (var kv in allLabels.OrderBy(x => x.Key))
        {
            var normKey = CohortCatalogHelper.NormalizeCohortLabel(kv.Key);
            _rules.Add(new CohortYearRuleRow
            {
                CohortLabel = normKey,
                AcademicYears = kv.Value,
                ClassCount = CountClassesInCohort(normKey)
            });
        }

        foreach (var sc in _shell.Workspace.Classes)
        {
            _classRows.Add(new ClassCohortEditRow(sc));
        }
    }

    private int CountClassesInCohort(string cohortLabel)
    {
        var norm = CohortCatalogHelper.NormalizeCohortLabel(cohortLabel);
        return _shell.Workspace.Classes.Count(c =>
        {
            var cCohort = !string.IsNullOrWhiteSpace(c.CohortLabel)
                ? CohortCatalogHelper.NormalizeCohortLabel(c.CohortLabel)
                : CohortCatalogHelper.ExtractCohortLabel(c.Name);
            return string.Equals(cCohort, norm, StringComparison.OrdinalIgnoreCase);
        });
    }

    private Dictionary<string, string> BuildRuleDictionary()
    {
        var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in _rules)
        {
            if (string.IsNullOrWhiteSpace(r.CohortLabel) || string.IsNullOrWhiteSpace(r.AcademicYears))
                continue;
            var key = CohortCatalogHelper.NormalizeCohortLabel(r.CohortLabel);
            dict[key] = r.AcademicYears.Trim();
        }
        return dict;
    }

    private void OnAutoDetectAndApplyBulkClick(object sender, RoutedEventArgs e)
    {
        var map = BuildRuleDictionary();
        _shell.SettingsService.Current.CohortAcademicYearMap = map;
        _shell.SettingsService.Save();

        int updated = CohortCatalogHelper.BulkApplyCohortAndYears(_shell.Workspace.Classes, map, detectFromNameFirst: true);
        _shell.SaveWorkspace(allClassesDirty: true);

        foreach (var row in _classRows)
            row.NotifyRefreshed();
        foreach (var rule in _rules)
            rule.ClassCount = CountClassesInCohort(rule.CohortLabel);

        MessageBox.Show(
            this,
            $"Đã tự động nhận diện Khóa từ tên lớp và cập nhật hàng loạt Niên khóa cho {updated}/{_shell.Workspace.Classes.Count} lớp!",
            "Cập nhật hàng loạt hoàn tất",
            MessageBoxButton.OK,
            MessageBoxImage.Information);
    }

    private void OnAddCohortRuleClick(object sender, RoutedEventArgs e)
    {
        int nextNum = 31;
        var existingNums = _rules
            .Select(r => new string(r.CohortLabel.Where(char.IsDigit).ToArray()))
            .Select(d => int.TryParse(d, out var n) ? n : 0)
            .Where(n => n > 0)
            .ToList();
        if (existingNums.Count > 0)
            nextNum = existingNums.Max() + 1;

        var label = $"Khóa {nextNum}";
        var years = CohortCatalogHelper.ResolveAcademicYearsForCohort(label);
        _rules.Add(new CohortYearRuleRow
        {
            CohortLabel = label,
            AcademicYears = years,
            ClassCount = CountClassesInCohort(label)
        });
    }

    private void OnDeleteCohortRuleClick(object sender, RoutedEventArgs e)
    {
        if (CohortMapGrid.SelectedItem is CohortYearRuleRow row)
            _rules.Remove(row);
    }

    private void OnSaveAndApplyClick(object sender, RoutedEventArgs e)
    {
        var map = BuildRuleDictionary();
        _shell.SettingsService.Current.CohortAcademicYearMap = map;
        _shell.SettingsService.Save();

        // Cập nhật đồng bộ các lớp đang trống khóa hoặc khớp theo bảng mới
        CohortCatalogHelper.BulkApplyCohortAndYears(_shell.Workspace.Classes, map, detectFromNameFirst: false);
        _shell.SaveWorkspace(allClassesDirty: true);

        DialogResult = true;
        Close();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
