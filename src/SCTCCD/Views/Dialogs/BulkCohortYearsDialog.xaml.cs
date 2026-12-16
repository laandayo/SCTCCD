using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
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
    private bool _suppressQuickCombo;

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

        RefreshQuickCohortCombo();
    }

    private void RefreshQuickCohortCombo()
    {
        _suppressQuickCombo = true;
        QuickCohortCombo.ItemsSource = _rules.Select(r => r.CohortLabel).ToList();
        var defaultChoice = _rules.FirstOrDefault(r => r.CohortLabel.Contains("28"))?.CohortLabel
                            ?? _rules.FirstOrDefault()?.CohortLabel;
        QuickCohortCombo.SelectedItem = defaultChoice;
        if (defaultChoice is not null)
        {
            QuickYearsBox.Text = _rules.First(r => r.CohortLabel == defaultChoice).AcademicYears;
        }
        _suppressQuickCombo = false;
    }

    private void OnQuickCohortChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressQuickCombo) return;
        if (QuickCohortCombo.SelectedItem is string label)
        {
            var rule = _rules.FirstOrDefault(r => string.Equals(r.CohortLabel, label, StringComparison.OrdinalIgnoreCase));
            if (rule is not null)
                QuickYearsBox.Text = rule.AcademicYears;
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

    private void SetActionButtonsEnabled(bool enabled)
    {
        QuickApplyBtn.IsEnabled = enabled;
        AutoDetectBulkBtn.IsEnabled = enabled;
        SaveApplyBtn.IsEnabled = enabled;
    }

    private async void OnQuickApplySingleCohortClick(object sender, RoutedEventArgs e)
    {
        if (QuickCohortCombo.SelectedItem is not string selectedLabel || string.IsNullOrWhiteSpace(QuickYearsBox.Text))
        {
            MessageBox.Show(this, "Vui lòng chọn Khóa và nhập Niên khóa mới (ví dụ: 2024 - 2026).", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var normLabel = CohortCatalogHelper.NormalizeCohortLabel(selectedLabel);
        var newYears = QuickYearsBox.Text.Trim();

        var existingRule = _rules.FirstOrDefault(r => string.Equals(r.CohortLabel, normLabel, StringComparison.OrdinalIgnoreCase));
        if (existingRule is not null)
            existingRule.AcademicYears = newYears;
        else
            _rules.Add(new CohortYearRuleRow { CohortLabel = normLabel, AcademicYears = newYears, ClassCount = CountClassesInCohort(normLabel) });

        // Cập nhật cho tất cả các lớp thuộc Khóa vừa chọn (dù trước đó tên lớp chưa tách CohortLabel)
        var map = BuildRuleDictionary();
        map[normLabel] = newYears;

        SetActionButtonsEnabled(false);
        try
        {
            var (_, _, msg) = await _shell.BulkUpdateCohortYearsAsync(map, detectFromNameFirst: true);
            foreach (var row in _classRows)
                row.NotifyRefreshed();
            foreach (var rule in _rules)
                rule.ClassCount = CountClassesInCohort(rule.CohortLabel);

            MessageBox.Show(this, msg, "Cập nhật nhanh hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        finally
        {
            SetActionButtonsEnabled(true);
        }
    }

    private async void OnAutoDetectAndApplyBulkClick(object sender, RoutedEventArgs e)
    {
        var map = BuildRuleDictionary();
        SetActionButtonsEnabled(false);
        try
        {
            var (_, _, msg) = await _shell.BulkUpdateCohortYearsAsync(map, detectFromNameFirst: true);
            foreach (var row in _classRows)
                row.NotifyRefreshed();
            foreach (var rule in _rules)
                rule.ClassCount = CountClassesInCohort(rule.CohortLabel);

            MessageBox.Show(this, msg, "Cập nhật hàng loạt hoàn tất", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        finally
        {
            SetActionButtonsEnabled(true);
        }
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
        RefreshQuickCohortCombo();
    }

    private void OnDeleteCohortRuleClick(object sender, RoutedEventArgs e)
    {
        if (CohortMapGrid.SelectedItem is CohortYearRuleRow row)
        {
            _rules.Remove(row);
            RefreshQuickCohortCombo();
        }
    }

    private async void OnSaveAndApplyClick(object sender, RoutedEventArgs e)
    {
        var map = BuildRuleDictionary();
        SetActionButtonsEnabled(false);
        try
        {
            var (_, _, msg) = await _shell.BulkUpdateCohortYearsAsync(map, detectFromNameFirst: false);
            MessageBox.Show(this, msg, "Lưu & Đồng bộ Database", MessageBoxButton.OK, MessageBoxImage.Information);
            DialogResult = true;
            Close();
        }
        finally
        {
            SetActionButtonsEnabled(true);
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
