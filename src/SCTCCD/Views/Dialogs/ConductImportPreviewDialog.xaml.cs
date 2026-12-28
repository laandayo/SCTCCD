using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using SCTCCD.Models;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public sealed class EditableConductPreviewItem : INotifyPropertyChanged
{
    private readonly Action _onChanged;
    public ConductImportPreviewRow Raw { get; }

    public EditableConductPreviewItem(ConductImportPreviewRow raw, Action onChanged)
    {
        Raw = raw;
        _onChanged = onChanged;
    }

    public bool IsSelected
    {
        get => Raw.IsSelected;
        set { Raw.IsSelected = value; OnPropertyChanged(); _onChanged(); }
    }

    public string StudentCode
    {
        get => Raw.StudentCode;
        set { Raw.StudentCode = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string FirstName
    {
        get => Raw.FirstName;
        set { Raw.FirstName = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string LastName
    {
        get => Raw.LastName;
        set { Raw.LastName = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string BirthDate
    {
        get => Raw.BirthDate;
        set { Raw.BirthDate = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string ClassName
    {
        get => Raw.ClassName;
        set { Raw.ClassName = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string AcademicYear
    {
        get => Raw.AcademicYear;
        set { Raw.AcademicYear = ConductAndDepartmentService.NormalizeAcademicYear(value); OnPropertyChanged(); }
    }

    public string ScoreText
    {
        get => Raw.Score.HasValue ? Raw.Score.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
        set
        {
            var s = value?.Trim().Replace(',', '.');
            if (string.IsNullOrWhiteSpace(s)) Raw.Score = null;
            else if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var d)) Raw.Score = Math.Round(d, 2);
            Raw.Classification = ConductAndDepartmentService.ClassifyConductScore(Raw.Score);
            OnPropertyChanged();
            OnPropertyChanged(nameof(Classification));
        }
    }

    public string Classification
    {
        get => Raw.Classification;
        set { Raw.Classification = value?.Trim() ?? string.Empty; OnPropertyChanged(); }
    }

    public string MatchStatus => Raw.MatchStatus;
    public string SourceSheet => Raw.SourceSheet;
    public string SourceFile => Raw.SourceFile;

    public void RefreshAll() => OnPropertyChanged(string.Empty);

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? prop = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
}

public partial class ConductImportPreviewDialog : Window
{
    private readonly CohortWorkspace _workspace;
    private readonly ObservableCollection<EditableConductPreviewItem> _items = [];

    public ConductImportResult? ImportResult { get; private set; }

    public ConductImportPreviewDialog(
        CohortWorkspace workspace,
        List<ConductImportPreviewRow> previewRows,
        SchoolClass? preferredClass = null)
    {
        InitializeComponent();
        _workspace = workspace;

        TargetClassCombo.ItemsSource = workspace.Classes;
        if (preferredClass is not null)
            TargetClassCombo.SelectedItem = workspace.Classes.FirstOrDefault(c => c.Id == preferredClass.Id);

        var years = workspace.ConductAcademicYears
            .Concat(workspace.ConductRecords.Select(r => r.AcademicYear))
            .Concat(previewRows.Select(r => r.AcademicYear))
            .Where(y => !string.IsNullOrWhiteSpace(y))
            .Select(ConductAndDepartmentService.NormalizeAcademicYear)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(y => y, StringComparer.OrdinalIgnoreCase)
            .ToList();
        foreach (var y in years)
            ApplyYearCombo.Items.Add(y);

        if (previewRows.Count > 0)
        {
            ApplyYearCombo.Text = !string.IsNullOrWhiteSpace(previewRows[0].AcademicYear)
                ? ConductAndDepartmentService.NormalizeAcademicYear(previewRows[0].AcademicYear)
                : (years.LastOrDefault() ?? string.Empty);
            if (TargetClassCombo.SelectedItem is null)
            {
                var preferredId = previewRows.FirstOrDefault(r => !string.IsNullOrWhiteSpace(r.ClassId))?.ClassId;
                if (!string.IsNullOrWhiteSpace(preferredId))
                    TargetClassCombo.SelectedItem = workspace.Classes.FirstOrDefault(c => c.Id == preferredId);
            }
        }
        else if (years.Count > 0)
        {
            ApplyYearCombo.Text = years[^1];
        }
        if (TargetClassCombo.SelectedItem is null && workspace.Classes.Count > 0)
            TargetClassCombo.SelectedIndex = 0;

        foreach (var r in previewRows)
            _items.Add(new EditableConductPreviewItem(r, UpdateSummary));

        PreviewGrid.ItemsSource = _items;
        UpdateSummary();
    }

    private void UpdateSummary()
    {
        int selected = _items.Count(i => i.IsSelected);
        int matched = _items.Count(i => i.MatchStatus.StartsWith("✅"));
        SummaryText.Text = $"Đã chọn {selected}/{_items.Count} dòng để import • Khớp Mã SV: {matched}/{_items.Count}";
    }

    private void OnApplyYearToAllClick(object sender, RoutedEventArgs e)
    {
        var year = ConductAndDepartmentService.NormalizeAcademicYear(ApplyYearCombo.Text);
        if (string.IsNullOrWhiteSpace(year))
        {
            MessageBox.Show(this, "Vui lòng chọn hoặc nhập năm học hợp lệ (VD: 2025-2026).", "Thiếu năm học", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (!ApplyYearCombo.Items.Contains(year))
            ApplyYearCombo.Items.Add(year);
        ApplyYearCombo.Text = year;
        foreach (var item in _items)
            item.AcademicYear = year;
    }

    private void OnRematchSelectedClassClick(object sender, RoutedEventArgs e)
    {
        if (TargetClassCombo.SelectedItem is not SchoolClass sc) return;
        int matched = 0;
        foreach (var item in _items)
        {
            if (ConductAndDepartmentService.RematchPreviewRowToClass(item.Raw, sc))
                matched++;
            item.RefreshAll();
        }
        UpdateSummary();
        MessageBox.Show(this, $"Đã khớp lại theo lớp '{sc.Name}': {matched}/{_items.Count} học viên khớp Mã SV.", "Kết quả khớp lớp", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnSelectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var i in _items) i.IsSelected = true;
        UpdateSummary();
    }

    private void OnUnselectAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var i in _items) i.IsSelected = false;
        UpdateSummary();
    }

    private void OnConfirmImportClick(object sender, RoutedEventArgs e)
    {
        PreviewGrid.CommitEdit(System.Windows.Controls.DataGridEditingUnit.Cell, true);
        PreviewGrid.CommitEdit(System.Windows.Controls.DataGridEditingUnit.Row, true);

        var selectedRaw = _items.Where(i => i.IsSelected).Select(i => i.Raw).ToList();
        if (selectedRaw.Count == 0)
        {
            MessageBox.Show(this, "Chưa có dòng nào được tích chọn để import.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        ImportResult = ConductAndDepartmentService.CommitConductPreviewRows(_workspace, selectedRaw);
        DialogResult = true;
        Close();
    }

    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
