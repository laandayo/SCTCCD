using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using SCTCCD.Models;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public partial class SwapConductYearDialog : Window
{
    private readonly CohortWorkspace _workspace;
    private readonly SchoolClass _schoolClass;
    private bool _suppressEvents = true;

    public SwapConductYearResult? Result { get; private set; }

    public SwapConductYearDialog(
        CohortWorkspace workspace,
        SchoolClass schoolClass,
        string? initialFromYear)
    {
        InitializeComponent();
        _workspace = workspace;
        _schoolClass = schoolClass;

        FromYearCombo.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler(OnYearTextChanged));
        ToYearCombo.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler(OnYearTextChanged));

        ClassNameHeaderText.Text = $"Lớp: {schoolClass.Name}";

        var years = workspace.ConductAcademicYears
            .Concat(workspace.ConductRecords.Select(r => r.AcademicYear))
            .Where(y => !string.IsNullOrWhiteSpace(y))
            .Select(ConductAndDepartmentService.NormalizeAcademicYear)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(y => y, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var fromDefault = !string.IsNullOrWhiteSpace(initialFromYear)
            ? ConductAndDepartmentService.NormalizeAcademicYear(initialFromYear)
            : (years.FirstOrDefault() ?? $"{DateTime.Now.Year}-{DateTime.Now.Year + 1}");

        var toDefault = years.FirstOrDefault(y => !string.Equals(y, fromDefault, StringComparison.OrdinalIgnoreCase))
            ?? $"{DateTime.Now.Year}-{DateTime.Now.Year + 1}";

        foreach (var y in years)
        {
            FromYearCombo.Items.Add(y);
            ToYearCombo.Items.Add(y);
        }

        FromYearCombo.Text = fromDefault;
        ToYearCombo.Text = toDefault;
        _suppressEvents = false;
        UpdatePreview();
    }

    private void OnSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        UpdatePreview();
    }

    private void OnYearTextChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEvents) return;
        UpdatePreview();
    }

    private void UpdatePreview()
    {
        if (FromYearCombo is null || ToYearCombo is null || PreviewText is null)
            return;

        var fromYear = ConductAndDepartmentService.NormalizeAcademicYear(FromYearCombo.Text);
        var toYear = ConductAndDepartmentService.NormalizeAcademicYear(ToYearCombo.Text);
        if (string.IsNullOrWhiteSpace(fromYear) || string.IsNullOrWhiteSpace(toYear))
        {
            PreviewText.Text = "Vui lòng chọn hoặc nhập đủ cả 2 năm học hợp lệ (VD: 2025-2026 và 2026-2027).";
            return;
        }
        if (string.Equals(fromYear, toYear, StringComparison.OrdinalIgnoreCase))
        {
            PreviewText.Text = "Hai năm học đang giống nhau — hãy chọn 2 năm học khác nhau.";
            return;
        }

        var studentCodes = _schoolClass.Students
            .Select(s => s.StudentCode.Trim())
            .Where(c => !string.IsNullOrEmpty(c))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var fromRecs = _workspace.ConductRecords
            .Where(r => ConductAndDepartmentService.RecordBelongsToClass(r, _schoolClass, studentCodes) &&
                        ConductAndDepartmentService.NormalizeAcademicYear(r.AcademicYear).Equals(fromYear, StringComparison.OrdinalIgnoreCase))
            .ToList();
        var toRecs = _workspace.ConductRecords
            .Where(r => ConductAndDepartmentService.RecordBelongsToClass(r, _schoolClass, studentCodes) &&
                        ConductAndDepartmentService.NormalizeAcademicYear(r.AcademicYear).Equals(toYear, StringComparison.OrdinalIgnoreCase))
            .ToList();

        static bool HasValue(ConductRecord r) => r.Score.HasValue || !string.IsNullOrWhiteSpace(r.Classification);
        int fromScored = fromRecs.Count(HasValue);
        int toScored = toRecs.Count(HasValue);

        string actionText;
        if (fromRecs.Count == 0 && toRecs.Count == 0)
            actionText = "⚠️ Chưa có bản ghi nào ở cả 2 năm học.";
        else if ((fromScored > 0 && toScored > 0) || (fromScored == 0 && toScored == 0 && fromRecs.Count > 0 && toRecs.Count > 0))
            actionText = $"⇄ Sẽ HOÁN ĐỔI dữ liệu giữa {fromYear} và {toYear}.";
        else if (fromScored > 0 || (toScored == 0 && fromRecs.Count > 0))
            actionText = $"→ Sẽ CHUYỂN dữ liệu từ {fromYear} sang {toYear}.";
        else
            actionText = $"← Sẽ CHUYỂN dữ liệu từ {toYear} sang {fromYear}.";

        PreviewText.Text =
            $"• {fromYear}: {fromRecs.Count} dòng ({fromScored} dòng có điểm/xếp loại)\n" +
            $"• {toYear}: {toRecs.Count} dòng ({toScored} dòng có điểm/xếp loại)\n" +
            actionText;
    }

    private void OnApplyClick(object sender, RoutedEventArgs e)
    {
        var fromYear = ConductAndDepartmentService.NormalizeAcademicYear(FromYearCombo.Text);
        var toYear = ConductAndDepartmentService.NormalizeAcademicYear(ToYearCombo.Text);
        if (string.IsNullOrWhiteSpace(fromYear) || string.IsNullOrWhiteSpace(toYear))
        {
            MessageBox.Show(this, "Vui lòng chọn/nhập đủ cả 2 năm học hợp lệ.", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (string.Equals(fromYear, toYear, StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this, "Hai năm học phải khác nhau.", "Không hợp lệ", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var res = ConductAndDepartmentService.SwapOrMoveConductAcademicYear(_workspace, _schoolClass, fromYear, toYear);
        if (res.AffectedCount == 0)
        {
            MessageBox.Show(this, res.Message, "Không có dữ liệu để chuyển", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        Result = res;
        DialogResult = true;
        Close();
    }

    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
