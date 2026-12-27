using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using SCTCCD.Models;
using SCTCCD.Services;

namespace SCTCCD.Views.Dialogs;

public partial class AutoEstimateConductDialog : Window
{
    private readonly CohortWorkspace _workspace;
    private bool _suppressEvents = true;
    private bool _userEditedYear;

    public AutoEstimateConductResult? Result { get; private set; }
    public string SelectedClassName { get; private set; } = string.Empty;

    public AutoEstimateConductDialog(
        CohortWorkspace workspace,
        SchoolClass? initialClass,
        string? initialYear)
    {
        InitializeComponent();
        _workspace = workspace;
        YearCombo.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler(OnYearTextChanged));

        _suppressEvents = true;
        ClassCombo.ItemsSource = workspace.Classes;
        if (initialClass is not null)
            ClassCombo.SelectedItem = workspace.Classes.FirstOrDefault(c => c.Id == initialClass.Id);
        if (ClassCombo.SelectedItem is null && workspace.Classes.Count > 0)
            ClassCombo.SelectedIndex = 0;

        PopulateSemestersAndYears(preserveUserYear: !string.IsNullOrWhiteSpace(initialYear), explicitYear: initialYear);
        _suppressEvents = false;

        if (!string.IsNullOrWhiteSpace(initialYear))
            _userEditedYear = true;

        UpdatePreview();
    }

    private void PopulateSemestersAndYears(bool preserveUserYear, string? explicitYear = null)
    {
        var sc = ClassCombo.SelectedItem as SchoolClass;
        SemesterCombo.Items.Clear();

        int preferredSem = sc is not null ? ConductAndDepartmentService.ResolveLatestNonEmptySemester(sc) : 1;
        int selectedIdx = 0;
        for (int i = 0; i < SemesterCatalog.All.Count; i++)
        {
            var opt = SemesterCatalog.All[i];
            int subjectCount = sc?.Subjects.Count(sub => SemesterCatalog.GetSemesterNumber(sub.Semester) == opt.Number) ?? 0;
            SemesterCombo.Items.Add(new ComboBoxItem
            {
                Content = $"{opt.CanonicalName} — {subjectCount} môn",
                Tag = opt.Number
            });
            if (opt.Number == preferredSem)
                selectedIdx = i;
        }
        if (SemesterCombo.Items.Count > 0)
            SemesterCombo.SelectedIndex = selectedIdx;

        var autoYear = sc is not null
            ? ConductAndDepartmentService.ResolveConductAcademicYearForSemester(sc.AcademicYears, preferredSem)
            : $"{DateTime.Now.Year}-{DateTime.Now.Year + 1}";

        var targetYear = preserveUserYear && !string.IsNullOrWhiteSpace(explicitYear)
            ? ConductAndDepartmentService.NormalizeAcademicYear(explicitYear)
            : autoYear;

        var years = _workspace.ConductAcademicYears
            .Concat(_workspace.ConductRecords.Select(r => r.AcademicYear))
            .Concat([autoYear, targetYear])
            .Where(y => !string.IsNullOrWhiteSpace(y))
            .Select(ConductAndDepartmentService.NormalizeAcademicYear)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(y => y, StringComparer.OrdinalIgnoreCase)
            .ToList();

        YearCombo.Items.Clear();
        foreach (var y in years)
            YearCombo.Items.Add(y);
        YearCombo.Text = targetYear;
    }

    private int GetSelectedSemesterNumber()
    {
        if (SemesterCombo.SelectedItem is ComboBoxItem item && item.Tag is int num)
            return num;
        return 1;
    }

    private void OnClassChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        _suppressEvents = true;
        PopulateSemestersAndYears(preserveUserYear: _userEditedYear, explicitYear: YearCombo.Text);
        _suppressEvents = false;
        UpdatePreview();
    }

    private void OnSelectionChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressEvents) return;
        if (sender == SemesterCombo && !_userEditedYear && ClassCombo.SelectedItem is SchoolClass sc)
        {
            _suppressEvents = true;
            var autoYear = ConductAndDepartmentService.ResolveConductAcademicYearForSemester(sc.AcademicYears, GetSelectedSemesterNumber());
            if (!YearCombo.Items.Contains(autoYear))
                YearCombo.Items.Add(autoYear);
            YearCombo.Text = autoYear;
            _suppressEvents = false;
        }
        UpdatePreview();
    }

    private void OnYearTextChanged(object sender, TextChangedEventArgs e)
    {
        if (_suppressEvents) return;
        _userEditedYear = true;
        UpdatePreview();
    }

    private void UpdatePreview()
    {
        if (ClassCombo is null || SemesterCombo is null || YearCombo is null || PreviewStatsText is null || OverwriteExistingCheck is null)
            return;

        if (ClassCombo.SelectedItem is not SchoolClass sc)
        {
            PreviewStatsText.Text = "Chưa có lớp học nào được chọn.";
            return;
        }

        int semNum = GetSelectedSemesterNumber();
        var semName = SemesterCatalog.All.FirstOrDefault(x => x.Number == semNum)?.CanonicalName ?? $"Học kỳ {semNum}";
        var normYear = ConductAndDepartmentService.NormalizeAcademicYear(YearCombo.Text);
        bool overwrite = OverwriteExistingCheck.IsChecked == true;

        var synthesis = GradeCalculator.BuildSemesterSynthesis(sc, semName);
        var countedSubjectIds = synthesis.Subjects
            .Where(s => !s.ExcludeFromSummary)
            .Select(s => s.Id)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var existingByCode = _workspace.ConductRecords
            .Where(r => ConductAndDepartmentService.NormalizeAcademicYear(r.AcademicYear).Equals(normYear, StringComparison.OrdinalIgnoreCase))
            .GroupBy(r => r.StudentCode.Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);

        int below7 = 0;
        int atOrAbove7 = 0;
        int noGpa = 0;
        int wouldOverwrite = 0;
        int wouldKeep = 0;

        foreach (var row in synthesis.Rows.Where(r => !r.IsFlaggedDroppedInSemester))
        {
            bool hasCountedGrade = row.SubjectGrades.Any(kv =>
                countedSubjectIds.Contains(kv.Key) && kv.Value.EffectiveFinalScore.HasValue);
            if (!row.SemesterGpa.HasValue || !hasCountedGrade)
            {
                noGpa++;
                continue;
            }

            bool hasExistingScore = existingByCode.TryGetValue(row.Student.StudentCode.Trim(), out var ex) && ex.Score.HasValue;
            if (hasExistingScore && !overwrite)
            {
                wouldKeep++;
                continue;
            }

            if (hasExistingScore)
                wouldOverwrite++;

            if (row.SemesterGpa.Value < 7.0) below7++;
            else atOrAbove7++;
        }

        var lines = new List<string>
        {
            $"• Học viên GPA < 7.0 → 71đ (Khá): {below7} HV",
            $"• Học viên GPA ≥ 7.0 → 73đ (Khá): {atOrAbove7} HV",
            $"• Bỏ qua (chưa có GPA ở {semName}): {noGpa} HV"
        };

        if (string.IsNullOrWhiteSpace(normYear))
            lines.Add("⚠️ Vui lòng nhập năm học rèn luyện hợp lệ (VD: 2025-2026).");
        else if (overwrite && wouldOverwrite > 0)
            lines.Add($"• Sẽ ghi đè {wouldOverwrite} HV đã có điểm rèn luyện năm {normYear}.");
        else if (!overwrite && wouldKeep > 0)
            lines.Add($"• Sẽ giữ nguyên {wouldKeep} HV đã có điểm rèn luyện năm {normYear}.");

        PreviewStatsText.Text = string.Join("\n", lines);
    }

    private void OnApplyClick(object sender, RoutedEventArgs e)
    {
        if (ClassCombo.SelectedItem is not SchoolClass sc)
        {
            MessageBox.Show(this, "Vui lòng chọn một lớp học.", "Thiếu thông tin", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var year = ConductAndDepartmentService.NormalizeAcademicYear(YearCombo.Text);
        if (string.IsNullOrWhiteSpace(year))
        {
            MessageBox.Show(this, "Vui lòng nhập năm học hợp lệ theo định dạng YYYY-YYYY (VD: 2025-2026).", "Thiếu năm học", MessageBoxButton.OK, MessageBoxImage.Information);
            YearCombo.Focus();
            return;
        }

        Result = ConductAndDepartmentService.AutoEstimateConductScoresForClass(
            _workspace,
            sc,
            year,
            GetSelectedSemesterNumber(),
            overwriteExisting: OverwriteExistingCheck.IsChecked == true);
        SelectedClassName = sc.Name;
        DialogResult = true;
        Close();
    }

    private void OnCancelClick(object sender, RoutedEventArgs e) => DialogResult = false;
}
