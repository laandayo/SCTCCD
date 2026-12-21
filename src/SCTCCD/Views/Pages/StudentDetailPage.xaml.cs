using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public partial class StudentDetailPage : UserControl
{
    private readonly AppShellController _shell;
    private StudentDetailSummary? _summary;
    private bool _suppressFilter;

    public StudentDetailPage(AppShellController shell)
    {
        _shell = shell;
        InitializeComponent();
    }

    public void LoadStudent(SchoolClass sc, StudentProfile st)
    {
        _summary = StudentDetailSummaryService.BuildSummary(sc, st);

        TopBreadcrumbText.Text = $"{sc.Name}  /  {st.StudentCode}";
        AvatarInitialsText.Text = BuildInitials(st.FullName);
        StudentFullNameText.Text = st.FullName;
        StudentCodeBadgeText.Text = st.StudentCode;
        StudentClassCohortText.Text = $"Lớp: {sc.Name}   •   {(string.IsNullOrWhiteSpace(sc.CohortLabel) ? "Chưa phân khóa" : sc.CohortLabel)}   •   Niên khóa: {sc.AcademicYears}";

        StudentStatusText.Text = string.IsNullOrWhiteSpace(st.Status) ? "Đang học" : st.Status;
        if (st.IsWithdrawnOrDropped)
        {
            StudentStatusBadge.SetResourceReference(Border.BackgroundProperty, "DangerSubtleBrush");
            StudentStatusText.SetResourceReference(TextBlock.ForegroundProperty, "DangerBrush");
        }
        else
        {
            StudentStatusBadge.SetResourceReference(Border.BackgroundProperty, "SuccessSubtleBrush");
            StudentStatusText.SetResourceReference(TextBlock.ForegroundProperty, "SuccessBrush");
        }

        InfoBirthText.Text = $"Ngày sinh: {Dash(st.BirthDate)}";
        InfoGenderText.Text = $"Giới tính: {Dash(st.Gender)}";
        InfoPhoneText.Text = $"SĐT: {Dash(st.Phone)}";
        InfoAddressText.Text = $"HKTT: {Dash(st.PermanentAddress)}";
        InfoAddressText.ToolTip = st.PermanentAddress;
        InfoEthnicityText.Text = $"Dân tộc: {Dash(st.Ethnicity)}";
        InfoGradSystemText.Text = $"Hệ TN: {Dash(st.GraduationSystem)}";
        InfoMotherText.Text = $"Mẹ: {Dash(st.MotherName)}";
        InfoFatherText.Text = $"Cha: {Dash(st.FatherName)}";

        KpiGpaText.Text = _summary.OverallGpa.HasValue
            ? _summary.OverallGpa.Value.ToString("0.00", CultureInfo.InvariantCulture)
            : "—";
        KpiRankText.Text = string.IsNullOrWhiteSpace(_summary.AcademicRank)
            ? "Chưa xếp loại"
            : $"Xếp loại: {_summary.AcademicRank}";
        KpiCreditsText.Text = $"{_summary.PassedCountedCredits:0.#} / {_summary.TotalCountedCredits:0.#}";
        KpiSubjectsPassedText.Text = $"{_summary.PassedSubjectsCount} / {_summary.TotalSubjectsCount} môn ({_summary.PassRatePercent:0.#}%)";
        KpiProgressBar.Value = _summary.PassRatePercent;
        KpiRetakeText.Text = _summary.RetakeSubjectsCount.ToString();
        KpiLowTbktSubText.Text = $"Trong đó TBKT < 5: {_summary.LowTbktCount} môn";

        _suppressFilter = true;
        SemesterFilterCombo.Items.Clear();
        SemesterFilterCombo.Items.Add(new ComboBoxItem { Content = "Tất cả học kỳ", Tag = "ALL", IsSelected = true });
        foreach (var sem in _summary.AvailableSemesters)
        {
            SemesterFilterCombo.Items.Add(new ComboBoxItem
            {
                Content = $"{SemesterCatalog.GetShortTabName(sem)} — {sem}",
                Tag = sem
            });
        }
        SubjectSearchBox.Text = string.Empty;
        _suppressFilter = false;

        ApplyFilter();
    }

    private void OnFilterChanged(object sender, EventArgs e)
    {
        if (_suppressFilter) return;
        ApplyFilter();
    }

    private void ApplyFilter()
    {
        if (_summary is null) return;
        IEnumerable<StudentSubjectDetailRow> query = _summary.SubjectRows;

        var semTag = (SemesterFilterCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        if (!string.IsNullOrWhiteSpace(semTag) && !semTag.Equals("ALL", StringComparison.OrdinalIgnoreCase))
        {
            query = query.Where(r => SemesterCatalog.AreSameSemester(r.Semester, semTag));
        }

        var kw = SubjectSearchBox.Text?.Trim();
        if (!string.IsNullOrWhiteSpace(kw))
        {
            query = query.Where(r =>
                r.SubjectName.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                r.SubjectCode.Contains(kw, StringComparison.OrdinalIgnoreCase));
        }

        SubjectGradesGrid.ItemsSource = query.ToList();
    }

    private void OnBackClick(object sender, RoutedEventArgs e)
        => _shell.NavigateTo("Students");

    private void OnExportTranscriptExcelClick(object sender, RoutedEventArgs e)
    {
        if (_summary is null) return;
        var dlg = new SaveFileDialog
        {
            Title = "Xuất Phiếu tổng hợp điểm học viên (.xlsx)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"PhieuDiem_{_summary.Student.StudentCode}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() != true) return;

        try
        {
            StudentDetailSummaryService.ExportStudentTranscriptExcel(_summary, _shell.SettingsService.Current, dlg.FileName);
            _shell.StatusText = $"Đã xuất Phiếu điểm học viên '{_summary.Student.FullName}': {dlg.FileName}";
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Lỗi xuất Phiếu điểm: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void OnPrintTranscriptClick(object sender, RoutedEventArgs e)
    {
        if (_summary is null) return;
        var doc = StudentDetailSummaryService.BuildPrintableTranscriptDocument(_summary, _shell.SettingsService.Current);
        var win = new PrintPreviewWindow(doc) { Owner = Window.GetWindow(this) };
        win.ShowDialog();
    }

    private static string Dash(string? value)
        => string.IsNullOrWhiteSpace(value) ? "—" : value.Trim();

    private static string BuildInitials(string fullName)
    {
        if (string.IsNullOrWhiteSpace(fullName)) return "HV";
        var parts = fullName.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 1) return parts[0][..1].ToUpperInvariant();
        return $"{parts[0][0]}{parts[^1][0]}".ToUpperInvariant();
    }
}
