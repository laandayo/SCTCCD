using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.ViewModels;
using SCTCCD.Views.Dialogs;

namespace SCTCCD.Views.Pages;

public sealed class StudentGradeRowViewModel : INotifyPropertyChanged
{
    private readonly StudentProfile _student;
    private readonly StudentSubjectGrade _grade;
    private readonly SubjectModule _subject;
    private readonly Action _onChanged;
    private readonly double _minTbkt;
    private readonly double _maxAbsPct;

    public int Index { get; }
    public string StudentCode => _student.StudentCode;
    public string FirstName => _student.FirstName;
    public string LastName => _student.LastName;
    public string BirthDate => _student.BirthDate;
    public StudentSubjectGrade RawGrade => _grade;
    public StudentProfile RawStudent => _student;

    public StudentGradeRowViewModel(
        int index,
        StudentProfile student,
        StudentSubjectGrade grade,
        SubjectModule subject,
        double minTbkt,
        double maxAbsPct,
        Action onChanged)
    {
        Index = index;
        _student = student;
        _grade = grade;
        _subject = subject;
        _minTbkt = minTbkt;
        _maxAbsPct = maxAbsPct;
        _onChanged = onChanged;
    }

    public string ExamNumber
    {
        get => _grade.ExamNumber?.ToString() ?? string.Empty;
        set { if (_grade.IsLocked) return; _grade.ExamNumber = int.TryParse(value, out var n) ? n : null; NotifyAll(); }
    }

    public string PaperSheets
    {
        get => _grade.PaperSheets;
        set { if (_grade.IsLocked) return; _grade.PaperSheets = value?.Trim() ?? string.Empty; NotifyAll(); }
    }

    public string SealCode
    {
        get => _grade.SealCode;
        set { if (_grade.IsLocked) return; _grade.SealCode = value?.Trim() ?? string.Empty; NotifyAll(); }
    }

    public string QuestionCode
    {
        get => _grade.QuestionCode;
        set { if (_grade.IsLocked) return; _grade.QuestionCode = value?.Trim() ?? string.Empty; NotifyAll(); }
    }

    public string Mark11 { get => Fmt(_grade.Mark11); set { if (_grade.IsLocked) return; _grade.Mark11 = ParseScore(value); Recalc(); } }
    public string Mark12 { get => Fmt(_grade.Mark12); set { if (_grade.IsLocked) return; _grade.Mark12 = ParseScore(value); Recalc(); } }
    public string Mark13 { get => Fmt(_grade.Mark13); set { if (_grade.IsLocked) return; _grade.Mark13 = ParseScore(value); Recalc(); } }
    public string Mark14 { get => Fmt(_grade.Mark14); set { if (_grade.IsLocked) return; _grade.Mark14 = ParseScore(value); Recalc(); } }

    public string Mark21 { get => Fmt(_grade.Mark21); set { if (_grade.IsLocked) return; _grade.Mark21 = ParseScore(value); Recalc(); } }
    public string Mark22 { get => Fmt(_grade.Mark22); set { if (_grade.IsLocked) return; _grade.Mark22 = ParseScore(value); Recalc(); } }
    public string Mark23 { get => Fmt(_grade.Mark23); set { if (_grade.IsLocked) return; _grade.Mark23 = ParseScore(value); Recalc(); } }
    public string Mark24 { get => Fmt(_grade.Mark24); set { if (_grade.IsLocked) return; _grade.Mark24 = ParseScore(value); Recalc(); } }
    public string Mark25 { get => Fmt(_grade.Mark25); set { if (_grade.IsLocked) return; _grade.Mark25 = ParseScore(value); Recalc(); } }
    public string Mark26 { get => Fmt(_grade.Mark26); set { if (_grade.IsLocked) return; _grade.Mark26 = ParseScore(value); Recalc(); } }

    public string TestAverage
    {
        get => Fmt(_grade.TestAverage);
        set { if (_grade.IsLocked) return; _grade.TestAverage = ParseScore(value); Recalc(); }
    }

    public string AbsencePercent
    {
        get => _grade.AbsencePercent > 0 ? _grade.AbsencePercent.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
        set { if (_grade.IsLocked) return; _grade.AbsencePercent = ParseScore(value, 100) ?? 0; NotifyAll(); }
    }

    public string WrittenScore { get => Fmt(_grade.WrittenScore); set { if (_grade.IsLocked) return; _grade.WrittenScore = ParseScore(value); Recalc(); } }
    public string OralScore { get => Fmt(_grade.OralScore); set { if (_grade.IsLocked) return; _grade.OralScore = ParseScore(value); Recalc(); } }
    public string SupervisorScore { get => Fmt(_grade.SupervisorScore); set { if (_grade.IsLocked) return; _grade.SupervisorScore = ParseScore(value); Recalc(); } }
    public string EnterpriseScore { get => Fmt(_grade.EnterpriseScore); set { if (_grade.IsLocked) return; _grade.EnterpriseScore = ParseScore(value); Recalc(); } }

    public string Exam1 { get => Fmt(_grade.Exam1); set { if (_grade.IsLocked) return; _grade.Exam1 = ParseScore(value); Recalc(); } }
    public string Exam2 { get => Fmt(_grade.Exam2); set { if (_grade.IsLocked) return; _grade.Exam2 = ParseScore(value); Recalc(); } }

    public string Summary1
    {
        get => Fmt(_grade.Summary1);
        set { if (_grade.IsLocked) return; _grade.Summary1 = ParseScore(value); NotifyAll(); }
    }

    public string Summary2
    {
        get => Fmt(_grade.Summary2);
        set { if (_grade.IsLocked) return; _grade.Summary2 = ParseScore(value); NotifyAll(); }
    }

    public string Note
    {
        get => string.IsNullOrWhiteSpace(_grade.Note) ? _student.Note : _grade.Note;
        set { if (_grade.IsLocked) return; _grade.Note = value?.Trim() ?? string.Empty; NotifyAll(); }
    }

    public bool IsLocked
    {
        get => _grade.IsLocked;
        set
        {
            if (_grade.IsLocked == value) return;
            _grade.IsLocked = value;
            NotifyAll();
        }
    }

    public string EligibilityLabel =>
        GradeCalculator.GetEligibilityLabel(_grade, _student, _minTbkt, _maxAbsPct);

    public bool IsLowTestAverage =>
        GradeCalculator.IsLowTestAverage(_grade, _minTbkt);

    public string ScoreWords =>
        GradeCalculator.ScoreToVietnameseWords(_grade.EffectiveFinalScore ?? _grade.EffectiveExamScore);

    public bool IsFlaggedForCurrentSemester
    {
        get => !_student.IsEnrolledInSemester(_subject.Semester);
        set
        {
            if (value)
            {
                int semNum = Math.Max(1, SemesterCatalog.GetSemesterNumber(_subject.Semester));
                _student.DropoutDisplayChoice = $"Bỏ học từ Kỳ {semNum}";
            }
            else
            {
                _student.DropoutDisplayChoice = "Đang học đủ các kỳ";
            }
            NotifyAll();
        }
    }

    public string FlagStatusText
    {
        get
        {
            var parts = new List<string>();
            if (_grade.IsLocked)
                parts.Add("🔒 Đã khóa");
            if (IsFlaggedForCurrentSemester)
                parts.Add($"🚩 Nghỉ từ {_student.DropoutFromSemester}");
            else if (!string.IsNullOrWhiteSpace(_student.DropoutFromSemester))
                parts.Add($"⚠️ Nghỉ từ {_student.DropoutFromSemester}");
            return string.Join(" | ", parts);
        }
    }

    public void Recalc()
    {
        if (_grade.IsLocked) return;
        GradeCalculator.RecalculateGrade(_grade, _subject, _student);
        NotifyAll();
    }

    public void ClearAllScores()
    {
        if (_grade.IsLocked) return;
        _grade.Mark11 = _grade.Mark12 = _grade.Mark13 = _grade.Mark14 = null;
        _grade.Mark21 = _grade.Mark22 = _grade.Mark23 = _grade.Mark24 = _grade.Mark25 = _grade.Mark26 = null;
        _grade.TestAverage = null;
        _grade.WrittenScore = _grade.OralScore = _grade.SupervisorScore = _grade.EnterpriseScore = null;
        _grade.Exam1 = _grade.Exam2 = _grade.Exam3 = _grade.Summary1 = _grade.Summary2 = _grade.Summary3 = null;
        NotifyAll();
    }

    private void NotifyAll()
    {
        OnPropertyChanged(string.Empty);
        _onChanged();
    }

    private static string Fmt(double? val)
        => val.HasValue ? val.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;

    private static double? ParseScore(string? raw, double max = 10.0)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var s = raw.Trim().Replace(',', '.');
        if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v))
        {
            return Math.Clamp(Math.Round(v, 2), 0.0, max);
        }
        return null;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? name = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
}

public partial class GradeEntryPage : UserControl
{
    private readonly AppShellController _shell;
    private readonly ObservableCollection<StudentGradeRowViewModel> _rows = [];
    private bool _suppressEvents;

    public GradeEntryPage(AppShellController shell)
    {
        _shell = shell;
        _suppressEvents = true;
        InitializeComponent();
        _suppressEvents = false;
        GradesGrid.ItemsSource = _rows;
        _shell.WorkspaceChanged += (_, _) => ReloadSubjectsAndRows();
        _shell.InspectModeChanged += (_, _) => ApplyInspectMode();
        ReloadSubjectsAndRows();
        ApplyInspectMode();
    }

    private void ApplyInspectMode()
    {
        bool edit = _shell.IsEditMode;
        GradesGrid.IsReadOnly = !edit;
        AddSubjectBtn.IsEnabled = edit;
        BulkImportBtn.IsEnabled = edit;
        DeleteSubjectBtn.IsEnabled = edit;
        MatchCatalogBtn.IsEnabled = edit;
        AutoSbdBtn.IsEnabled = edit;
        RecalcAllBtn.IsEnabled = edit;
        SubCodeBox.IsReadOnly = !edit;
        SubNameBox.IsReadOnly = !edit;
        SubCreditsBox.IsReadOnly = !edit;
        SubHoursBox.IsReadOnly = !edit;
        SubTeacherBox.IsReadOnly = !edit;
        SubExamDateBox.IsReadOnly = !edit;
        SubExamRoomBox.IsReadOnly = !edit;
        SubSemesterCombo.IsEnabled = edit;
        SubExamModeCombo.IsEnabled = edit;
        ExcludeFromSummaryCheck.IsEnabled = edit;
        CtxToggleLockRow.IsEnabled = edit;
        CtxAutoSbd.IsEnabled = edit;
        CtxPasteExam.IsEnabled = edit;
        CtxToggleDropFlag.IsEnabled = edit;
        CtxClearRow.IsEnabled = edit;
    }

    private void OnGradesGridBeginningEdit(object sender, DataGridBeginningEditEventArgs e)
    {
        if (e.Row.Item is StudentGradeRowViewModel row && row.IsLocked)
        {
            e.Cancel = true;
            _shell.StatusText = $"🔒 Dòng điểm của '{row.FirstName} {row.LastName}' đang bị khóa. Chuột phải chọn Mở khóa để chỉnh sửa.";
        }
    }

    private void OnToggleLockSelectedRowClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("khóa/mở khóa dòng điểm")) return;
        var targets = GradesGrid.SelectedItems.OfType<StudentGradeRowViewModel>().ToList();
        if (targets.Count == 0 && GradesGrid.SelectedItem is StudentGradeRowViewModel single)
            targets.Add(single);
        if (targets.Count == 0) return;

        bool newLockState = targets.Any(t => !t.IsLocked);
        foreach (var t in targets)
            t.IsLocked = newLockState;

        _shell.SaveWorkspace();
        _shell.StatusText = newLockState
            ? $"🔒 Đã khóa {targets.Count} dòng điểm (tô xanh lá — sẽ giữ nguyên kể cả khi Bulk Import lại)."
            : $"🔓 Đã mở khóa {targets.Count} dòng điểm.";
    }

    private void OnOpenRetakeExamListClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var dlg = new RetakeExamListDialog(
            _shell.SelectedClass,
            _shell.SelectedSubject,
            _shell.SettingsService.Current,
            allClasses: _shell.Workspace.Classes)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
    }

    private void OnOpenMultiClassRetakeDialogClick(object sender, RoutedEventArgs e)
    {
        var dlg = new MultiClassRetakeExportDialog(
            _shell.Workspace.Classes,
            _shell.SelectedClass,
            _shell.SettingsService.Current)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
    }

    private string? GetSelectedSemesterFilterTag()
    {
        if (GradeSemesterFilterCombo?.SelectedItem is ComboBoxItem item)
        {
            var tag = item.Tag?.ToString();
            if (!string.IsNullOrWhiteSpace(tag) && !tag.Equals("ALL", StringComparison.OrdinalIgnoreCase))
                return tag;
        }
        return null;
    }

    private void OnSemesterFilterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        ReloadSubjectsAndRows();
    }

    private void ReloadSubjectsAndRows()
    {
        _suppressEvents = true;
        var sc = _shell.SelectedClass;
        if (sc is null)
        {
            SubjectCombo.ItemsSource = null;
            _rows.Clear();
            LiveSummaryBadge.Text = "Chưa chọn lớp";
            _suppressEvents = false;
            return;
        }

        var semFilter = GetSelectedSemesterFilterTag();
        var filteredSubjects = string.IsNullOrWhiteSpace(semFilter)
            ? sc.Subjects.ToList()
            : sc.Subjects.Where(s => SemesterCatalog.AreSameSemester(s.Semester, semFilter)).ToList();

        SubjectCombo.ItemsSource = null;
        SubjectCombo.ItemsSource = filteredSubjects;

        if (filteredSubjects.Count == 0)
        {
            _shell.SelectedSubject = null;
            SubjectCombo.SelectedItem = null;
            _rows.Clear();
            var enrolledCount = sc.Students.Count(st => st.IsEnrolledInSemester(semFilter));
            var shortSem = string.IsNullOrWhiteSpace(semFilter) ? "Lớp" : SemesterCatalog.GetShortTabName(semFilter);
            LiveSummaryBadge.Text = $"{shortSem}: {enrolledCount} HV | 0 môn";
            LiveSummaryBadgeBorder.ToolTip = string.IsNullOrWhiteSpace(semFilter)
                ? $"Sĩ số theo học: {enrolledCount} học viên. Chưa có môn học nào (hãy nhấn Thêm hoặc Bulk)."
                : $"{shortSem}: Sĩ số {enrolledCount} học viên. Chưa có môn học ở kỳ này.";
            _suppressEvents = false;
            RefreshSemesterPanelOnly(semFilter);
            return;
        }

        if (_shell.SelectedSubject is null || !filteredSubjects.Contains(_shell.SelectedSubject))
            _shell.SelectedSubject = filteredSubjects[0];

        SubjectCombo.SelectedItem = _shell.SelectedSubject;
        _suppressEvents = false;

        LoadActiveSubjectIntoGrid();
    }

    private void LoadActiveSubjectIntoGrid()
    {
        var sc = _shell.SelectedClass;
        var sub = _shell.SelectedSubject;
        _rows.Clear();
        if (sc is null || sub is null) return;

        _suppressEvents = true;
        SubCodeBox.Text = sub.SubjectCode;
        SubNameBox.Text = sub.Name;
        SubCreditsBox.Text = sub.Credits.ToString("0.#", CultureInfo.InvariantCulture);
        SubHoursBox.Text = $"{sub.TotalHours}/{sub.TheoryHours}/{sub.PracticeHours}";
        SubTeacherBox.Text = sub.TeacherName;
        SubExamDateBox.Text = sub.ExamDate;
        SubExamRoomBox.Text = sub.ExamRoom;
        SubExamModeCombo.SelectedIndex = (int)sub.ExamMode;
        ExcludeFromSummaryCheck.IsChecked = sub.ExcludeFromSummary;

        // Chọn Học kỳ tương ứng theo SemesterCatalog
        bool matchedSem = false;
        foreach (ComboBoxItem item in SubSemesterCombo.Items)
        {
            if (SemesterCatalog.AreSameSemester(item.Content?.ToString(), sub.Semester))
            {
                SubSemesterCombo.SelectedItem = item;
                matchedSem = true;
                break;
            }
        }
        if (!matchedSem) SubSemesterCombo.SelectedIndex = 0;

        if (sub.ExamMode is SubjectExamMode.WrittenAndOral or SubjectExamMode.Internship)
            ShowSpecialScoreColsCheck.IsChecked = true;
        else if (sub.ExamMode == SubjectExamMode.OralOrPractical)
            ShowExamRoomColsCheck.IsChecked = true;

        UpdateColumnVisibility();
        UpdateSubjectFormulaHint(sub);
        _suppressEvents = false;

        // Giữ nguyên tất cả học viên trong phần mềm (bôi màu đỏ cho HV bị Flag nghỉ từ kỳ này trở đi)
        // Chỉ tạm ẩn trên lưới khi người dùng chủ động tích "Tạm ẩn dòng đã Flag"
        bool hideFlagged = HideFlaggedRowsCheck?.IsChecked == true;
        var visibleStudents = hideFlagged
            ? sc.Students.Where(st => st.IsEnrolledInSemester(sub.Semester)).ToList()
            : sc.Students.ToList();

        var cfg = _shell.SettingsService.Current;
        int idx = 1;
        foreach (var st in visibleStudents)
        {
            var g = sub.Grades.FirstOrDefault(x => x.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase));
            if (g is null)
            {
                g = new StudentSubjectGrade { StudentCode = st.StudentCode };
                sub.Grades.Add(g);
            }

            _rows.Add(new StudentGradeRowViewModel(
                idx++,
                st,
                g,
                sub,
                cfg.MinEligibleTestAverage,
                cfg.MaxAllowedAbsencePercent,
                OnAnyGradeEdited));
        }

        RefreshLiveStatsAndSemesterPanel();
    }

    private void OnAnyGradeEdited()
    {
        _shell.SaveWorkspaceQuiet();
        RefreshLiveStatsAndSemesterPanel();
    }

    private void RefreshLiveStatsAndSemesterPanel()
    {
        var sc = _shell.SelectedClass;
        var sub = _shell.SelectedSubject;
        if (sc is null || sub is null) return;

        var cfg = _shell.SettingsService.Current;
        int activeCount = _rows.Count(r => !r.IsFlaggedForCurrentSemester);
        int flaggedCount = _rows.Count(r => r.IsFlaggedForCurrentSemester);
        int eligible = _rows.Count(r => !r.IsFlaggedForCurrentSemester && GradeCalculator.IsEligibleForExam(r.RawGrade, r.RawStudent, cfg.MinEligibleTestAverage, cfg.MaxAllowedAbsencePercent));
        int passed = _rows.Count(r => !r.IsFlaggedForCurrentSemester && (r.RawGrade.EffectiveFinalScore ?? -1) >= 5.0);
        int retake = _rows.Count(r => !r.IsFlaggedForCurrentSemester && GradeCalculator.NeedsRetake(r.RawGrade, r.RawStudent));

        var flagSummary = flaggedCount > 0 ? $"\n• Đã Flag nghỉ từ kỳ này/trước: {flaggedCount} HV (không xuất sang Excel)" : string.Empty;
        var scoredGrades = _rows
            .Where(r => !r.IsFlaggedForCurrentSemester && r.RawGrade.EffectiveFinalScore.HasValue)
            .Select(r => r.RawGrade.EffectiveFinalScore!.Value)
            .ToList();
        var avgText = scoredGrades.Count > 0
            ? $"{scoredGrades.Average():0.00}"
            : "Chưa có điểm TK";

        LiveSummaryBadge.Text = $"HV: {activeCount} | Đạt: {passed} | Thi lại: {retake}";
        LiveSummaryBadgeBorder.ToolTip =
            $"Thống kê chi tiết môn: {sub.Name} ({SemesterCatalog.GetShortTabName(sub.Semester)})\n" +
            $"• Đang theo học: {activeCount} HV{flagSummary}\n" +
            $"• Đủ điều kiện dự thi: {eligible} HV\n" +
            $"• Đạt (>= 5.0): {passed} HV | Phải thi lại: {retake} HV\n" +
            $"• Điểm TKM trung bình: {avgText}";

        RefreshSemesterPanelOnly(sub.Semester);
    }

    private void RefreshSemesterPanelOnly(string? targetSemester)
    {
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        var semReport = GradeCalculator.BuildSemesterSynthesis(sc, targetSemester);
        var semLabel = string.IsNullOrWhiteSpace(targetSemester) ? "Toàn khóa" : SemesterCatalog.GetShortTabName(targetSemester);
        SemesterOverviewHeaderText.Text = $"📈 Tổng Hợp {semLabel} ({semReport.Rows.Count} HV • {semReport.Subjects.Count} môn • {semReport.TotalCredits} TC) & Danh Sách Thi Lại";

        RankStatsMiniGrid.ItemsSource = semReport.ClassificationStats.Select(s => new
        {
            s.RankCode,
            s.Count,
            PercentageFormatted = $"{s.Percentage:F1}%"
        }).ToList();

        if (semReport.RetakeGroups.Count == 0)
        {
            RetakeQuickBox.Text = "Chưa có học viên nào trong diện thi lại ở học kỳ này.";
        }
        else
        {
            var lines = new List<string>();
            foreach (var grp in semReport.RetakeGroups)
            {
                lines.Add($"{grp.RomanIndex}. {grp.Subject.Name} ({grp.Students.Count} HV):");
                foreach (var (st, gr) in grp.Students)
                {
                    lines.Add($"   - {st.StudentCode} | {st.FullName} ({st.BirthDate}) — KT: {gr.TestAverage?.ToString("0.#") ?? "-"}, Thi: {gr.Exam1?.ToString("0.#") ?? "-"}, TK: {gr.Summary1?.ToString("0.#") ?? "-"}");
                }
            }
            RetakeQuickBox.Text = string.Join(Environment.NewLine, lines);
        }
    }

    private void OnSubjectSelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents) return;
        if (SubjectCombo.SelectedItem is SubjectModule sub)
        {
            _shell.SelectedSubject = sub;
            LoadActiveSubjectIntoGrid();
        }
    }

    private void OnAddSubjectClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("thêm môn học")) return;
        var sc = _shell.SelectedClass;
        if (sc is null) return;

        var activeSem = GetSelectedSemesterFilterTag()
                        ?? _shell.SelectedSubject?.Semester
                        ?? SemesterCatalog.All[0].CanonicalName;

        var newSub = new SubjectModule
        {
            Name = $"Môn học {sc.Subjects.Count + 1}",
            Semester = SemesterCatalog.NormalizeSemester(activeSem),
            Credits = 3,
            TestWeight = _shell.SettingsService.Current.TestWeight,
            ExamWeight = _shell.SettingsService.Current.ExamWeight
        };
        sc.Subjects.Add(newSub);
        _shell.SelectedSubject = newSub;
        _shell.SaveWorkspace();
        ReloadSubjectsAndRows();
    }

    private void OnDeleteSubjectClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa môn học")) return;
        var sc = _shell.SelectedClass;
        var sub = _shell.SelectedSubject;
        if (sc is null || sub is null) return;

        if (MessageBox.Show($"Xóa môn '{sub.Name}' và bảng điểm của môn này?", "Xác nhận", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        sc.Subjects.Remove(sub);
        _shell.SelectedSubject = sc.Subjects.FirstOrDefault();
        _shell.SaveWorkspace();
        ReloadSubjectsAndRows();
    }

    private void OnOpenBulkImportDialogClick(object sender, RoutedEventArgs e)
    {
        OpenBulkImportDialog();
    }

    private void OpenBulkImportDialog(IEnumerable<string>? droppedPaths = null)
    {
        if (!_shell.GuardEditMode("nạp điểm hàng loạt")) return;
        var defaultSem = GetSelectedSemesterFilterTag() ?? _shell.SelectedSubject?.Semester;
        var dlg = new BulkImportGradesDialog(_shell, droppedPaths, defaultSem)
        {
            Owner = Window.GetWindow(this)
        };
        dlg.ShowDialog();
        if (dlg.LatestSummary is not null)
        {
            // Nếu đang lọc một học kỳ khác với học kỳ vừa nạp, tự chuyển bộ lọc sang học kỳ vừa nạp để thấy ngay đủ các môn!
            var currentFilter = GetSelectedSemesterFilterTag();
            if (!string.IsNullOrWhiteSpace(currentFilter) &&
                !string.IsNullOrWhiteSpace(dlg.ImportedSemester) &&
                !SemesterCatalog.AreSameSemester(currentFilter, dlg.ImportedSemester))
            {
                _suppressEvents = true;
                foreach (ComboBoxItem item in GradeSemesterFilterCombo.Items)
                {
                    if (SemesterCatalog.AreSameSemester(item.Tag?.ToString(), dlg.ImportedSemester))
                    {
                        GradeSemesterFilterCombo.SelectedItem = item;
                        break;
                    }
                }
                _suppressEvents = false;
            }
            ReloadSubjectsAndRows();
        }
    }

    private void OnToggleFlagVisibility(object sender, RoutedEventArgs e)
    {
        if (_suppressEvents) return;
        LoadActiveSubjectIntoGrid();
    }

    private void OnMarkStudentDroppedFromCurrentSemesterClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("đổi cờ nghỉ học")) return;
        if (GradesGrid.SelectedItem is not StudentGradeRowViewModel row) return;
        row.IsFlaggedForCurrentSemester = !row.IsFlaggedForCurrentSemester;
        _shell.SaveWorkspace();
    }

    private void OnExportMultiSemesterSummaryClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        var dlg = new ExportSemesterSummaryDialog(_shell.SelectedClass, _shell.SettingsService.Current)
        {
            Owner = Window.GetWindow(this)
        };
        if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.ExportedFilePath))
        {
            _shell.StatusText = $"Đã xuất Bảng tổng hợp kết quả học tập ({dlg.ExportedSemesterCount} kỳ) ra: {dlg.ExportedFilePath}";
            MessageBox.Show(
                $"Đã xuất thành công Bảng tổng hợp kết quả học tập - rèn luyện ({dlg.ExportedSemesterCount} Sheet học kỳ) ra:\n\n{dlg.ExportedFilePath}",
                "Xuất Bảng tổng hợp đa kỳ hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
    }

    private void OnPageDragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
    }

    private void OnPageDrop(object sender, DragEventArgs e)
    {
        if (!_shell.GuardEditMode("kéo thả nạp điểm")) return;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] paths && paths.Length > 0)
        {
            e.Handled = true;
            OpenBulkImportDialog(paths);
        }
    }

    private void OnSubjectMetaChanged(object sender, RoutedEventArgs e)
    {
        if (_suppressEvents || _shell.SelectedSubject is null) return;
        var sub = _shell.SelectedSubject;
        sub.SubjectCode = SubCodeBox.Text.Trim();
        sub.Name = SubNameBox.Text.Trim();
        if (double.TryParse(SubCreditsBox.Text.Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var cr) && cr > 0)
            sub.Credits = cr;

        var hrParts = SubHoursBox.Text.Split('/');
        if (hrParts.Length >= 1 && int.TryParse(hrParts[0].Trim(), out var th)) sub.TotalHours = th;
        if (hrParts.Length >= 2 && int.TryParse(hrParts[1].Trim(), out var lt)) sub.TheoryHours = lt;
        if (hrParts.Length >= 3 && int.TryParse(hrParts[2].Trim(), out var pr)) sub.PracticeHours = pr;

        sub.TeacherName = SubTeacherBox.Text.Trim();
        sub.ExamDate = SubExamDateBox.Text.Trim();
        sub.ExamRoom = SubExamRoomBox.Text.Trim();
        sub.ExcludeFromSummary = ExcludeFromSummaryCheck.IsChecked == true;
        UpdateSubjectFormulaHint(sub);
        _shell.SaveWorkspace();
        SubjectCombo.Items.Refresh();
        RefreshLiveStatsAndSemesterPanel();
    }

    private void UpdateSubjectFormulaHint(SubjectModule sub)
    {
        var excludeTag = sub.ExcludeFromSummary ? " | Không tính TK" : string.Empty;
        var formulaText = $"{SemesterCatalog.GetShortTabName(sub.Semester)} | Công thức: {sub.TestWeight:0.#}*TBKT + {sub.ExamWeight:0.#}*Thi | {sub.Credits} TC ({sub.TotalHours} giờ){excludeTag}";
        SubjectFormulaHint.Text = $"— {formulaText}";
        SubjectFormulaHint.ToolTip = $"{sub.DisplayCodeAndName}\n{formulaText}\nGiảng viên: {(string.IsNullOrWhiteSpace(sub.TeacherName) ? "Chưa nhập" : sub.TeacherName)}";
    }

    private void OnSubjectSemesterChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents || _shell.SelectedSubject is null) return;
        if (SubSemesterCombo.SelectedItem is ComboBoxItem item)
        {
            _shell.SelectedSubject.Semester = item.Content?.ToString() ?? "Học kỳ I (Năm thứ nhất)";
            _shell.SaveWorkspace();
            SubjectCombo.Items.Refresh();
            RefreshLiveStatsAndSemesterPanel();
        }
    }

    private void OnExamModeChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressEvents || _shell.SelectedSubject is null) return;
        _shell.SelectedSubject.ExamMode = (SubjectExamMode)Math.Max(0, SubExamModeCombo.SelectedIndex);
        if (_shell.SelectedSubject.ExamMode is SubjectExamMode.WrittenAndOral or SubjectExamMode.Internship)
            ShowSpecialScoreColsCheck.IsChecked = true;
        UpdateColumnVisibility();
        foreach (var row in _rows) row.Recalc();
        _shell.SaveWorkspace();
    }

    private void OnToggleColumnGroups(object sender, RoutedEventArgs e) => UpdateColumnVisibility();

    private void UpdateColumnVisibility()
    {
        var roomVis = ShowExamRoomColsCheck.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        ColSbd.Visibility = roomVis;
        ColSheets.Visibility = roomVis;
        ColSeal.Visibility = roomVis;
        ColQuestion.Visibility = roomVis;

        var specVis = ShowSpecialScoreColsCheck.IsChecked == true ? Visibility.Visible : Visibility.Collapsed;
        ColWritten.Visibility = specVis;
        ColOral.Visibility = specVis;
        ColSup.Visibility = specVis;
        ColEnt.Visibility = specVis;
    }

    private void OnAutoNumberSbdClick(object sender, RoutedEventArgs e)
    {
        ShowExamRoomColsCheck.IsChecked = true;
        UpdateColumnVisibility();

        int sbd = 1;
        var cfg = _shell.SettingsService.Current;
        foreach (var r in _rows)
        {
            if (r.IsLocked) continue;
            if (!r.IsFlaggedForCurrentSemester &&
                !r.RawStudent.IsWithdrawnOrDropped &&
                (r.RawGrade.TestAverage is null || GradeCalculator.IsEligibleForExam(r.RawGrade, r.RawStudent, cfg.MinEligibleTestAverage, cfg.MaxAllowedAbsencePercent)))
            {
                r.ExamNumber = (sbd++).ToString();
            }
            else
            {
                r.ExamNumber = string.Empty;
            }
        }
        _shell.SaveWorkspace();
    }

    private void OnRecalculateAllClick(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rows)
        {
            if (r.IsLocked) continue;
            r.Recalc();
        }
        _shell.SaveWorkspace();
    }

    private void OnMatchSubjectCatalogClick(object sender, RoutedEventArgs e)
    {
        var sub = _shell.SelectedSubject;
        if (sub is null) return;

        var hit = SubjectCatalogService.MatchFromCatalog(_shell.Workspace.SubjectCatalog, SubNameBox.Text, SubCodeBox.Text);
        if (hit is null)
        {
            MessageBox.Show(
                "Chưa tìm thấy môn phù hợp trong Danh mục Môn học. Bạn có thể vào mục 'Danh mục Môn học' bên trái để nạp danh sách môn chuẩn của trường.",
                "Khớp Danh mục Môn học",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
            return;
        }

        _suppressEvents = true;
        if (!string.IsNullOrWhiteSpace(hit.SubjectCode))
        {
            sub.SubjectCode = hit.SubjectCode;
            SubCodeBox.Text = hit.SubjectCode;
        }
        sub.Name = hit.Name;
        SubNameBox.Text = hit.Name;
        if (hit.Credits > 0)
        {
            sub.Credits = hit.Credits;
            SubCreditsBox.Text = hit.Credits.ToString("0.#", CultureInfo.InvariantCulture);
        }
        sub.ExcludeFromSummary = hit.ExcludeFromSummary;
        ExcludeFromSummaryCheck.IsChecked = hit.ExcludeFromSummary;
        UpdateSubjectFormulaHint(sub);
        _suppressEvents = false;

        _shell.SaveWorkspace();
        SubjectCombo.Items.Refresh();
        RefreshLiveStatsAndSemesterPanel();
        _shell.StatusText = $"Đã khớp môn '{sub.Name}' từ Danh mục ({sub.SubjectCode} • {sub.Credits:0.#} TC).";
    }

    private void OnPasteExamScoresFromClipboardClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("dán điểm thi")) return;
        if (!Clipboard.ContainsText()) return;
        var lines = Clipboard.GetText()
            .Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries);

        int startIdx = GradesGrid.SelectedIndex >= 0 ? GradesGrid.SelectedIndex : 0;
        int count = 0;
        int skippedLocked = 0;
        for (int i = 0; i < lines.Length && startIdx + i < _rows.Count; i++)
        {
            var row = _rows[startIdx + i];
            if (row.IsLocked) { skippedLocked++; continue; }
            var firstCell = lines[i].Split('\t')[0].Trim();
            row.Exam1 = firstCell;
            count++;
        }
        _shell.StatusText = skippedLocked > 0
            ? $"Đã dán {count} điểm thi L1 từ Clipboard (bỏ qua {skippedLocked} dòng đã khóa)."
            : $"Đã dán {count} điểm thi L1 từ Clipboard và tính lại tổng kết môn.";
    }

    private void OnClearSelectedRowGradeClick(object sender, RoutedEventArgs e)
    {
        if (!_shell.GuardEditMode("xóa trắng điểm")) return;
        if (GradesGrid.SelectedItem is StudentGradeRowViewModel row)
        {
            if (row.IsLocked)
            {
                _shell.StatusText = $"🔒 Không thể xóa trắng vì dòng điểm của '{row.FirstName} {row.LastName}' đang bị khóa.";
                return;
            }
            row.ClearAllScores();
            _shell.SaveWorkspace();
        }
    }

    private void OnExportSingleSubjectGradeClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null || _shell.SelectedSubject is null) return;
        var dlg = new SaveFileDialog
        {
            Title = "Xuất Danh sách điểm môn học (Mẫu chuẩn 30 cột)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"BangDiem_{_shell.SelectedSubject.Name}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            ExcelImportService.ExportSubjectGradeListExcel(
                _shell.SelectedClass,
                _shell.SelectedSubject,
                dlg.FileName,
                _shell.SettingsService.Current);
            _shell.StatusText = $"Đã xuất Danh sách điểm môn '{_shell.SelectedSubject.Name}': {dlg.FileName}";
        }
    }

    private void OnExportMultiSubjectsClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null) return;
        if (_shell.SelectedClass.Subjects.Count == 0)
        {
            MessageBox.Show("Lớp hiện tại chưa có môn học nào để xuất.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        var dlg = new ExportMultiSubjectsDialog(
            _shell.SelectedClass,
            _shell.Workspace.CustomTemplates,
            _shell.SettingsService.Current)
        {
            Owner = Window.GetWindow(this)
        };

        if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.ExportedFilePath))
        {
            _shell.StatusText = $"Đã xuất gộp {dlg.ExportedSubjectCount} môn học vào chung 1 file Excel (từng Sheet): {dlg.ExportedFilePath}";
            MessageBox.Show(
                $"Đã xuất thành công danh sách điểm của {dlg.ExportedSubjectCount} môn học vào chung 1 file Excel (mỗi môn 1 Sheet):\n\n{dlg.ExportedFilePath}",
                "Xuất Excel nhiều môn hoàn tất",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }
    }

    private void OnExportFinalGradeExcelClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null || _shell.SelectedSubject is null) return;
        var kind = _shell.SelectedSubject.ExamMode == SubjectExamMode.Internship
            ? BuiltInTemplateKind.DiemTongKetThucTap
            : BuiltInTemplateKind.DiemTongKetMonHoc;

        var dlg = new SaveFileDialog
        {
            Title = "Xuất Điểm tổng kết môn học / mô đun (.xlsx)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = $"DiemTongKet_{_shell.SelectedSubject.Name}_{DateTime.Now:yyyyMMdd}.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            BuiltInReportEngine.ExportToExcel(kind, _shell.SelectedClass, _shell.SelectedSubject, _shell.SelectedSubject.Semester, _shell.SettingsService.Current, dlg.FileName);
            _shell.StatusText = $"Đã xuất bảng điểm tổng kết ra: {dlg.FileName}";
        }
    }

    private void OnPrintGradeSheetClick(object sender, RoutedEventArgs e)
    {
        if (_shell.SelectedClass is null || _shell.SelectedSubject is null) return;
        var kind = _shell.SelectedSubject.ExamMode == SubjectExamMode.Internship
            ? BuiltInTemplateKind.DiemTongKetThucTap
            : BuiltInTemplateKind.DiemTongKetMonHoc;

        var doc = BuiltInReportEngine.BuildDocument(kind, _shell.SelectedClass, _shell.SelectedSubject, _shell.SelectedSubject.Semester, _shell.SettingsService.Current);
        var win = new PrintPreviewWindow(doc) { Owner = Window.GetWindow(this) };
        win.ShowDialog();
    }
}
