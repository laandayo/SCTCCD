using System.Data;
using System.Globalization;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed class StudentSubjectDetailRow
{
    public int Index { get; init; }
    public string SubjectId { get; init; } = string.Empty;
    public string SubjectCode { get; init; } = string.Empty;
    public string SubjectName { get; init; } = string.Empty;
    public string Semester { get; init; } = string.Empty;
    public string SemesterShort { get; init; } = string.Empty;
    public double Credits { get; init; }
    public bool ExcludeFromSummary { get; init; }
    public double? TestAverage { get; init; }
    public double? Exam1 { get; init; }
    public double? Exam2 { get; init; }
    public double? Summary1 { get; init; }
    public double? Summary2 { get; init; }
    public double? EffectiveFinal { get; init; }
    public bool IsLowTestAverage { get; init; }
    public bool NeedsRetake { get; init; }
    public bool HasAnyScore { get; init; }
    public string StatusText { get; init; } = string.Empty;
    public string StatusKind { get; init; } = "Empty"; // Passed | Retake | Excluded | Empty
    public string Note { get; init; } = string.Empty;

    public string CreditsDisplay => Credits.ToString("0.#", CultureInfo.InvariantCulture);
    public string TestAverageDisplay => Fmt(TestAverage);
    public string Exam1Display => Fmt(Exam1);
    public string Exam2Display => Fmt(Exam2);
    public string Summary1Display => Fmt(Summary1);
    public string Summary2Display => Fmt(Summary2);
    public string EffectiveFinalDisplay => Fmt(EffectiveFinal);

    private static string Fmt(double? val)
        => val.HasValue ? val.Value.ToString("0.#", CultureInfo.InvariantCulture) : string.Empty;
}

public sealed class StudentDetailSummary
{
    public SchoolClass SchoolClass { get; init; } = new();
    public StudentProfile Student { get; init; } = new();
    public List<StudentSubjectDetailRow> SubjectRows { get; init; } = [];
    public List<string> AvailableSemesters { get; init; } = [];
    public double? OverallGpa { get; init; }
    public string AcademicRank { get; init; } = string.Empty;
    public double TotalCountedCredits { get; init; }
    public double PassedCountedCredits { get; init; }
    public int TotalSubjectsCount { get; init; }
    public int PassedSubjectsCount { get; init; }
    public int RetakeSubjectsCount { get; init; }
    public int LowTbktCount { get; init; }
    public double PassRatePercent { get; init; }
}

public static class StudentDetailSummaryService
{
    public static StudentDetailSummary BuildSummary(SchoolClass sc, StudentProfile st)
    {
        var orderedSubjects = sc.Subjects
            .OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester))
            .ThenBy(s => s.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var rows = new List<StudentSubjectDetailRow>();
        var semesters = new List<string>();
        double weightedSum = 0;
        double totalCountedCredits = 0;
        double passedCountedCredits = 0;
        bool hasAnyCountedScore = false;
        int passedCount = 0;
        int retakeCount = 0;
        int lowTbktCount = 0;
        int idx = 1;

        foreach (var sub in orderedSubjects)
        {
            if (!string.IsNullOrWhiteSpace(sub.Semester) &&
                !semesters.Any(x => SemesterCatalog.AreSameSemester(x, sub.Semester)))
            {
                semesters.Add(sub.Semester);
            }

            var g = sub.Grades.FirstOrDefault(x =>
                string.Equals(x.StudentCode, st.StudentCode, StringComparison.OrdinalIgnoreCase));

            var effFinal = g?.EffectiveFinalScore;
            var hasAny = g is not null && (g.TestAverage.HasValue || g.Exam1.HasValue || g.Exam2.HasValue || g.Summary1.HasValue || g.Summary2.HasValue);
            bool isLowTbkt = GradeCalculator.IsLowTestAverage(g);
            bool needsRetake = g is not null && GradeCalculator.NeedsRetake(g, st);
            bool isConditional = GradeCalculator.IsConditionalCertificateSubject(sub);
            double cr = sub.Credits > 0 ? sub.Credits : 1.0;

            if (!sub.ExcludeFromSummary && !isConditional)
            {
                totalCountedCredits += cr;
                if (effFinal.HasValue)
                {
                    hasAnyCountedScore = true;
                    weightedSum += effFinal.Value * cr;
                    if (effFinal.Value >= 5.0 - 0.0001 && !needsRetake)
                        passedCountedCredits += cr;
                }
            }

            string statusText;
            string statusKind;
            if (isLowTbkt) lowTbktCount++;

            if (g?.Exempted == true)
            {
                statusText = "Miễn môn";
                statusKind = "Passed";
                passedCount++;
            }
            else if (needsRetake)
            {
                statusText = isLowTbkt ? "Thi lại (TBKT < 5)" : "Thi lại";
                statusKind = "Retake";
                retakeCount++;
            }
            else if (!hasAny)
            {
                statusText = "Chưa có điểm";
                statusKind = "Empty";
            }
            else if (sub.ExcludeFromSummary)
            {
                statusText = effFinal.HasValue && effFinal.Value >= 5.0 - 0.0001
                    ? "Đạt (Không tính TK)"
                    : "Không tính TK";
                statusKind = "Excluded";
            }
            else if (effFinal.HasValue && effFinal.Value >= 5.0 - 0.0001)
            {
                statusText = "Đạt";
                statusKind = "Passed";
                passedCount++;
            }
            else
            {
                statusText = "Đang học";
                statusKind = "Empty";
            }

            rows.Add(new StudentSubjectDetailRow
            {
                Index = idx++,
                SubjectId = sub.Id,
                SubjectCode = sub.SubjectCode,
                SubjectName = sub.Name,
                Semester = sub.Semester,
                SemesterShort = SemesterCatalog.GetShortTabName(sub.Semester),
                Credits = sub.Credits,
                ExcludeFromSummary = sub.ExcludeFromSummary,
                TestAverage = g?.TestAverage,
                Exam1 = g?.Exam1,
                Exam2 = g?.Exam2,
                Summary1 = g?.Summary1,
                Summary2 = g?.Summary2,
                EffectiveFinal = effFinal,
                IsLowTestAverage = isLowTbkt,
                NeedsRetake = needsRetake,
                HasAnyScore = hasAny,
                StatusText = statusText,
                StatusKind = statusKind,
                Note = g?.Note ?? string.Empty
            });
        }

        double? gpa = (hasAnyCountedScore && totalCountedCredits > 0)
            ? Math.Round(weightedSum / totalCountedCredits, 2, MidpointRounding.AwayFromZero)
            : st.OverallGpa;

        double passRate = rows.Count > 0
            ? Math.Round(passedCount * 100.0 / rows.Count, 1, MidpointRounding.AwayFromZero)
            : 0.0;

        return new StudentDetailSummary
        {
            SchoolClass = sc,
            Student = st,
            SubjectRows = rows,
            AvailableSemesters = semesters,
            OverallGpa = gpa,
            AcademicRank = GradeCalculator.ClassifyCourseTotalGpa(gpa),
            TotalCountedCredits = totalCountedCredits,
            PassedCountedCredits = passedCountedCredits,
            TotalSubjectsCount = rows.Count,
            PassedSubjectsCount = passedCount,
            RetakeSubjectsCount = retakeCount,
            LowTbktCount = lowTbktCount,
            PassRatePercent = passRate
        };
    }

    public static GeneratedReportDocument BuildPrintableTranscriptDocument(StudentDetailSummary summary, AppSettings settings)
    {
        var dt = new DataTable();
        string[] cols = ["TT", "Học kỳ", "Mã môn", "Tên môn học / mô đun", "TC", "TBKT", "Thi L1", "Thi L2", "TKM L1", "TKM L2", "Trạng thái"];
        foreach (var c in cols) dt.Columns.Add(c, typeof(string));

        foreach (var r in summary.SubjectRows)
        {
            dt.Rows.Add(
                r.Index.ToString(),
                r.SemesterShort,
                r.SubjectCode,
                r.SubjectName,
                r.CreditsDisplay,
                r.TestAverageDisplay,
                r.Exam1Display,
                r.Exam2Display,
                r.Summary1Display,
                r.Summary2Display,
                r.StatusText);
        }

        var st = summary.Student;
        var sc = summary.SchoolClass;
        var gpaText = summary.OverallGpa.HasValue ? summary.OverallGpa.Value.ToString("0.00", CultureInfo.InvariantCulture) : "—";

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "PHIẾU TỔNG HỢP ĐIỂM & HỒ SƠ HỌC VIÊN",
            SubtitleLines =
            [
                $"Họ và tên: {st.FullName}   |   Mã SV: {st.StudentCode}   |   Ngày sinh: {st.BirthDate}   |   GT: {st.Gender}",
                $"Lớp: {sc.Name}   |   Khóa học: {sc.AcademicYears}",
                $"Điểm TBC Toàn khóa: {gpaText} ({summary.AcademicRank})   |   Tín chỉ tích lũy: {summary.PassedCountedCredits:0.#}/{summary.TotalCountedCredits:0.#} TC   |   Môn đạt: {summary.PassedSubjectsCount}/{summary.TotalSubjectsCount}"
            ],
            Table = dt,
            FooterNotes =
            [
                $"Trạng thái hồ sơ: {st.Status}. Số môn cần thi lại: {summary.RetakeSubjectsCount}. Số môn TBKT < 5: {summary.LowTbktCount}.",
                $"Địa chỉ: {st.PermanentAddress}   |   SĐT: {st.Phone}"
            ],
            SignDateText = $"{settings.ProvinceName}, ngày {DateTime.Now:dd} tháng {DateTime.Now:MM} năm {DateTime.Now:yyyy}",
            Signatures =
            [
                new("NGƯỜI LẬP PHIẾU", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName)
            ],
            IsLandscape = true
        };
    }

    public static void ExportStudentTranscriptExcel(StudentDetailSummary summary, AppSettings settings, string outputPath)
    {
        using var wb = new XLWorkbook();
        var st = summary.Student;
        var sc = summary.SchoolClass;
        var ws = wb.Worksheets.Add(ExcelImportService.MakeUniqueExcelSheetName(wb, st.StudentCode));
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        ws.Cell(1, 1).Value = settings.GoverningBody;
        ws.Range(1, 1, 1, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 1).Value = settings.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Range(2, 1, 2, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(1, 6).Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        ws.Cell(1, 6).Style.Font.Bold = true;
        ws.Range(1, 6, 1, 11).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 6).Value = "Độc lập - Tự do - Hạnh phúc";
        ws.Cell(2, 6).Style.Font.Bold = true;
        ws.Cell(2, 6).Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Range(2, 6, 2, 11).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(4, 1).Value = "PHIẾU TỔNG HỢP ĐIỂM & HỒ SƠ HỌC VIÊN";
        ws.Cell(4, 1).Style.Font.Bold = true;
        ws.Cell(4, 1).Style.Font.FontSize = 14;
        ws.Range(4, 1, 4, 11).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(5, 1).Value = $"Họ và tên: {st.FullName}   |   Mã SV: {st.StudentCode}   |   Ngày sinh: {st.BirthDate}   |   Giới tính: {st.Gender}";
        ws.Cell(5, 1).Style.Font.Bold = true;
        ws.Range(5, 1, 5, 11).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(6, 1).Value = $"Lớp: {sc.Name}   |   Khóa học: {sc.AcademicYears}   |   Tình trạng: {st.Status}";
        ws.Range(6, 1, 6, 11).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        string[] headers = ["TT", "Học kỳ", "Mã môn", "Tên môn học / mô đun", "TC", "TBKT", "Thi L1", "Thi L2", "TKM L1", "TKM L2", "Trạng thái"];
        for (int c = 0; c < headers.Length; c++)
        {
            var cell = ws.Cell(8, c + 1);
            cell.Value = headers[c];
            cell.Style.Font.Bold = true;
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        }
        ws.Row(8).Height = 24;

        int rowIdx = 9;
        foreach (var r in summary.SubjectRows)
        {
            ws.Cell(rowIdx, 1).Value = r.Index;
            ws.Cell(rowIdx, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 2).Value = r.SemesterShort;
            ws.Cell(rowIdx, 3).Value = r.SubjectCode;
            ws.Cell(rowIdx, 4).Value = r.SubjectName;
            ws.Cell(rowIdx, 5).Value = r.Credits;
            ws.Cell(rowIdx, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            SetScoreCell(ws.Cell(rowIdx, 6), r.TestAverage, isLowTbkt: r.IsLowTestAverage);
            SetScoreCell(ws.Cell(rowIdx, 7), r.Exam1);
            SetScoreCell(ws.Cell(rowIdx, 8), r.Exam2);
            SetScoreCell(ws.Cell(rowIdx, 9), r.Summary1, bold: true);
            SetScoreCell(ws.Cell(rowIdx, 10), r.Summary2);

            ws.Cell(rowIdx, 11).Value = r.StatusText;
            if (r.StatusKind == "Retake")
                ws.Cell(rowIdx, 11).Style.Font.FontColor = XLColor.FromHtml("#B91C1C");
            rowIdx++;
        }

        int lastData = Math.Max(8, rowIdx - 1);
        var tbl = ws.Range(8, 1, lastData, 11);
        tbl.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tbl.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        rowIdx++;
        var gpaText = summary.OverallGpa.HasValue ? summary.OverallGpa.Value.ToString("0.00", CultureInfo.InvariantCulture) : "—";
        ws.Cell(rowIdx, 1).Value = $"Tổng kết: TBC = {gpaText} ({summary.AcademicRank}) | Tín chỉ: {summary.PassedCountedCredits:0.#}/{summary.TotalCountedCredits:0.#} TC | Đạt: {summary.PassedSubjectsCount}/{summary.TotalSubjectsCount} môn | Thi lại: {summary.RetakeSubjectsCount} môn.";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;
        ws.Range(rowIdx, 1, rowIdx, 11).Merge();

        ws.Columns().AdjustToContents(8, lastData);
        ws.Column(4).Width = Math.Max(ws.Column(4).Width, 28);
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;

        wb.SaveAs(outputPath);
    }

    private static void SetScoreCell(IXLCell cell, double? val, bool bold = false, bool isLowTbkt = false)
    {
        if (!val.HasValue) return;
        cell.Value = val.Value;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        if (bold) cell.Style.Font.Bold = true;

        if (isLowTbkt)
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FEF08A");
        else
            BuiltInReportEngine.ApplyScoreCellFill(cell, val.Value);
    }
}
