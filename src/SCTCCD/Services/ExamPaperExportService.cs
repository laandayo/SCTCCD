using System.Data;
using System.Globalization;
using System.IO;
using System.Text;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public enum ExamPaperType
{
    Written = 0,     // Viết: DS LÝ THUYẾT + TỔNG KẾT LT
    Practical = 1,   // Thực hành: TỔNG KẾT THỰC HÀNH + DS THI THỰC HÀNH
    English = 2      // Tiếng Anh: DS LÝ THUYẾT + TỔNG KẾT LT + PHIẾU TỔNG HỢP English + DS HS English
}

public sealed class ExamPaperSubjectRequest
{
    public string SubjectCode { get; set; } = string.Empty;
    public string SubjectName { get; set; } = string.Empty;
    public double Credits { get; set; } = 3;
    public string Semester { get; set; } = string.Empty;
    public ExamPaperType ExamType { get; set; } = ExamPaperType.Written;
    public string ExamDate { get; set; } = string.Empty;
    public string ExamRoom { get; set; } = string.Empty;
    public bool RetakeOnly { get; set; }
}

public static class ExamPaperExportService
{
    public const string SheetDsLyThuyet = "DS LÝ THUYẾT";
    public const string SheetTongKetLt = "TỔNG KẾT LT";
    public const string SheetTongKetThucHanh = "TỔNG KẾT THỰC HÀNH";
    public const string SheetDsThiThucHanh = "DS THI THỰC HÀNH";
    public const string SheetPhieuTongHopEnglish = "PHIẾU TỔNG HỢP English";
    public const string SheetDsHsEnglish = "DS HS English";

    private const string FontFamilyName = "Times New Roman";

    public static IReadOnlyList<ExamPaperType> AllExamTypes { get; } =
    [
        ExamPaperType.Written,
        ExamPaperType.Practical,
        ExamPaperType.English
    ];

    public static string GetExamTypeDisplayName(ExamPaperType type) => type switch
    {
        ExamPaperType.Practical => "Thực hành",
        ExamPaperType.English => "Tiếng Anh",
        _ => "Viết"
    };

    public static ExamPaperType SuggestExamType(string? subjectName)
    {
        if (string.IsNullOrWhiteSpace(subjectName)) return ExamPaperType.Written;
        var norm = subjectName.Trim().ToLowerInvariant();
        if (norm.Contains("tiếng anh") || norm.Contains("anh văn") || norm.Contains("ngoại ngữ") || norm.Contains("english"))
            return ExamPaperType.English;
        if (norm.Contains("thực hành") || norm.Contains("thực tập") || norm.Contains("rèn nghề") || norm.Contains("mô đun th"))
            return ExamPaperType.Practical;
        return ExamPaperType.Written;
    }

    public static IReadOnlyList<string> GetSheetNamesForExamType(ExamPaperType type) => type switch
    {
        ExamPaperType.Written => [SheetDsLyThuyet, SheetTongKetLt],
        ExamPaperType.Practical => [SheetTongKetThucHanh, SheetDsThiThucHanh],
        ExamPaperType.English => [SheetDsLyThuyet, SheetTongKetLt, SheetPhieuTongHopEnglish, SheetDsHsEnglish],
        _ => [SheetDsLyThuyet, SheetTongKetLt]
    };

    public static List<StudentProfile> GetEligibleStudents(SchoolClass sc, string? semester)
    {
        if (sc is null) return [];
        bool filterBySem = !string.IsNullOrWhiteSpace(semester) && SemesterCatalog.GetSemesterNumber(semester) > 0;
        return sc.Students
            .Where(st => !st.IsFlaggedDropped && !st.IsWithdrawnOrDropped &&
                         (!filterBySem || st.IsEnrolledInSemester(semester!)))
            .ToList();
    }

    public static SubjectModule? FindMatchingClassSubject(
        SchoolClass sc,
        string? subjectCode,
        string? subjectName,
        string? semester)
    {
        if (sc is null || sc.Subjects.Count == 0) return null;

        int semNum = SemesterCatalog.GetSemesterNumber(semester);
        IEnumerable<SubjectModule> scope = semNum > 0
            ? sc.Subjects.Where(s => SemesterCatalog.GetSemesterNumber(s.Semester) == semNum)
            : sc.Subjects;

        var hit = FindSubjectInScope(scope, subjectCode, subjectName);
        if (hit is not null || semNum <= 0)
            return hit;

        return FindSubjectInScope(sc.Subjects, subjectCode, subjectName);
    }

    private static SubjectModule? FindSubjectInScope(
        IEnumerable<SubjectModule> subjects,
        string? subjectCode,
        string? subjectName)
    {
        var list = subjects.ToList();
        if (list.Count == 0) return null;

        var code = subjectCode?.Trim();
        if (!string.IsNullOrWhiteSpace(code))
        {
            var byCode = list.FirstOrDefault(s =>
                !string.IsNullOrWhiteSpace(s.SubjectCode) &&
                string.Equals(s.SubjectCode.Trim(), code, StringComparison.OrdinalIgnoreCase));
            if (byCode is not null) return byCode;
        }

        var name = subjectName?.Trim();
        if (!string.IsNullOrWhiteSpace(name))
        {
            var exact = list.FirstOrDefault(s =>
                string.Equals(s.Name.Trim(), name, StringComparison.OrdinalIgnoreCase));
            if (exact is not null) return exact;

            var norm = NormalizeSubjectKey(name);
            if (!string.IsNullOrEmpty(norm))
            {
                var byNorm = list.FirstOrDefault(s => NormalizeSubjectKey(s.Name) == norm);
                if (byNorm is not null) return byNorm;
            }
        }

        return null;
    }

    public static List<StudentProfile> GetRetakeStudentsForSubject(
        SchoolClass sc,
        string? subjectCode,
        string? subjectName,
        string? semester)
    {
        var matched = FindMatchingClassSubject(sc, subjectCode, subjectName, semester);
        if (matched is null) return [];
        return GradeCalculator.BuildRetakeCandidatesForSubject(sc, matched)
            .Select(c => c.Student)
            .ToList();
    }

    public static List<StudentProfile> GetRetakeStudentsForSubject(SchoolClass sc, ExamPaperSubjectRequest req)
        => GetRetakeStudentsForSubject(sc, req.SubjectCode, req.SubjectName, req.Semester);

    public static List<StudentProfile> GetStudentsForExamPaper(SchoolClass sc, ExamPaperSubjectRequest req)
        => req.RetakeOnly
            ? GetRetakeStudentsForSubject(sc, req)
            : GetEligibleStudents(sc, req.Semester);

    private static string NormalizeSubjectKey(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var formD = raw.Trim().ToLowerInvariant().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (var ch in formD)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) == UnicodeCategory.NonSpacingMark)
                continue;
            sb.Append(ch == 'đ' ? 'd' : ch);
        }
        return string.Join(' ', sb.ToString().Normalize(NormalizationForm.FormC)
            .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
    }

    public static void ExportSubjectExamPaperWorkbook(
        SchoolClass sc,
        ExamPaperSubjectRequest req,
        AppSettings settings,
        string outputPath)
    {
        ArgumentNullException.ThrowIfNull(sc);
        ArgumentNullException.ThrowIfNull(req);
        ArgumentNullException.ThrowIfNull(settings);

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);

        var students = GetStudentsForExamPaper(sc, req);
        var semTitle = ResolveOfficialSemesterTitle(req.Semester);
        var sheets = GetSheetNamesForExamType(req.ExamType);

        using var wb = new XLWorkbook();
        wb.Style.Font.FontName = FontFamilyName;
        wb.Style.Font.FontSize = 11;

        foreach (var sheetName in sheets)
        {
            switch (sheetName)
            {
                case SheetDsLyThuyet:
                    WriteDsLyThuyetSheet(wb, sc, req, students, semTitle, settings);
                    break;
                case SheetTongKetLt:
                    WriteTongKetLtSheet(wb, sc, req, students, semTitle, settings);
                    break;
                case SheetTongKetThucHanh:
                    WriteTongKetThucHanhSheet(wb, sc, req, students, semTitle, settings);
                    break;
                case SheetDsThiThucHanh:
                    WriteDsThiThucHanhSheet(wb, sc, req, students, semTitle, settings);
                    break;
                case SheetPhieuTongHopEnglish:
                    WritePhieuTongHopEnglishSheet(wb, sc, req, students, semTitle, settings);
                    break;
                case SheetDsHsEnglish:
                    WriteDsHsEnglishSheet(wb, sc, req, students, semTitle, settings);
                    break;
            }
        }

        wb.SaveAs(outputPath);
    }

    public static IReadOnlyList<string> ExportMultipleExamPaperWorkbooks(
        SchoolClass sc,
        IReadOnlyList<ExamPaperSubjectRequest> requests,
        AppSettings settings,
        string outputDirectory)
    {
        ArgumentNullException.ThrowIfNull(sc);
        ArgumentNullException.ThrowIfNull(requests);
        ArgumentNullException.ThrowIfNull(settings);

        Directory.CreateDirectory(outputDirectory);
        var createdPaths = new List<string>();
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var req in requests)
        {
            var baseName = BuildDefaultFileName(sc, req);
            var stem = Path.GetFileNameWithoutExtension(baseName);
            var fileName = baseName;
            int suffix = 2;
            while (usedNames.Contains(fileName) || File.Exists(Path.Combine(outputDirectory, fileName)))
            {
                fileName = $"{stem}_{suffix++}.xlsx";
            }
            usedNames.Add(fileName);

            var fullPath = Path.Combine(outputDirectory, fileName);
            ExportSubjectExamPaperWorkbook(sc, req, settings, fullPath);
            createdPaths.Add(fullPath);
        }

        return createdPaths;
    }

    public static List<int> GetScheduledSemesterNumbers(CohortWorkspace workspace, string classId)
    {
        return workspace.ExamPaperSchedules
            .Where(x => x.ClassId.Equals(classId, StringComparison.OrdinalIgnoreCase))
            .Select(x => SemesterCatalog.GetSemesterNumber(x.Semester))
            .Where(n => n > 0)
            .Distinct()
            .OrderBy(n => n)
            .ToList();
    }

    public static int ResolveLatestScheduledSemesterNumber(CohortWorkspace workspace, string classId)
    {
        var latest = workspace.ExamPaperSchedules
            .Where(x => x.ClassId.Equals(classId, StringComparison.OrdinalIgnoreCase))
            .OrderByDescending(x => x.AddedOrder)
            .FirstOrDefault();
        return latest is null ? 0 : SemesterCatalog.GetSemesterNumber(latest.Semester);
    }

    public static List<ExamPaperSubjectRequest> BuildRequestsFromSavedSchedule(
        CohortWorkspace workspace,
        SchoolClass sc,
        int? semesterNumberFilter,
        bool retakeOnly)
    {
        var classSchedules = workspace.ExamPaperSchedules
            .Where(x => x.ClassId.Equals(sc.Id, StringComparison.OrdinalIgnoreCase))
            .ToList();
        if (classSchedules.Count == 0) return [];

        int targetSemNum = semesterNumberFilter.HasValue && semesterNumberFilter.Value > 0
            ? semesterNumberFilter.Value
            : ResolveLatestScheduledSemesterNumber(workspace, sc.Id);

        var semItems = classSchedules
            .Where(x => SemesterCatalog.GetSemesterNumber(x.Semester) == targetSemNum)
            .OrderByDescending(x => x.AddedOrder)
            .ToList();
        if (semItems.Count == 0) return [];

        var preferred = semItems.Where(x => x.IsSelected).ToList();
        var chosen = preferred.Count > 0 ? preferred : semItems;

        var requests = new List<ExamPaperSubjectRequest>();
        foreach (var s in chosen)
        {
            var dateText = DateTime.TryParseExact(
                s.ExamDateIso,
                "yyyy-MM-dd",
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out var parsed)
                ? parsed.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                : string.Empty;
            var session = s.ExamSession?.Trim() ?? string.Empty;
            var examDateDisplay = string.Join(" ", new[] { session, dateText }.Where(p => !string.IsNullOrWhiteSpace(p)));
            var examType = Enum.IsDefined(typeof(ExamPaperType), s.ExamType)
                ? (ExamPaperType)s.ExamType
                : SuggestExamType(s.SubjectName);

            var req = new ExamPaperSubjectRequest
            {
                SubjectCode = s.SubjectCode,
                SubjectName = s.SubjectName.Trim(),
                Credits = s.Credits,
                Semester = s.Semester,
                ExamType = examType,
                ExamDate = examDateDisplay,
                ExamRoom = s.ExamRoom.Trim(),
                RetakeOnly = retakeOnly
            };

            if (retakeOnly && GetRetakeStudentsForSubject(sc, req).Count == 0)
                continue;

            requests.Add(req);
        }

        return requests;
    }

    public static IReadOnlyList<string> ExportMultiClassExamPaperWorkbooks(
        CohortWorkspace workspace,
        IReadOnlyList<SchoolClass> selectedClasses,
        int? semesterNumberFilter,
        bool retakeOnly,
        AppSettings settings,
        string outputRootDirectory,
        bool createClassSubfolders = true)
    {
        var pairs = new List<(SchoolClass SchoolClass, int SemesterNumber)>();
        foreach (var sc in selectedClasses)
        {
            if (semesterNumberFilter.HasValue && semesterNumberFilter.Value > 0)
            {
                pairs.Add((sc, semesterNumberFilter.Value));
            }
            else
            {
                var latestSem = ResolveLatestScheduledSemesterNumber(workspace, sc.Id);
                if (latestSem > 0)
                    pairs.Add((sc, latestSem));
            }
        }
        return ExportMultiClassExamPaperWorkbooks(
            workspace, pairs, retakeOnly, settings, outputRootDirectory, createClassSubfolders);
    }

    public static IReadOnlyList<string> ExportMultiClassExamPaperWorkbooks(
        CohortWorkspace workspace,
        IReadOnlyList<(SchoolClass SchoolClass, int SemesterNumber)> selectedClassSemesters,
        bool retakeOnly,
        AppSettings settings,
        string outputRootDirectory,
        bool createClassSubfolders = true)
    {
        ArgumentNullException.ThrowIfNull(workspace);
        ArgumentNullException.ThrowIfNull(selectedClassSemesters);
        ArgumentNullException.ThrowIfNull(settings);

        Directory.CreateDirectory(outputRootDirectory);
        var allCreated = new List<string>();
        var semCountPerClass = selectedClassSemesters
            .GroupBy(p => p.SchoolClass.Id, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.Select(x => x.SemesterNumber).Distinct().Count(), StringComparer.OrdinalIgnoreCase);

        foreach (var (sc, semNum) in selectedClassSemesters)
        {
            var requests = BuildRequestsFromSavedSchedule(workspace, sc, semNum, retakeOnly);
            if (requests.Count == 0) continue;

            string targetDir;
            if (!createClassSubfolders)
            {
                targetDir = outputRootDirectory;
            }
            else if (semCountPerClass.TryGetValue(sc.Id, out var c) && c > 1)
            {
                targetDir = Path.Combine(outputRootDirectory, SanitizeFileNamePart(sc.Name), $"Ky_{semNum}");
            }
            else
            {
                targetDir = Path.Combine(outputRootDirectory, SanitizeFileNamePart(sc.Name));
            }

            var created = ExportMultipleExamPaperWorkbooks(sc, requests, settings, targetDir);
            allCreated.AddRange(created);
        }

        return allCreated;
    }

    public static string BuildDefaultFileName(SchoolClass sc, ExamPaperSubjectRequest req)
    {
        var cls = SanitizeFileNamePart(string.IsNullOrWhiteSpace(sc.ClassCode) ? sc.Name : sc.ClassCode);
        var sub = SanitizeFileNamePart(string.IsNullOrWhiteSpace(req.SubjectName) ? req.SubjectCode : req.SubjectName);
        if (sub.Length > 48) sub = sub[..48].Trim('_');
        var typeTag = req.ExamType switch
        {
            ExamPaperType.Practical => "TH",
            ExamPaperType.English => "EN",
            _ => "LT"
        };
        var prefix = req.RetakeOnly ? "BienBanThiLai" : "BienBanThi";
        return $"{prefix}_{cls}_{sub}_{typeTag}.xlsx";
    }

    public static List<(string SheetName, GeneratedReportDocument Document)> BuildPrintableDocuments(
        SchoolClass sc,
        ExamPaperSubjectRequest req,
        AppSettings settings)
    {
        var students = GetStudentsForExamPaper(sc, req);
        var retakeSuffix = req.RetakeOnly ? " (LẦN 2)" : string.Empty;
        var semTitle = ResolveOfficialSemesterTitle(req.Semester);
        var governing = string.IsNullOrWhiteSpace(settings.GoverningBody) ? "ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ" : settings.GoverningBody.Trim().ToUpperInvariant();
        var school = string.IsNullOrWhiteSpace(settings.SchoolName) ? "TRƯỜNG CAO ĐẲNG KỸ THUẬT C - N NGHIỆP" : settings.SchoolName.Trim().ToUpperInvariant();
        var province = string.IsNullOrWhiteSpace(settings.ProvinceName) ? "Quảng Trị" : settings.ProvinceName.Trim();
        var trainingHead = ResolvePersonName(settings.TrainingHeadName, "Hoàng Bích Thủy");
        var examDateText = req.ExamDate?.Trim() ?? string.Empty;
        var examRoomText = req.ExamRoom?.Trim() ?? string.Empty;
        var signDate = $"{province}, ngày      tháng      năm {DateTime.Now.Year}";

        var result = new List<(string SheetName, GeneratedReportDocument Document)>();
        foreach (var sheetName in GetSheetNamesForExamType(req.ExamType))
        {
            switch (sheetName)
            {
                case SheetDsLyThuyet:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("TT");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Mã số HS, SV");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Ngày sinh");
                    dt.Columns.Add("Số tờ giấy thi");
                    dt.Columns.Add("Ký tên");
                    dt.Columns.Add("Số phách");
                    dt.Columns.Add("Ghi chú");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, i + 1, st.StudentCode, st.FirstName, st.LastName, st.BirthDate, "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        InfoPairs =
                        [
                            ($"Tên MH/MĐ: {req.SubjectName}", semTitle),
                            ($"Lớp: {sc.Name}", $"Khóa học: {sc.AcademicYears}"),
                            ($"Ngày thi KT: {examDateText}", $"Địa điểm: {examRoomText}")
                        ],
                        Table = dt,
                        FooterNotes =
                        [
                            "Ghi chú:",
                            "   Số bài: ….., Số tờ giấy thi: ……",
                            "   Danh sách gồm ….. học sinh",
                            "   Số dự thi là ..… học sinh",
                            "   Số vắng dự thi là…… học sinh"
                        ],
                        Signatures =
                        [
                            new("PHÒNG ĐÀO TẠO", "", trainingHead),
                            new("CÁN BỘ COI THI", "1|2", "")
                        ],
                        IsLandscape = false
                    }));
                    break;
                }
                case SheetTongKetLt:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("TT");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Năm sinh");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Phách");
                    dt.Columns.Add("Điểm thi KT MH/MĐ");
                    dt.Columns.Add("Điểm TB kiểm tra");
                    dt.Columns.Add("Điểm MH/MĐ");
                    dt.Columns.Add("Ghi chú");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, st.FirstName, st.LastName, st.BirthDate, i + 1, "", "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        SubtitleLines =
                        [
                            $"Lớp: {sc.Name}",
                            $"{semTitle} - Khóa học {sc.AcademicYears}",
                            $"Tên môn học/mô đun: {req.SubjectName} - Số tín chỉ: "
                        ],
                        Table = dt,
                        FooterNotes =
                        [
                            "Chú ý:",
                            "- Điểm thi do cán bộ Phòng Đào tạo tổng hợp và ghi vào.",
                            "- Điểm TBĐKT (theo hệ số) và điểm MH/MĐ do giáo viên giảng dạy MH/MĐ đó tổng hợp và ghi vào",
                            "- Điểm MH/MĐ được tính: 0,4*Điểm TBĐKT + 0,6*Điểm thi kết thúc MH/MĐ"
                        ],
                        Signatures =
                        [
                            new("NGƯỜI LẬP", "(Ký, ghi rõ họ tên)", ""),
                            new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", ""),
                            new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", ""),
                            new("GV GIẢNG DẠY", "(Ký, ghi rõ họ tên)", "")
                        ],
                        IsLandscape = false
                    }));
                    break;
                }
                case SheetTongKetThucHanh:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("TT");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Năm sinh");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Điểm thi KT MH/MĐ");
                    dt.Columns.Add("Điểm TB điểm KT");
                    dt.Columns.Add("Điểm MĐ/MH");
                    dt.Columns.Add("Ghi chú");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, st.FirstName, st.LastName, st.BirthDate, i + 1, "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        SubtitleLines =
                        [
                            $"Lớp: {sc.Name}",
                            $"{semTitle} - Khóa học {sc.AcademicYears}",
                            $"Tên môn học/mô đun: {req.SubjectName} - Số tín chỉ: "
                        ],
                        Table = dt,
                        FooterNotes =
                        [
                            "Chú ý:",
                            "- Điểm thi do cán bộ Phòng Đào tạo tổng hợp và ghi vào.",
                            "- Điểm TBĐKT (theo hệ số) và Điểm MH/MĐ do giáo viên giảng dạy MH/MĐ đó tổng hợp và ghi vào",
                            "- Điểm MH/MĐ được tính: 0,4*Điểm TBĐKT + 0,6*Điểm thi kết thúc MH/MĐ"
                        ],
                        Signatures =
                        [
                            new("NGƯỜI LẬP", "(Ký, ghi rõ họ tên)", ""),
                            new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", ""),
                            new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", ""),
                            new("GV GIẢNG DẠY", "(Ký, ghi rõ họ tên)", "")
                        ],
                        IsLandscape = false
                    }));
                    break;
                }
                case SheetDsThiThucHanh:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("TT");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Mã số HS, SV");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Ngày sinh");
                    dt.Columns.Add("Đề số");
                    dt.Columns.Add("Ký tên");
                    dt.Columns.Add("Điểm (Số)");
                    dt.Columns.Add("Điểm (Chữ)");
                    dt.Columns.Add("Ghi chú");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, i + 1, st.StudentCode, st.FirstName, st.LastName, st.BirthDate, "", "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        InfoPairs =
                        [
                            ($"Tên MH/MĐ: {req.SubjectName}", semTitle),
                            ($"Lớp: {sc.Name}", $"Khóa học: {sc.AcademicYears}"),
                            ($"Ngày thi KT: {examDateText}", $"Địa điểm: {examRoomText}")
                        ],
                        Table = dt,
                        FooterNotes =
                        [
                            "   Ghi chú:   Danh sách gồm ….. học sinh",
                            "                    Số dự thi là ..… học sinh",
                            "                    Số vắng dự thi là…… học sinh"
                        ],
                        SignDateText = signDate,
                        Signatures =
                        [
                            new("Cán bộ coi thi thứ 1", "", ""),
                            new("Cán bộ coi thi thứ 2", "", "")
                        ],
                        SecondarySignatureRow = ["Cán bộ chấm thi thứ 1", "Cán bộ chấm thi thứ 2"],
                        RightAlignedFinalSignature = "TRƯỞNG KHOA",
                        IsLandscape = false
                    }));
                    break;
                }
                case SheetPhieuTongHopEnglish:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("STT");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Mã số HS,SV");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Ngày sinh");
                    dt.Columns.Add("Viết");
                    dt.Columns.Add("Vấn đáp");
                    dt.Columns.Add("Tổng");
                    dt.Columns.Add("Ghi chú");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, i + 1, st.StudentCode, st.FirstName, st.LastName, st.BirthDate, "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "PHIẾU TỔNG HỢP ĐIỂM THI" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        SubtitleLines =
                        [
                            $"MÔN {req.SubjectName.ToUpperInvariant()}",
                            $"Lớp: {sc.Name}",
                            $"{semTitle} (Khóa học {sc.AcademicYears})"
                        ],
                        Table = dt,
                        FooterNotes = [$"Tổng số: {students.Count} học sinh"],
                        SignDateText = signDate,
                        Signatures =
                        [
                            new("TRƯỞNG KHOA", "", ""),
                            new("GIÁM KHẢO 1", "", ""),
                            new("GIÁM KHẢO 2", "", "")
                        ],
                        IsLandscape = false
                    }));
                    break;
                }
                case SheetDsHsEnglish:
                {
                    var dt = new DataTable();
                    dt.Columns.Add("TT");
                    dt.Columns.Add("SBD");
                    dt.Columns.Add("Mã số HS,SV");
                    dt.Columns.Add("Họ đệm");
                    dt.Columns.Add("Tên");
                    dt.Columns.Add("Ngày sinh");
                    dt.Columns.Add("Đề số");
                    dt.Columns.Add("Ký tên");
                    dt.Columns.Add("Điểm (Số)");
                    dt.Columns.Add("Điểm (Chữ)");
                    for (int i = 0; i < students.Count; i++)
                    {
                        var st = students[i];
                        dt.Rows.Add(i + 1, i + 1, st.StudentCode, st.FirstName, st.LastName, st.BirthDate, "", "", "", "");
                    }

                    result.Add((sheetName, new GeneratedReportDocument
                    {
                        GoverningBody = governing,
                        SchoolName = school,
                        ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN" + retakeSuffix,
                        ExamPaperSheetKind = sheetName,
                        InfoPairs =
                        [
                            ($"Tên MH/MĐ: {req.SubjectName} (phần Vấn đáp)", semTitle),
                            ($"Lớp: {sc.Name}", $"Khóa học: {sc.AcademicYears}"),
                            ($"Ngày thi KT: {examDateText}", $"Địa điểm: {examRoomText}")
                        ],
                        Table = dt,
                        FooterNotes =
                        [
                            "   Ghi chú:   Danh sách gồm ….. học sinh",
                            "                    Số dự thi là ..… học sinh",
                            "                    Số vắng dự thi là…… học sinh"
                        ],
                        SignDateText = signDate,
                        Signatures =
                        [
                            new("Cán bộ coi thi thứ 1", "", ""),
                            new("Cán bộ coi thi thứ 2", "", "")
                        ],
                        SecondarySignatureRow = ["Cán bộ chấm thi thứ 1", "Cán bộ chấm thi thứ 2"],
                        RightAlignedFinalSignature = "TRƯỞNG KHOA",
                        IsLandscape = false
                    }));
                    break;
                }
            }
        }

        return result;
    }

    // =========================================================================
    // 1. SHEET: DS LÝ THUYẾT (10 cột A..J)
    // =========================================================================
    private static void WriteDsLyThuyetSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetDsLyThuyet);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 10, 5, settings);

        ws.Range(3, 1, 3, 10).Merge().Value = req.RetakeOnly ? "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)" : "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN";
        StyleTitleRow(ws.Range(3, 1, 3, 10), 13.5);
        ws.Row(3).Height = 26;

        ws.Range(4, 2, 4, 6).Merge().Value = $"Tên MH/MĐ: {req.SubjectName}";
        ws.Range(4, 7, 4, 10).Merge().Value = semTitle;
        ws.Range(5, 2, 5, 6).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(5, 7, 5, 10).Merge().Value = $"Khóa học: {sc.AcademicYears}";
        ws.Range(6, 2, 6, 6).Merge().Value = $"Ngày thi KT: {req.ExamDate?.Trim() ?? string.Empty}";
        ws.Range(6, 7, 6, 10).Merge().Value = $"Địa điểm: {req.ExamRoom?.Trim() ?? string.Empty}";
        StyleInfoRows(ws, 4, 6, 10);

        // Header bảng (dòng 8..9)
        ws.Range(8, 1, 9, 1).Merge().Value = "TT";
        ws.Range(8, 2, 9, 2).Merge().Value = "SBD";
        ws.Range(8, 3, 9, 3).Merge().Value = "Mã số HS, SV";
        ws.Range(8, 4, 9, 5).Merge().Value = "Họ và tên";
        ws.Range(8, 6, 9, 6).Merge().Value = "Ngày sinh";
        ws.Range(8, 7, 9, 7).Merge().Value = "Số tờ giấy thi";
        ws.Range(8, 8, 9, 8).Merge().Value = "Ký tên";
        ws.Range(8, 9, 9, 9).Merge().Value = "Số phách";
        ws.Range(8, 10, 9, 10).Merge().Value = "Ghi chú";
        StyleTableHeader(ws.Range(8, 1, 9, 10));
        ws.Row(8).Height = 20;
        ws.Row(9).Height = 20;

        int r = 10;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = i + 1;
            ws.Cell(r, 3).Value = st.StudentCode;
            ws.Cell(r, 4).Value = st.FirstName;
            ws.Cell(r, 5).Value = st.LastName;
            ws.Cell(r, 6).Value = st.BirthDate;
            // Cột G (Số tờ giấy thi), H (Ký tên), I (Số phách), J (Ghi chú) giữ trống hoàn toàn
            StyleStudentRow(ws, r, 10, nameStartCol: 4, nameEndCol: 5, centerCols: [1, 2, 3, 6]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(8, 1, Math.Max(9, r - 1), 10));

        // Chân trang
        ws.Cell(r, 1).Value = "Ghi chú:";
        ws.Cell(r, 1).Style.Font.Bold = true;
        ws.Cell(r, 1).Style.Font.Italic = true;
        ws.Cell(r + 1, 1).Value = "   Số bài: ….., Số tờ giấy thi: ……";
        ws.Cell(r + 2, 1).Value = "   Danh sách gồm ….. học sinh";
        ws.Cell(r + 3, 1).Value = "   Số dự thi là ..… học sinh";
        ws.Cell(r + 4, 1).Value = "   Số vắng dự thi là…… học sinh";
        for (int nr = r + 1; nr <= r + 4; nr++)
        {
            ws.Range(nr, 1, nr, 10).Merge();
            ws.Cell(nr, 1).Style.Font.FontSize = 11;
            ws.Row(nr).Height = 18;
        }

        int sigRow = r + 5;
        ws.Range(sigRow, 1, sigRow, 4).Merge().Value = "PHÒNG ĐÀO TẠO";
        ws.Range(sigRow, 6, sigRow, 10).Merge().Value = "CÁN BỘ COI THI";
        StyleBoldCenter(ws.Range(sigRow, 1, sigRow, 4));
        StyleBoldCenter(ws.Range(sigRow, 6, sigRow, 10));

        ws.Cell(sigRow + 1, 7).Value = "1";
        ws.Cell(sigRow + 1, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(sigRow + 1, 7).Style.Font.Italic = true;
        ws.Range(sigRow + 1, 8, sigRow + 1, 10).Merge().Value = "2";
        ws.Range(sigRow + 1, 8, sigRow + 1, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(sigRow + 1, 8, sigRow + 1, 10).Style.Font.Italic = true;

        ws.Range(sigRow + 4, 1, sigRow + 4, 4).Merge().Value = ResolvePersonName(settings.TrainingHeadName, "Hoàng Bích Thủy");
        StyleBoldCenter(ws.Range(sigRow + 4, 1, sigRow + 4, 4));

        SetColumnWidths(ws, [4.5, 5.5, 13.5, 18.0, 9.5, 11.5, 9.5, 10.5, 8.5, 9.5]);
    }

    // =========================================================================
    // 2. SHEET: TỔNG KẾT LT (10 cột A..J)
    // =========================================================================
    private static void WriteTongKetLtSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetTongKetLt);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 10, 5, settings);

        ws.Range(4, 1, 4, 10).Merge().Value = req.RetakeOnly ? "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN (LẦN 2)" : "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN";
        StyleTitleRow(ws.Range(4, 1, 4, 10), 14);
        ws.Row(4).Height = 25;

        ws.Range(5, 1, 5, 10).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(6, 1, 6, 10).Merge().Value = $"{semTitle} - Khóa học {sc.AcademicYears}";
        ws.Range(7, 1, 7, 10).Merge().Value = $"Tên môn học/mô đun: {req.SubjectName} - Số tín chỉ: ";
        StyleCenteredSubtitle(ws.Range(5, 1, 5, 10), bold: true);
        StyleCenteredSubtitle(ws.Range(6, 1, 6, 10), italic: true);
        StyleCenteredSubtitle(ws.Range(7, 1, 7, 10), bold: true);

        // Header bảng (dòng 9)
        ws.Cell(9, 1).Value = "TT";
        ws.Range(9, 2, 9, 3).Merge().Value = "Họ và tên";
        ws.Cell(9, 4).Value = "Năm sinh";
        ws.Cell(9, 5).Value = "SBD";
        ws.Cell(9, 6).Value = "Phách";
        ws.Cell(9, 7).Value = "Điểm thi kết thúc MH/MĐ";
        ws.Cell(9, 8).Value = "Điểm trung bình kiểm tra";
        ws.Cell(9, 9).Value = "Điểm môn học/Mô đun";
        ws.Cell(9, 10).Value = "Ghi chú";
        StyleTableHeader(ws.Range(9, 1, 9, 10));
        ws.Row(9).Height = 40;

        int r = 10;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = st.FirstName;
            ws.Cell(r, 3).Value = st.LastName;
            ws.Cell(r, 4).Value = st.BirthDate;
            ws.Cell(r, 5).Value = i + 1;
            // Cột F (Phách), G..J (các cột điểm & Ghi chú) để trống hoàn toàn
            StyleStudentRow(ws, r, 10, nameStartCol: 2, nameEndCol: 3, centerCols: [1, 4, 5]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(9, 1, Math.Max(9, r - 1), 10));

        // Chú ý + chữ ký 4 cột
        ws.Cell(r, 1).Value = "Chú ý:";
        ws.Cell(r, 1).Style.Font.Bold = true;
        ws.Cell(r, 1).Style.Font.Italic = true;
        ws.Range(r + 1, 1, r + 1, 10).Merge().Value = "- Điểm thi do cán bộ Phòng Đào tạo tổng hợp và ghi vào.";
        ws.Range(r + 2, 1, r + 2, 10).Merge().Value = "- Điểm TBĐKT (theo hệ số) và điểm MH/MĐ do giáo viên giảng dạy MH/ MĐ đó tổng hợp và ghi vào";
        ws.Range(r + 3, 1, r + 3, 10).Merge().Value = "- Điểm MH/MĐ được tính: 0,4*Điểm TBĐKT + 0,6*Điểm thi kết thúc MH/MĐ";
        for (int nr = r + 1; nr <= r + 3; nr++)
        {
            ws.Cell(nr, 1).Style.Font.FontSize = 10.5;
            ws.Cell(nr, 1).Style.Font.Italic = true;
            ws.Row(nr).Height = 17;
        }

        int sigRow = r + 4;
        ws.Range(sigRow, 1, sigRow, 2).Merge().Value = "NGƯỜI LẬP";
        ws.Range(sigRow, 3, sigRow, 4).Merge().Value = "PHÒNG ĐÀO TẠO";
        ws.Range(sigRow, 5, sigRow, 7).Merge().Value = "TRƯỞNG KHOA";
        ws.Range(sigRow, 8, sigRow, 10).Merge().Value = "GV GIẢNG DẠY";
        StyleBoldCenter(ws.Range(sigRow, 1, sigRow, 10));

        ws.Range(sigRow + 1, 1, sigRow + 1, 2).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 3, sigRow + 1, 4).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 5, sigRow + 1, 7).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 8, sigRow + 1, 10).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 1, sigRow + 1, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(sigRow + 1, 1, sigRow + 1, 10).Style.Font.Italic = true;
        ws.Range(sigRow + 1, 1, sigRow + 1, 10).Style.Font.FontSize = 10;

        SetColumnWidths(ws, [4.5, 19.0, 9.5, 11.5, 6.5, 7.5, 10.5, 10.5, 10.5, 10.0]);
    }

    // =========================================================================
    // 3. SHEET: TỔNG KẾT THỰC HÀNH (9 cột A..I - KHÔNG CÓ CỘT PHÁCH)
    // =========================================================================
    private static void WriteTongKetThucHanhSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetTongKetThucHanh);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 9, 5, settings);

        ws.Range(3, 1, 3, 9).Merge().Value = req.RetakeOnly ? "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN (LẦN 2)" : "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN";
        StyleTitleRow(ws.Range(3, 1, 3, 9), 14);
        ws.Row(3).Height = 25;

        ws.Range(4, 1, 4, 9).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(5, 1, 5, 9).Merge().Value = $"{semTitle} - Khóa học {sc.AcademicYears}";
        ws.Range(6, 1, 6, 9).Merge().Value = $"Tên môn học/mô đun: {req.SubjectName} - Số tín chỉ: ";
        StyleCenteredSubtitle(ws.Range(4, 1, 4, 9), bold: true);
        StyleCenteredSubtitle(ws.Range(5, 1, 5, 9), italic: true);
        StyleCenteredSubtitle(ws.Range(6, 1, 6, 9), bold: true);

        // Header bảng (dòng 7)
        ws.Cell(7, 1).Value = "TT";
        ws.Range(7, 2, 7, 3).Merge().Value = "Họ và tên";
        ws.Cell(7, 4).Value = "Năm sinh";
        ws.Cell(7, 5).Value = "SBD";
        ws.Cell(7, 6).Value = "Điểm thi kết thúc MH/MĐ";
        ws.Cell(7, 7).Value = "Điểm trung bình điểm kiểm tra";
        ws.Cell(7, 8).Value = "Điểm MĐ/MH";
        ws.Cell(7, 9).Value = "Ghi chú";
        StyleTableHeader(ws.Range(7, 1, 7, 9));
        ws.Row(7).Height = 40;

        int r = 8;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = st.FirstName;
            ws.Cell(r, 3).Value = st.LastName;
            ws.Cell(r, 4).Value = st.BirthDate;
            ws.Cell(r, 5).Value = i + 1;
            // Cột F..I (các cột điểm & Ghi chú) để trống hoàn toàn
            StyleStudentRow(ws, r, 9, nameStartCol: 2, nameEndCol: 3, centerCols: [1, 4, 5]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(7, 1, Math.Max(7, r - 1), 9));

        ws.Range(r, 1, r, 2).Merge().Value = "Chú ý:";
        ws.Cell(r, 1).Style.Font.Bold = true;
        ws.Cell(r, 1).Style.Font.Italic = true;
        ws.Range(r + 1, 1, r + 1, 9).Merge().Value = "- Điểm thi do cán bộ Phòng Đào tạo tổng hợp và ghi vào.";
        ws.Range(r + 2, 1, r + 2, 9).Merge().Value = "- Điểm TBĐKT (theo hệ số) và Điểm MH/MĐ do giáo viên giảng dạy MH/ MĐ đó tổng hợp và ghi vào";
        ws.Range(r + 3, 1, r + 3, 9).Merge().Value = "- Điểm MH/MĐ được tính: 0,4*Điểm TBĐKT + 0,6*Điểm thi kết thúc MH/MĐ";
        for (int nr = r + 1; nr <= r + 3; nr++)
        {
            ws.Cell(nr, 1).Style.Font.FontSize = 10.5;
            ws.Cell(nr, 1).Style.Font.Italic = true;
            ws.Row(nr).Height = 17;
        }

        int sigRow = r + 4;
        ws.Range(sigRow, 1, sigRow, 2).Merge().Value = "NGƯỜI LẬP";
        ws.Range(sigRow, 3, sigRow, 4).Merge().Value = "PHÒNG ĐÀO TẠO";
        ws.Range(sigRow, 5, sigRow, 7).Merge().Value = "TRƯỞNG KHOA";
        ws.Range(sigRow, 8, sigRow, 9).Merge().Value = "GV GIẢNG DẠY";
        StyleBoldCenter(ws.Range(sigRow, 1, sigRow, 9));

        ws.Range(sigRow + 1, 1, sigRow + 1, 2).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 3, sigRow + 1, 4).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 5, sigRow + 1, 7).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 8, sigRow + 1, 9).Merge().Value = "(Ký, ghi rõ họ tên)";
        ws.Range(sigRow + 1, 1, sigRow + 1, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(sigRow + 1, 1, sigRow + 1, 9).Style.Font.Italic = true;
        ws.Range(sigRow + 1, 1, sigRow + 1, 9).Style.Font.FontSize = 10;

        SetColumnWidths(ws, [4.5, 20.0, 10.0, 12.0, 7.5, 12.0, 12.0, 11.5, 10.5]);
    }

    // =========================================================================
    // 4. SHEET: DS THI THỰC HÀNH (11 cột A..K)
    // =========================================================================
    private static void WriteDsThiThucHanhSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetDsThiThucHanh);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 11, 5, settings);

        ws.Range(3, 1, 3, 11).Merge().Value = req.RetakeOnly ? "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)" : "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN";
        StyleTitleRow(ws.Range(3, 1, 3, 11), 13.5);
        ws.Row(3).Height = 25;

        ws.Range(4, 2, 4, 6).Merge().Value = $"Tên MH/MĐ: {req.SubjectName}";
        ws.Range(4, 7, 4, 11).Merge().Value = semTitle;
        ws.Range(5, 2, 5, 6).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(5, 7, 5, 11).Merge().Value = $"Khóa học: {sc.AcademicYears}";
        ws.Range(6, 2, 6, 6).Merge().Value = $"Ngày thi KT: {req.ExamDate?.Trim() ?? string.Empty}";
        ws.Range(6, 7, 6, 11).Merge().Value = $"Địa điểm: {req.ExamRoom?.Trim() ?? string.Empty}";
        StyleInfoRows(ws, 4, 6, 11);

        // Header bảng 2 dòng (7..8)
        ws.Range(7, 1, 8, 1).Merge().Value = "TT";
        ws.Range(7, 2, 8, 2).Merge().Value = "SBD";
        ws.Range(7, 3, 8, 3).Merge().Value = "Mã số HS, SV";
        ws.Range(7, 4, 8, 5).Merge().Value = "Họ và tên";
        ws.Range(7, 6, 8, 6).Merge().Value = "Ngày sinh";
        ws.Range(7, 7, 8, 7).Merge().Value = "Đề số";
        ws.Range(7, 8, 8, 8).Merge().Value = "Ký tên";
        ws.Range(7, 9, 7, 10).Merge().Value = "Điểm";
        ws.Cell(8, 9).Value = "Số";
        ws.Cell(8, 10).Value = "Chữ";
        ws.Range(7, 11, 8, 11).Merge().Value = "Ghi chú";
        StyleTableHeader(ws.Range(7, 1, 8, 11));
        ws.Row(7).Height = 20;
        ws.Row(8).Height = 20;

        int r = 9;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = i + 1;
            ws.Cell(r, 3).Value = st.StudentCode;
            ws.Cell(r, 4).Value = st.FirstName;
            ws.Cell(r, 5).Value = st.LastName;
            ws.Cell(r, 6).Value = st.BirthDate;
            // Cột G..K (Đề số, Ký tên, Điểm Số, Điểm Chữ, Ghi chú) để trống hoàn toàn
            StyleStudentRow(ws, r, 11, nameStartCol: 4, nameEndCol: 5, centerCols: [1, 2, 3, 6]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(7, 1, Math.Max(8, r - 1), 11));

        WritePracticalOrEnglishFooter(ws, r, 11, settings);
        SetColumnWidths(ws, [4.5, 5.5, 13.0, 17.5, 9.0, 11.0, 7.5, 9.5, 7.0, 9.5, 9.5]);
    }

    // =========================================================================
    // 5. SHEET: PHIẾU TỔNG HỢP English (10 cột A..J)
    // =========================================================================
    private static void WritePhieuTongHopEnglishSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetPhieuTongHopEnglish);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 10, 5, settings);

        ws.Range(4, 1, 4, 10).Merge().Value = req.RetakeOnly ? "PHIẾU TỔNG HỢP ĐIỂM THI (LẦN 2)" : "PHIẾU TỔNG HỢP ĐIỂM THI";
        StyleTitleRow(ws.Range(4, 1, 4, 10), 14);
        ws.Row(4).Height = 24;

        ws.Range(5, 1, 5, 10).Merge().Value = $"MÔN {req.SubjectName.ToUpperInvariant()}";
        StyleTitleRow(ws.Range(5, 1, 5, 10), 12.5);
        ws.Row(5).Height = 20;

        ws.Range(6, 1, 6, 10).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(7, 1, 7, 10).Merge().Value = $"{semTitle} (Khóa học {sc.AcademicYears})";
        StyleCenteredSubtitle(ws.Range(6, 1, 6, 10), bold: true);
        StyleCenteredSubtitle(ws.Range(7, 1, 7, 10), italic: true);

        // Header bảng 2 dòng (9..10)
        ws.Range(9, 1, 10, 1).Merge().Value = "STT";
        ws.Range(9, 2, 10, 2).Merge().Value = "SBD";
        ws.Range(9, 3, 10, 3).Merge().Value = "Mã số HS,SV";
        ws.Range(9, 4, 10, 5).Merge().Value = "Họ và tên";
        ws.Range(9, 6, 10, 6).Merge().Value = "Ngày sinh";
        ws.Range(9, 7, 9, 8).Merge().Value = "Điểm";
        ws.Cell(10, 7).Value = "Viết";
        ws.Cell(10, 8).Value = "Vấn đáp";
        ws.Range(9, 9, 10, 9).Merge().Value = "Tổng";
        ws.Range(9, 10, 10, 10).Merge().Value = "Ghi chú";
        StyleTableHeader(ws.Range(9, 1, 10, 10));
        ws.Row(9).Height = 20;
        ws.Row(10).Height = 20;

        int r = 11;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = i + 1;
            ws.Cell(r, 3).Value = st.StudentCode;
            ws.Cell(r, 4).Value = st.FirstName;
            ws.Cell(r, 5).Value = st.LastName;
            ws.Cell(r, 6).Value = st.BirthDate;
            // Cột G (Viết), H (Vấn đáp), I (Tổng), J (Ghi chú) giữ trống hoàn toàn
            StyleStudentRow(ws, r, 10, nameStartCol: 4, nameEndCol: 5, centerCols: [1, 2, 3, 6]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(9, 1, Math.Max(10, r - 1), 10));

        ws.Range(r, 1, r, 3).Merge().Value = $"Tổng số: {students.Count} học sinh";
        ws.Cell(r, 1).Style.Font.Italic = true;
        ws.Row(r).Height = 20;

        var province = string.IsNullOrWhiteSpace(settings.ProvinceName) ? "Quảng Trị" : settings.ProvinceName.Trim();
        ws.Range(r + 1, 6, r + 1, 10).Merge().Value = $"{province}, ngày ……. tháng ….. năm {DateTime.Now.Year}";
        ws.Range(r + 1, 6, r + 1, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(r + 1, 6, r + 1, 10).Style.Font.Italic = true;

        ws.Range(r + 2, 1, r + 2, 3).Merge().Value = "TRƯỞNG KHOA";
        ws.Range(r + 2, 4, r + 2, 7).Merge().Value = "GIÁM KHẢO 1";
        ws.Range(r + 2, 8, r + 2, 10).Merge().Value = "GIÁM KHẢO 2";
        StyleBoldCenter(ws.Range(r + 2, 1, r + 2, 10));

        SetColumnWidths(ws, [4.5, 5.5, 13.5, 18.5, 9.5, 11.5, 9.0, 10.0, 9.0, 10.5]);
    }

    // =========================================================================
    // 6. SHEET: DS HS English (10 cột A..J - KHÔNG CÓ CỘT K)
    // =========================================================================
    private static void WriteDsHsEnglishSheet(
        XLWorkbook wb, SchoolClass sc, ExamPaperSubjectRequest req,
        List<StudentProfile> students, string semTitle, AppSettings settings)
    {
        var ws = wb.Worksheets.Add(SheetDsHsEnglish);
        ConfigurePortraitA4(ws);

        WriteHeaderQuocHieu(ws, 10, 5, settings);

        ws.Range(3, 1, 3, 10).Merge().Value = req.RetakeOnly ? "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)" : "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN";
        StyleTitleRow(ws.Range(3, 1, 3, 10), 13.5);
        ws.Row(3).Height = 25;

        ws.Range(4, 2, 4, 6).Merge().Value = $"Tên MH/MĐ: {req.SubjectName} (phần Vấn đáp)";
        ws.Range(4, 7, 4, 10).Merge().Value = semTitle;
        ws.Range(5, 2, 5, 6).Merge().Value = $"Lớp: {sc.Name}";
        ws.Range(5, 7, 5, 10).Merge().Value = $"Khóa học: {sc.AcademicYears}";
        ws.Range(6, 2, 6, 6).Merge().Value = $"Ngày thi KT: {req.ExamDate?.Trim() ?? string.Empty}";
        ws.Range(6, 7, 6, 10).Merge().Value = $"Địa điểm: {req.ExamRoom?.Trim() ?? string.Empty}";
        StyleInfoRows(ws, 4, 6, 10);

        // Header bảng 2 dòng (8..9)
        ws.Range(8, 1, 9, 1).Merge().Value = "TT";
        ws.Range(8, 2, 9, 2).Merge().Value = "SBD";
        ws.Range(8, 3, 9, 3).Merge().Value = "Mã số HS,SV";
        ws.Range(8, 4, 9, 5).Merge().Value = "Họ và tên";
        ws.Range(8, 6, 9, 6).Merge().Value = "Ngày sinh";
        ws.Range(8, 7, 9, 7).Merge().Value = "Đề số";
        ws.Range(8, 8, 9, 8).Merge().Value = "Ký tên";
        ws.Range(8, 9, 8, 10).Merge().Value = "Điểm";
        ws.Cell(9, 9).Value = "Số";
        ws.Cell(9, 10).Value = "Chữ";
        StyleTableHeader(ws.Range(8, 1, 9, 10));
        ws.Row(8).Height = 20;
        ws.Row(9).Height = 20;

        int r = 10;
        for (int i = 0; i < students.Count; i++)
        {
            var st = students[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = i + 1;
            ws.Cell(r, 3).Value = st.StudentCode;
            ws.Cell(r, 4).Value = st.FirstName;
            ws.Cell(r, 5).Value = st.LastName;
            ws.Cell(r, 6).Value = st.BirthDate;
            // Cột G..J (Đề số, Ký tên, Điểm Số, Điểm Chữ) để trống hoàn toàn
            StyleStudentRow(ws, r, 10, nameStartCol: 4, nameEndCol: 5, centerCols: [1, 2, 3, 6]);
            r++;
        }

        ApplyThinTableBorders(ws.Range(8, 1, Math.Max(9, r - 1), 10));

        WritePracticalOrEnglishFooter(ws, r, 10, settings);
        SetColumnWidths(ws, [4.5, 5.5, 13.5, 18.0, 9.5, 11.5, 8.0, 10.0, 7.5, 10.5]);
    }

    // =========================================================================
    // HELPERS ĐỊNH DẠNG CHUNG
    // =========================================================================
    private static void WritePracticalOrEnglishFooter(IXLWorksheet ws, int r, int totalCols, AppSettings settings)
    {
        ws.Range(r, 1, r, totalCols).Merge().Value = "   Ghi chú:   Danh sách gồm ….. học sinh";
        ws.Range(r + 1, 1, r + 1, totalCols).Merge().Value = "                    Số dự thi là ..… học sinh";
        ws.Range(r + 2, 1, r + 2, totalCols).Merge().Value = "                    Số vắng dự thi là…… học sinh";
        for (int nr = r; nr <= r + 2; nr++)
        {
            ws.Cell(nr, 1).Style.Font.FontSize = 11;
            ws.Row(nr).Height = 18;
        }

        int cb1Row = r + 3;
        ws.Range(cb1Row, 1, cb1Row, 5).Merge().Value = "Cán bộ coi thi thứ 1";
        ws.Range(cb1Row, 6, cb1Row, totalCols).Merge().Value = "Cán bộ coi thi thứ 2";
        StyleBoldCenter(ws.Range(cb1Row, 1, cb1Row, 5));
        StyleBoldCenter(ws.Range(cb1Row, 6, cb1Row, totalCols));

        int cb2Row = r + 6;
        ws.Range(cb2Row, 1, cb2Row, 5).Merge().Value = "Cán bộ chấm thi thứ 1";
        ws.Range(cb2Row, 6, cb2Row, totalCols).Merge().Value = "Cán bộ chấm thi thứ 2";
        StyleBoldCenter(ws.Range(cb2Row, 1, cb2Row, 5));
        StyleBoldCenter(ws.Range(cb2Row, 6, cb2Row, totalCols));

        var province = string.IsNullOrWhiteSpace(settings.ProvinceName) ? "Quảng Trị" : settings.ProvinceName.Trim();
        int dateRow = r + 9;
        ws.Range(dateRow, 6, dateRow, totalCols).Merge().Value = $"{province}, ngày      tháng      năm {DateTime.Now.Year}";
        ws.Range(dateRow, 6, dateRow, totalCols).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(dateRow, 6, dateRow, totalCols).Style.Font.Italic = true;

        ws.Range(dateRow + 1, 6, dateRow + 1, totalCols).Merge().Value = "TRƯỞNG KHOA";
        StyleBoldCenter(ws.Range(dateRow + 1, 6, dateRow + 1, totalCols));
    }

    private static void WriteHeaderQuocHieu(IXLWorksheet ws, int totalCols, int leftEndCol, AppSettings settings)
    {
        var governing = string.IsNullOrWhiteSpace(settings.GoverningBody) ? "ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ" : settings.GoverningBody.Trim().ToUpperInvariant();
        var school = string.IsNullOrWhiteSpace(settings.SchoolName) ? "TRƯỜNG CAO ĐẲNG KỸ THUẬT C - N NGHIỆP" : settings.SchoolName.Trim().ToUpperInvariant();

        var left1 = ws.Range(1, 1, 1, leftEndCol).Merge();
        left1.Value = governing;
        left1.Style.Font.FontSize = 10;
        left1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var right1 = ws.Range(1, leftEndCol + 1, 1, totalCols).Merge();
        right1.Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        right1.Style.Font.Bold = true;
        right1.Style.Font.FontSize = 10.5;
        right1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var left2 = ws.Range(2, 1, 2, leftEndCol).Merge();
        left2.Value = school;
        left2.Style.Font.Bold = true;
        left2.Style.Font.FontSize = 10;
        left2.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var right2 = ws.Range(2, leftEndCol + 1, 2, totalCols).Merge();
        right2.Value = "Độc lập - Tự do - Hạnh phúc";
        right2.Style.Font.Bold = true;
        right2.Style.Font.Underline = XLFontUnderlineValues.Single;
        right2.Style.Font.FontSize = 10.5;
        right2.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Row(1).Height = 18;
        ws.Row(2).Height = 19;
    }

    private static void StyleTitleRow(IXLRange range, double fontSize)
    {
        range.Style.Font.Bold = true;
        range.Style.Font.FontSize = fontSize;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    private static void StyleCenteredSubtitle(IXLRange range, bool bold = false, bool italic = false)
    {
        range.Style.Font.Bold = bold;
        range.Style.Font.Italic = italic;
        range.Style.Font.FontSize = 11.5;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    private static void StyleInfoRows(IXLWorksheet ws, int startRow, int endRow, int totalCols)
    {
        for (int r = startRow; r <= endRow; r++)
        {
            ws.Row(r).Height = 19;
            ws.Range(r, 2, r, totalCols).Style.Font.FontSize = 11;
            ws.Range(r, 2, r, totalCols).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.Range(r, 2, r, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            ws.Range(r, 7, r, totalCols).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        }
        ws.Range(startRow, 2, startRow, 6).Style.Font.Bold = true;
        ws.Range(startRow, 7, startRow, totalCols).Style.Font.Italic = true;
    }

    private static void StyleTableHeader(IXLRange range)
    {
        range.Style.Font.Bold = true;
        range.Style.Font.FontSize = 10.5;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Alignment.WrapText = true;
    }

    private static void StyleStudentRow(IXLWorksheet ws, int row, int totalCols, int nameStartCol, int nameEndCol, int[] centerCols)
    {
        ws.Row(row).Height = 20;
        var rowRange = ws.Range(row, 1, row, totalCols);
        rowRange.Style.Font.FontSize = 11;
        rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        foreach (var c in centerCols)
            ws.Cell(row, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(row, nameStartCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        ws.Cell(row, nameEndCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

        // Giữ border giữa Họ đệm và Tên dạng ẩn (chỉ giữ border ngang) giống file mẫu hành chính
        if (nameEndCol == nameStartCol + 1)
        {
            ws.Cell(row, nameStartCol).Style.Border.RightBorder = XLBorderStyleValues.None;
            ws.Cell(row, nameEndCol).Style.Border.LeftBorder = XLBorderStyleValues.None;
        }
    }

    private static void ApplyThinTableBorders(IXLRange range)
    {
        range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        range.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        // Làm liền ô Họ đệm + Tên trong từng dòng dữ liệu (không kẻ dọc giữa Họ đệm và Tên)
        int firstRow = range.FirstRow().RowNumber();
        int lastRow = range.LastRow().RowNumber();
        // Dò cột "Họ và tên" ở dòng header đầu tiên của bảng
        var ws = range.Worksheet;
        int colCount = range.ColumnCount();
        int splitCol = -1;
        for (int c = 1; c < colCount; c++)
        {
            var txt = ws.Cell(firstRow, c).GetString();
            if (txt.Contains("Họ và tên", StringComparison.OrdinalIgnoreCase))
            {
                splitCol = c;
                break;
            }
        }
        if (splitCol > 0)
        {
            for (int r = firstRow + 1; r <= lastRow; r++)
            {
                if (ws.Cell(r, splitCol).IsMerged()) continue;
                ws.Cell(r, splitCol).Style.Border.RightBorder = XLBorderStyleValues.None;
                ws.Cell(r, splitCol + 1).Style.Border.LeftBorder = XLBorderStyleValues.None;
            }
        }
    }

    private static void StyleBoldCenter(IXLRange range)
    {
        range.Style.Font.Bold = true;
        range.Style.Font.FontSize = 11;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    private static void ConfigurePortraitA4(IXLWorksheet ws)
    {
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 1);
        ws.PageSetup.Margins.Top = 0.45;
        ws.PageSetup.Margins.Bottom = 0.45;
        ws.PageSetup.Margins.Left = 0.35;
        ws.PageSetup.Margins.Right = 0.35;
        ws.PageSetup.CenterHorizontally = true;
    }

    private static void SetColumnWidths(IXLWorksheet ws, double[] widths)
    {
        for (int i = 0; i < widths.Length; i++)
            ws.Column(i + 1).Width = widths[i];
    }

    private static string ResolveOfficialSemesterTitle(string? rawSemester)
    {
        if (string.IsNullOrWhiteSpace(rawSemester))
            return "Học kì 1 (Năm thứ 1)";
        int num = SemesterCatalog.GetSemesterNumber(rawSemester);
        var opt = SemesterCatalog.All.FirstOrDefault(x => x.Number == num);
        return opt?.OfficialHeaderTitle ?? rawSemester.Trim();
    }

    private static string ResolvePersonName(string? configured, string fallback)
    {
        if (string.IsNullOrWhiteSpace(configured)) return fallback;
        // Bỏ tiền tố học hàm/học vị nếu có để giống chữ ký mẫu ("Hoàng Bích Thủy") hoặc giữ nguyên nếu người dùng tự sửa
        var cleaned = configured.Trim();
        return cleaned;
    }

    private static string FormatCredits(double credits)
        => credits.ToString("0.#", CultureInfo.InvariantCulture);

    private static string SanitizeFileNamePart(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "SCTCCD";
        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(raw.Length);
        foreach (var ch in raw.Trim())
        {
            if (Array.IndexOf(invalid, ch) >= 0 || char.IsWhiteSpace(ch))
                sb.Append('_');
            else
                sb.Append(ch);
        }
        var result = sb.ToString();
        while (result.Contains("__"))
            result = result.Replace("__", "_");
        return result.Trim('_');
    }
}
