using System.Data;
using System.IO;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public enum BuiltInTemplateKind
{
    TrichNgangTrungCap = 0,          // Sheet 1 File 2: Danh sách trích ngang
    TrungTuyenBienCheLop = 1,        // Sheet 2 File 2: Danh sách trúng tuyển biên chế lớp
    XetDieuKienDuThi = 2,            // Sheet 3 File 2: Xét điều kiện dự thi kết thúc MH/MĐ
    DanhSachDuThiViet = 3,           // Sheet 4 File 2: Danh sách dự thi viết (SBD, Số tờ, Phách)
    DanhSachDuThiVanDap = 4,         // Sheet 8 & 9 File 2: Danh sách dự thi vấn đáp / thực hành (Đề số, Điểm số, Điểm chữ)
    PhieuTongHopDiemThi = 5,         // Sheet 7 File 2: Phiếu tổng hợp điểm thi (Viết + Vấn đáp)
    DiemTongKetMonHoc = 6,           // Sheet 5 & 6 File 2: Điểm tổng kết môn học / mô đun (0,4*TBKT + 0,6*Thi)
    DiemTongKetThucTap = 7,          // Sheet 14 File 2: Điểm tổng kết môn Thực tập (GVHD + Doanh nghiệp)
    BangTongHopKetQuaHocKy = 8,      // Sheet 10, 11, 12 File 2: Bảng tổng hợp kết quả học tập - rèn luyện + Thống kê XLHT
    DanhSachThiLaiHocKy = 9,         // Sheet 13 File 2: Danh sách học sinh thi lại theo học kỳ (nhóm I, II, III...)
    BangDiemChiTietFile1 = 10,       // Chuẩn Mẫu 2: Danh sách điểm 30 cột
    HoSoSinhVienFile3 = 11,          // Chuẩn Mẫu 1: Danh sách học viên 51 cột
    BangTongKetToanKhoaTk = 12       // Sheet TK: Bảng tổng hợp kết quả học tập - rèn luyện toàn khóa
}

public sealed record BuiltInTemplateDescriptor(
    BuiltInTemplateKind Kind,
    string Title,
    string Category,
    string Description,
    bool RequiresSubject,
    bool IsLandscape);

public sealed record SignatureBlock(string Title, string Subtitle, string PersonName);

public sealed class GeneratedReportDocument
{
    public string GoverningBody { get; init; } = string.Empty;
    public string SchoolName { get; init; } = string.Empty;
    public string ReportTitle { get; init; } = string.Empty;
    public List<string> SubtitleLines { get; init; } = [];
    public DataTable Table { get; init; } = new();
    public List<string> FooterNotes { get; init; } = [];
    public string SignDateText { get; init; } = string.Empty;
    public List<SignatureBlock> Signatures { get; init; } = [];
    public bool IsLandscape { get; init; }

    // Thuộc tính tùy chọn để bản in A4 "In Biên Bản Thi" trình bày giống hệt file Excel xuất ra
    public string? ExamPaperSheetKind { get; init; }
    public List<(string Left, string Right)> InfoPairs { get; init; } = [];
    public List<string> SecondarySignatureRow { get; init; } = [];
    public string? RightAlignedFinalSignature { get; init; }
}

public static class BuiltInReportEngine
{
    /// <summary>
    /// Màu nền vàng nhạt để đánh dấu học viên bị Flag nghỉ học khi xuất Bảng tổng hợp kỳ (nếu người dùng chọn giữ lại thay vì ẩn).
    /// </summary>
    public static readonly XLColor DroppedStudentHighlightFill = XLColor.FromHtml("#fff263");

    /// <summary>
    /// Màu nền xám nhạt để tô nổi bật các ô điểm có giá trị bằng 0 khi xuất Excel.
    /// </summary>
    public static readonly XLColor ZeroScoreHighlightFill = XLColor.FromHtml("#616161");

    /// <summary>
    /// Màu nền xám nhạt hơn (so với ô 0 điểm) để tô các ô điểm lớn hơn 0 và nhỏ hơn 5 khi xuất Excel.
    /// </summary>
    public static readonly XLColor BelowFiveScoreHighlightFill = XLColor.FromHtml("#BDBDBD");

    public static IReadOnlyList<BuiltInTemplateDescriptor> Catalog { get; } =
    [
        new(BuiltInTemplateKind.TrichNgangTrungCap,
            "1. Danh sách trích ngang học sinh / sinh viên",
            "Hồ sơ & Biên chế lớp",
            "Trích ngang đầy đủ thông tin cá nhân, hộ khẩu, phụ huynh, hồ sơ nộp, đối tượng tốt nghiệp & CBTS (Sheet 1 - File 2).",
            RequiresSubject: false, IsLandscape: true),

        new(BuiltInTemplateKind.TrungTuyenBienCheLop,
            "2. Danh sách học sinh trúng tuyển biên chế lớp",
            "Hồ sơ & Biên chế lớp",
            "Biểu mẫu kèm theo Quyết định biên chế lớp của Hiệu trưởng (Sheet 2 - File 2).",
            RequiresSubject: false, IsLandscape: false),

        new(BuiltInTemplateKind.XetDieuKienDuThi,
            "3. Danh sách kết quả xét điều kiện dự thi kết thúc MH/MĐ",
            "Tổ chức thi & Chấm thi",
            "Tổng hợp điểm ĐKTTX (HS1), ĐKTĐK (HS2), TBKT, % giờ vắng và tự động xét Đủ / Không đủ điều kiện dự thi (Sheet 3 - File 2).",
            RequiresSubject: true, IsLandscape: true),

        new(BuiltInTemplateKind.DanhSachDuThiViet,
            "4. Danh sách học sinh dự thi KT MH/MĐ (Thi Viết / Tự luận)",
            "Tổ chức thi & Chấm thi",
            "Danh sách phòng thi có SBD, Số tờ giấy thi, Ký tên, Số phách & thống kê dự thi/vắng thi (Sheet 4 - File 2).",
            RequiresSubject: true, IsLandscape: false),

        new(BuiltInTemplateKind.DanhSachDuThiVanDap,
            "5. Danh sách học sinh dự thi KT MH/MĐ (Vấn đáp / Thực hành)",
            "Tổ chức thi & Chấm thi",
            "Danh sách thi Vấn đáp / Thực hành có Đề số, Ký tên, Điểm số & tự động đọc Điểm chữ (Sheet 8 & 9 - File 2).",
            RequiresSubject: true, IsLandscape: false),

        new(BuiltInTemplateKind.PhieuTongHopDiemThi,
            "6. Phiếu tổng hợp điểm thi (Viết + Vấn đáp)",
            "Tổ chức thi & Chấm thi",
            "Tổng hợp điểm thành phần Viết + Vấn đáp cho các môn thi kết hợp như Tiếng Anh (Sheet 7 - File 2).",
            RequiresSubject: true, IsLandscape: false),

        new(BuiltInTemplateKind.DiemTongKetMonHoc,
            "7. Điểm tổng kết môn học / mô đun (0,4*TBKT + 0,6*Thi)",
            "Tổng kết môn & Học kỳ",
            "Bảng điểm tổng kết chính thức của môn học/mô đun có đầy đủ chữ ký Người lập, Phòng ĐT, Trưởng khoa, GV (Sheet 5 & 6 - File 2).",
            RequiresSubject: true, IsLandscape: false),

        new(BuiltInTemplateKind.DiemTongKetThucTap,
            "8. Điểm tổng kết môn Thực tập trải nghiệm / Doanh nghiệp",
            "Tổng kết môn & Học kỳ",
            "Tổng hợp Điểm GV hướng dẫn chấm + Điểm Doanh nghiệp chấm -> Điểm tổng kết thực tập (Sheet 14 - File 2).",
            RequiresSubject: true, IsLandscape: false),

        new(BuiltInTemplateKind.BangTongHopKetQuaHocKy,
            "9. Bảng tổng hợp kết quả học tập - rèn luyện (Theo Học kỳ / Toàn khóa)",
            "Tổng kết môn & Học kỳ",
            "Tổng hợp toàn bộ các môn trong học kỳ (KT, Thi L1/L2, Đ.MH L1/L2), tính TBC học tập theo tín chỉ, xếp loại & bảng thống kê tỷ lệ % XS/Giỏi/Khá/TB/Yếu (Sheet 10–12 - File 2).",
            RequiresSubject: false, IsLandscape: true),

        new(BuiltInTemplateKind.DanhSachThiLaiHocKy,
            "10. Danh sách học sinh thi lại theo Học kỳ",
            "Tổng kết môn & Học kỳ",
            "Tự động lọc và gom nhóm theo từng môn học (I, II, III...) các học sinh phải thi lại trong học kỳ (Sheet 13 - File 2).",
            RequiresSubject: false, IsLandscape: false),

        new(BuiltInTemplateKind.BangDiemChiTietFile1,
            "11. Danh sách điểm môn học 30 cột (Mẫu chuẩn BẢNG ĐIỂM MÔN)",
            "Đồng bộ phần mềm trường",
            "Xuất đúng cấu trúc 30 cột (HS 11..14, HS 21..26, TBKT, Thi 1..3, Lần 1..3, Lần học, Đăng ký, Hệ thống) chuẩn mẫu Danh sách điểm môn.",
            RequiresSubject: true, IsLandscape: true),

        new(BuiltInTemplateKind.HoSoSinhVienFile3,
            "12. Danh sách học viên tổng hợp 51 cột (Mẫu chuẩn HỒ SƠ SINH VIÊN)",
            "Đồng bộ phần mềm trường",
            "Xuất toàn bộ 51 trường thông tin Danh sách học viên tương thích 100% với phần mềm trường.",
            RequiresSubject: false, IsLandscape: true),

        new(BuiltInTemplateKind.BangTongKetToanKhoaTk,
            "13. Bảng tổng hợp kết quả học tập - rèn luyện toàn khóa (Sheet TK)",
            "Tổng kết môn & Học kỳ",
            "Tổng hợp điểm toàn bộ các môn của cả khóa (kèm dòng số thứ tự & số tín chỉ từng môn ở dòng 7–8, tách môn điều kiện GDQP/GDTC, tính Điểm TBC TK & Xếp loại HTTK).",
            RequiresSubject: false, IsLandscape: true)
    ];

    public static GeneratedReportDocument BuildDocument(
        BuiltInTemplateKind kind,
        SchoolClass schoolClass,
        SubjectModule? subject,
        string? semester,
        AppSettings settings)
    {
        var now = DateTime.Now;
        var signDate = $"{settings.ProvinceName}, ngày {now:dd} tháng {now:MM} năm {now:yyyy}";
        var activeSubject = subject ?? schoolClass.Subjects.FirstOrDefault();

        return kind switch
        {
            BuiltInTemplateKind.TrichNgangTrungCap => BuildTrichNgang(schoolClass, settings, signDate),
            BuiltInTemplateKind.TrungTuyenBienCheLop => BuildBienCheLop(schoolClass, settings, signDate),
            BuiltInTemplateKind.XetDieuKienDuThi => BuildXetDieuKien(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.DanhSachDuThiViet => BuildDuThiViet(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.DanhSachDuThiVanDap => BuildDuThiVanDap(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.PhieuTongHopDiemThi => BuildPhieuTongHopThi(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.DiemTongKetMonHoc => BuildDiemTongKetMon(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.DiemTongKetThucTap => BuildDiemThucTap(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.BangTongHopKetQuaHocKy => BuildTongHopHocKy(schoolClass, semester, settings, signDate),
            BuiltInTemplateKind.DanhSachThiLaiHocKy => BuildDanhSachThiLai(schoolClass, semester, settings, signDate),
            BuiltInTemplateKind.BangDiemChiTietFile1 => BuildFile1Preview(schoolClass, activeSubject, settings, signDate),
            BuiltInTemplateKind.HoSoSinhVienFile3 => BuildFile3Preview(schoolClass, settings, signDate),
            BuiltInTemplateKind.BangTongKetToanKhoaTk => BuildTongKetToanKhoaPreview(schoolClass, settings, signDate),
            _ => BuildBienCheLop(schoolClass, settings, signDate)
        };
    }

    public static void ExportToExcel(
        BuiltInTemplateKind kind,
        SchoolClass schoolClass,
        SubjectModule? subject,
        string? semester,
        AppSettings settings,
        string outputPath)
    {
        var activeSub = subject ?? schoolClass.Subjects.FirstOrDefault();
        if (kind == BuiltInTemplateKind.BangDiemChiTietFile1 && activeSub is not null)
        {
            ExcelImportService.ExportSubjectGradeListExcel(schoolClass, activeSub, outputPath, settings);
            return;
        }
        if (kind == BuiltInTemplateKind.HoSoSinhVienFile3)
        {
            ExcelImportService.ExportStudentRosterExcel(schoolClass, outputPath);
            return;
        }
        if (kind == BuiltInTemplateKind.BangTongHopKetQuaHocKy)
        {
            using var semWb = new XLWorkbook();
            var tabName = SemesterCatalog.GetShortTabName(semester);
            WriteOfficialSemesterSynthesisSheet(semWb, tabName, schoolClass, semester, settings);
            semWb.SaveAs(outputPath);
            return;
        }
        if (kind == BuiltInTemplateKind.BangTongKetToanKhoaTk)
        {
            using var tkWb = new XLWorkbook();
            WriteCourseTotalTkSheet(tkWb, "TK", schoolClass, schoolClass.Subjects, settings);
            tkWb.SaveAs(outputPath);
            return;
        }

        using var wb = new XLWorkbook();
        var doc = BuildDocument(kind, schoolClass, activeSub, semester, settings);
        WriteReportDocumentToWorksheet(wb, GetShortSheetName(kind), doc);
        wb.SaveAs(outputPath);
    }

    public static void ExportMultiSemesterSynthesisWorkbook(
        SchoolClass schoolClass,
        IReadOnlyList<string> semesters,
        AppSettings settings,
        string outputPath,
        bool includeCourseTotalTkSheet = false,
        bool highlightFlaggedDroppedInsteadOfHiding = false,
        bool includeRetakeExamSheets = false,
        ISet<string>? excludedRetakeKeys = null,
        bool includeCombinedRetakeSummarySheet = false)
    {
        if (semesters.Count == 0 && !includeCourseTotalTkSheet && !includeRetakeExamSheets && !includeCombinedRetakeSummarySheet)
            throw new InvalidOperationException("Vui lòng chọn ít nhất 1 học kỳ, Sheet TK hoặc Danh sách Thi lại để xuất bảng tổng hợp.");

        using var wb = new XLWorkbook();
        foreach (var sem in semesters)
        {
            var shortTab = ExcelImportService.MakeUniqueExcelSheetName(wb, SemesterCatalog.GetShortTabName(sem));
            WriteOfficialSemesterSynthesisSheet(wb, shortTab, schoolClass, sem, settings, highlightFlaggedDroppedInsteadOfHiding);
        }

        var selectedSubjects = semesters.Count > 0
            ? schoolClass.Subjects
                .Where(s => semesters.Any(sem => SemesterCatalog.AreSameSemester(s.Semester, sem)))
                .OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester))
                .ToList()
            : schoolClass.Subjects
                .OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester))
                .ToList();

        if (includeCourseTotalTkSheet)
        {
            var tkTab = ExcelImportService.MakeUniqueExcelSheetName(wb, "TK");
            WriteCourseTotalTkSheet(wb, tkTab, schoolClass, selectedSubjects, settings, highlightFlaggedDroppedInsteadOfHiding);
        }

        if (includeCombinedRetakeSummarySheet)
        {
            var combinedGroups = new List<(SubjectModule Subject, List<StudentProfile> Students)>();
            foreach (var sub in selectedSubjects)
            {
                var students = GradeCalculator.BuildRetakeCandidatesForSubject(schoolClass, sub, excludedRetakeKeys)
                    .Where(c => c.IsIncluded)
                    .Select(c => c.Student)
                    .ToList();
                if (students.Count > 0)
                    combinedGroups.Add((sub, students));
            }
            if (combinedGroups.Count > 0)
            {
                var semTitle = semesters.Count == 1
                    ? SemesterCatalog.GetOfficialHeaderTitle(semesters[0]).ToUpperInvariant()
                    : null;
                WriteCombinedClassRetakeSummarySheet(wb, "TH_ThiLai", schoolClass, combinedGroups, semTitle, settings);
            }
        }

        if (includeRetakeExamSheets)
        {
            foreach (var sub in selectedSubjects)
            {
                var candidates = GradeCalculator.BuildRetakeCandidatesForSubject(schoolClass, sub, excludedRetakeKeys)
                    .Where(c => c.IsIncluded)
                    .Select(c => c.Student)
                    .ToList();
                if (candidates.Count == 0) continue;

                var shortSub = sub.Name.Length > 20 ? sub.Name[..20].Trim() : sub.Name;
                var tabName = ExcelImportService.MakeUniqueExcelSheetName(wb, $"ThiLai_{shortSub}");
                WriteRetakeExamListSheet(wb, tabName, schoolClass, sub, candidates, settings);
            }
        }

        wb.SaveAs(outputPath);
    }

    /// <summary>
    /// Xuất 1 Sheet gộp danh sách học viên thi lại của mọi môn trong kỳ/lớp đúng chuẩn mẫu in Ảnh 2 (5 cột A..E, tiêu đề tự xuống dòng không cắt chữ, môn in đậm nghiêng, đường kẻ ngang chấm mờ).
    /// </summary>
    public static void WriteCombinedClassRetakeSummarySheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        string? semesterLabel = null,
        AppSettings? settings = null)
    {
        var safeName = ExcelImportService.MakeUniqueExcelSheetName(wb, sheetName);
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 12;

        var activeGroups = groups.Where(g => g.Students.Count > 0).ToList();

        string semDisplay;
        if (!string.IsNullOrWhiteSpace(semesterLabel))
        {
            semDisplay = semesterLabel.Trim().ToUpperInvariant();
        }
        else
        {
            var distinctSemNums = activeGroups
                .Select(g => SemesterCatalog.GetSemesterNumber(g.Subject.Semester))
                .Where(n => n > 0)
                .Distinct()
                .ToList();
            if (distinctSemNums.Count == 1)
            {
                var firstSem = activeGroups.First(g => SemesterCatalog.GetSemesterNumber(g.Subject.Semester) == distinctSemNums[0]).Subject.Semester;
                semDisplay = SemesterCatalog.GetOfficialHeaderTitle(firstSem).ToUpperInvariant();
            }
            else
            {
                semDisplay = "TẤT CẢ CÁC KỲ";
            }
        }
        // Làm gọn ngoặc kép lồng nhau kiểu "HỌC KÌ 1 (NĂM THỨ NHẤT)" -> "HỌC KÌ 1 - NĂM THỨ NHẤT"
        semDisplay = semDisplay.Replace("(", "- ").Replace(")", string.Empty).Replace("  ", " ").Trim();

        var rawClassName = sc.Name.Trim();
        string classBase = rawClassName.StartsWith("Lớp ", StringComparison.OrdinalIgnoreCase)
            ? rawClassName.ToUpperInvariant()
            : $"LỚP {rawClassName.ToUpperInvariant()}";

        string classDisplay;
        if (!string.IsNullOrWhiteSpace(sc.CohortLabel) && !rawClassName.Contains(sc.CohortLabel, StringComparison.OrdinalIgnoreCase))
            classDisplay = $"{classBase} ({sc.CohortLabel.ToUpperInvariant()})";
        else
            classDisplay = classBase;

        // Dòng 2: Tiêu đề chính (A2:E2, căn giữa, tự xuống dòng không cắt chữ)
        var titleText = $"DANH SÁCH SINH VIÊN THI LẠI {semDisplay}";
        var titleRange = ws.Range(2, 1, 2, 5);
        titleRange.Merge();
        ws.Cell(2, 1).Value = titleText;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Cell(2, 1).Style.Font.FontSize = 13;
        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        titleRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        titleRange.Style.Alignment.WrapText = true;
        ws.Row(2).Height = titleText.Length > 55 ? 36 : 24;

        // Dòng 3: Tên lớp & Khóa (A3:E3, căn giữa, tự xuống dòng không cắt chữ)
        var classRange = ws.Range(3, 1, 3, 5);
        classRange.Merge();
        ws.Cell(3, 1).Value = classDisplay;
        ws.Cell(3, 1).Style.Font.Bold = true;
        ws.Cell(3, 1).Style.Font.FontSize = 12;
        classRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        classRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        classRange.Style.Alignment.WrapText = true;
        ws.Row(3).Height = classDisplay.Length > 55 ? 34 : 22;

        // Dòng 5+: Nhóm từng môn học theo đúng bố cục Ảnh 2 (A..E)
        int rowIdx = 5;
        foreach (var (sub, students) in activeGroups)
        {
            // Tiêu đề môn: In đậm + nghiêng, VD: "Tiếng Anh (4)"
            var subHeaderRange = ws.Range(rowIdx, 1, rowIdx, 5);
            subHeaderRange.Merge();
            ws.Cell(rowIdx, 1).Value = $"{sub.Name.Trim()} ({sub.Credits:0.#})";
            ws.Cell(rowIdx, 1).Style.Font.Bold = true;
            ws.Cell(rowIdx, 1).Style.Font.Italic = true;
            ws.Cell(rowIdx, 1).Style.Font.FontSize = 12;
            subHeaderRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            subHeaderRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            subHeaderRange.Style.Alignment.WrapText = true;
            subHeaderRange.Style.Border.TopBorder = XLBorderStyleValues.Thin;
            subHeaderRange.Style.Border.BottomBorder = XLBorderStyleValues.Thin;
            subHeaderRange.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
            subHeaderRange.Style.Border.RightBorder = XLBorderStyleValues.Thin;
            ws.Row(rowIdx).Height = 22;
            rowIdx++;

            int tt = 1;
            for (int i = 0; i < students.Count; i++)
            {
                var st = students[i];
                bool isLastInSubject = i == students.Count - 1;

                var cStt = ws.Cell(rowIdx, 1);
                var cFirst = ws.Cell(rowIdx, 2);
                var cLast = ws.Cell(rowIdx, 3);
                var cDob = ws.Cell(rowIdx, 4);
                var cNote = ws.Cell(rowIdx, 5);

                cStt.Value = tt++;
                cStt.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cFirst.Value = st.FirstName;
                cFirst.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cLast.Value = st.LastName;
                cLast.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cDob.Value = st.BirthDate;
                cDob.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cNote.Value = string.Empty;

                var rowRange = ws.Range(rowIdx, 1, rowIdx, 5);
                rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                // Viền dọc mảnh; KHÔNG kẻ giữa Họ đệm (B) và Tên (C) để tên liền mạch như Ảnh 2
                cStt.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
                cStt.Style.Border.RightBorder = XLBorderStyleValues.Thin;
                cFirst.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
                cFirst.Style.Border.RightBorder = XLBorderStyleValues.None;
                cLast.Style.Border.LeftBorder = XLBorderStyleValues.None;
                cLast.Style.Border.RightBorder = XLBorderStyleValues.Thin;
                cDob.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
                cDob.Style.Border.RightBorder = XLBorderStyleValues.Thin;
                cNote.Style.Border.LeftBorder = XLBorderStyleValues.Thin;
                cNote.Style.Border.RightBorder = XLBorderStyleValues.Thin;

                // Viền ngang chấm mờ giữa các dòng HV, nét liền ở dòng cuối môn
                var bottomStyle = isLastInSubject ? XLBorderStyleValues.Thin : XLBorderStyleValues.Dotted;
                rowRange.Style.Border.BottomBorder = bottomStyle;
                if (i == 0)
                    rowRange.Style.Border.TopBorder = XLBorderStyleValues.Thin;

                ws.Row(rowIdx).Height = 21;
                rowIdx++;
            }
        }

        // Khối chữ ký cuối trang đúng mẫu ảnh: KT. TRƯỞNG PHÒNG ĐÀO TẠO / PHÓ TRƯỞNG PHÒNG / Họ tên người ký
        var sigLine1Range = ws.Range(rowIdx, 4, rowIdx, 5);
        sigLine1Range.Merge();
        ws.Cell(rowIdx, 4).Value = "KT. TRƯỞNG PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, 4).Style.Font.Bold = true;
        ws.Cell(rowIdx, 4).Style.Font.FontSize = 12;
        sigLine1Range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine1Range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx).Height = 20;

        var sigLine2Range = ws.Range(rowIdx + 1, 4, rowIdx + 1, 5);
        sigLine2Range.Merge();
        ws.Cell(rowIdx + 1, 4).Value = "PHÓ TRƯỞNG PHÒNG";
        ws.Cell(rowIdx + 1, 4).Style.Font.Bold = true;
        ws.Cell(rowIdx + 1, 4).Style.Font.FontSize = 12;
        sigLine2Range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine2Range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 1).Height = 20;

        // Chừa 3 dòng trống cho chữ ký tay
        ws.Row(rowIdx + 2).Height = 18;
        ws.Row(rowIdx + 3).Height = 18;
        ws.Row(rowIdx + 4).Height = 18;

        var signerName = !string.IsNullOrWhiteSpace(settings?.TrainingHeadName)
            ? settings.TrainingHeadName.Trim()
            : "Hoàng Bích Thủy";
        var sigNameRange = ws.Range(rowIdx + 5, 4, rowIdx + 5, 5);
        sigNameRange.Merge();
        ws.Cell(rowIdx + 5, 4).Value = signerName;
        ws.Cell(rowIdx + 5, 4).Style.Font.Bold = true;
        ws.Cell(rowIdx + 5, 4).Style.Font.FontSize = 12;
        sigNameRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigNameRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 5).Height = 22;

        // Độ rộng 5 cột rộng rãi (~81 ký tự) để tiêu đề không bao giờ bị cắt
        ws.Column(1).Width = 8;
        ws.Column(2).Width = 22;
        ws.Column(3).Width = 13;
        ws.Column(4).Width = 18;
        ws.Column(5).Width = 20;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.Margins.Left = 0.4;
        ws.PageSetup.Margins.Right = 0.4;
        ws.PageSetup.Margins.Top = 0.5;
        ws.PageSetup.Margins.Bottom = 0.5;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static void ExportCombinedClassRetakeSummaryWorkbook(
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        string outputPath,
        string? semesterLabel = null,
        AppSettings? settings = null)
    {
        var activeGroups = groups.Where(g => g.Students.Count > 0).ToList();
        if (activeGroups.Count == 0)
            throw new InvalidOperationException("Không có học viên nào được tích chọn trong Danh sách Thi lại.");

        using var wb = new XLWorkbook();

        // Nhóm theo từng học kỳ (chỉ tạo Sheet cho học kỳ CÓ học viên thi lại, tự động bỏ qua học kỳ trống)
        var bySemester = activeGroups
            .GroupBy(g =>
            {
                int n = SemesterCatalog.GetSemesterNumber(g.Subject.Semester);
                return n > 0 ? $"#{n:D2}" : (string.IsNullOrWhiteSpace(g.Subject.Semester) ? "Khác" : g.Subject.Semester.Trim());
            }, StringComparer.OrdinalIgnoreCase)
            .OrderBy(grp => grp.Key.StartsWith('#') ? 0 : 1)
            .ThenBy(grp => grp.Key, StringComparer.OrdinalIgnoreCase)
            .ToList();

        foreach (var semGroup in bySemester)
        {
            var items = semGroup.ToList();
            var firstSem = items[0].Subject.Semester;
            var tabName = SemesterCatalog.GetShortTabName(firstSem);
            if (string.IsNullOrWhiteSpace(tabName) || tabName.Equals("Toàn khóa", StringComparison.OrdinalIgnoreCase))
                tabName = semGroup.Key.StartsWith('#') ? $"Kỳ {semGroup.Key[1..].TrimStart('0')}" : semGroup.Key;

            var semHeader = !string.IsNullOrWhiteSpace(semesterLabel) && bySemester.Count == 1
                ? semesterLabel
                : (!string.IsNullOrWhiteSpace(firstSem) ? SemesterCatalog.GetOfficialHeaderTitle(firstSem).ToUpperInvariant() : tabName.ToUpperInvariant());

            WriteCombinedClassRetakeSummarySheet(wb, tabName, sc, items, semHeader, settings);
        }

        wb.SaveAs(outputPath);
    }

    public static string ToRomanNumeral(int number)
    {
        if (number <= 0) return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
        (int Value, string Symbol)[] map =
        [
            (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
            (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")
        ];
        var sb = new System.Text.StringBuilder();
        int remaining = number;
        foreach (var (val, sym) in map)
        {
            while (remaining >= val)
            {
                sb.Append(sym);
                remaining -= val;
            }
        }
        return sb.ToString();
    }

    public static string FormatRetakeStudySemesterTag(string? rawSemester)
    {
        int semNum = SemesterCatalog.GetSemesterNumber(rawSemester);
        return semNum switch
        {
            1 => "HK1-NĂM THỨ 1",
            2 => "HK2-NĂM THỨ 1",
            3 => "HK1-NĂM THỨ 2",
            4 => "HK2-NĂM THỨ 2",
            5 => "HK1-NĂM THỨ 3",
            6 => "HK2-NĂM THỨ 3",
            _ => string.IsNullOrWhiteSpace(rawSemester) ? "TẤT CẢ CÁC KỲ" : rawSemester.Trim().ToUpperInvariant()
        };
    }

    private static string ResolveRetakeStudySignerName(AppSettings? settings)
    {
        var raw = settings?.TrainingHeadName?.Trim();
        if (string.IsNullOrWhiteSpace(raw)) return "Hoàng Bích Thủy";
        foreach (var prefix in new[] { "PGS.TS.", "PGS. TS.", "GS.TS.", "GS. TS.", "TS.", "ThS.", "Ths.", "CN.", "KS." })
        {
            if (raw.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                raw = raw[prefix.Length..].Trim();
                break;
            }
        }
        return string.IsNullOrWhiteSpace(raw) ? "Hoàng Bích Thủy" : raw;
    }

    private static string FormatRetakeStudyClassLine(SchoolClass sc)
    {
        var rawClassName = sc.Name.Trim();
        if (!string.IsNullOrWhiteSpace(sc.CohortLabel) && !rawClassName.Contains(sc.CohortLabel, StringComparison.OrdinalIgnoreCase))
            return $"{rawClassName} - {sc.CohortLabel.Trim()}";
        return rawClassName;
    }

    private static List<(string TabName, string SemesterTag, List<(SubjectModule Subject, List<StudentProfile> Students)> Items)> GroupRetakeStudyBySemester(
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups)
    {
        var activeGroups = groups.Where(g => g.Students.Count > 0).ToList();
        var grouped = activeGroups
            .GroupBy(g =>
            {
                int n = SemesterCatalog.GetSemesterNumber(g.Subject.Semester);
                return n > 0 ? $"#{n:D2}" : (string.IsNullOrWhiteSpace(g.Subject.Semester) ? "Khác" : g.Subject.Semester.Trim());
            }, StringComparer.OrdinalIgnoreCase)
            .OrderBy(grp => grp.Key.StartsWith('#') ? 0 : 1)
            .ThenBy(grp => grp.Key, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var result = new List<(string, string, List<(SubjectModule, List<StudentProfile>)>)>();
        foreach (var semGroup in grouped)
        {
            var items = semGroup.ToList();
            var firstSem = items[0].Subject.Semester;
            var tabName = SemesterCatalog.GetShortTabName(firstSem);
            if (string.IsNullOrWhiteSpace(tabName) || tabName.Equals("Toàn khóa", StringComparison.OrdinalIgnoreCase))
                tabName = semGroup.Key.StartsWith('#') ? $"Kỳ {semGroup.Key[1..].TrimStart('0')}" : semGroup.Key;

            var semTag = FormatRetakeStudySemesterTag(firstSem);
            result.Add((tabName, semTag, items));
        }
        return result;
    }

    /// <summary>
    /// Xuất file Excel "DANH SÁCH HỌC SINH HỌC LẠI" theo mẫu 6 cột (TT | Họ và tên | Ngày sinh | ĐTB | Ghi chú),
    /// 1 lớp = 1 file Excel, mỗi học kỳ CÓ học viên = 1 Sheet riêng (Kỳ 1, Kỳ 2, Kỳ 3...).
    /// </summary>
    public static void ExportRetakeStudyListWorkbook(
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        string outputPath,
        AppSettings? settings = null)
    {
        var bySemester = GroupRetakeStudyBySemester(groups);
        if (bySemester.Count == 0)
            throw new InvalidOperationException("Không có học viên nào được tích chọn trong Danh sách Học lại.");

        using var wb = new XLWorkbook();
        foreach (var (tabName, semTag, items) in bySemester)
        {
            WriteRetakeStudyListSheet(wb, tabName, sc, items, semTag, settings);
        }

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);
        wb.SaveAs(outputPath);
    }

    public static void WriteRetakeStudyListSheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        string semesterTag,
        AppSettings? settings = null)
    {
        var safeName = ExcelImportService.MakeUniqueExcelSheetName(wb, sheetName);
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 12;

        // Dòng 1: Tiêu đề
        var titleRange = ws.Range(1, 1, 1, 6);
        titleRange.Merge();
        ws.Cell(1, 1).Value = $"DANH SÁCH HỌC SINH HỌC LẠI  ({semesterTag})";
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 13;
        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        titleRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        titleRange.Style.Alignment.WrapText = true;
        ws.Row(1).Height = 25;

        // Dòng 2: Tên lớp & Khóa
        var classRange = ws.Range(2, 1, 2, 6);
        classRange.Merge();
        ws.Cell(2, 1).Value = FormatRetakeStudyClassLine(sc);
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Cell(2, 1).Style.Font.FontSize = 12;
        classRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        classRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        classRange.Style.Alignment.WrapText = true;
        ws.Row(2).Height = 22;

        // Dòng 3: Header 6 cột (TT | Họ và tên (B:C) | Ngày sinh | ĐTB | Ghi chú)
        ws.Cell(3, 1).Value = "TT";
        ws.Range(3, 2, 3, 3).Merge().Value = "Họ và tên";
        ws.Cell(3, 4).Value = "Ngày sinh";
        ws.Cell(3, 5).Value = "ĐTB";
        ws.Cell(3, 6).Value = "Ghi chú";

        var headerRange = ws.Range(3, 1, 3, 6);
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Font.FontSize = 12;
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Row(3).Height = 22;

        // Dòng 4+: Từng môn học đánh số La Mã (I, II, III...)
        int rowIdx = 4;
        int subjectIndex = 1;
        foreach (var (sub, students) in groups)
        {
            if (students.Count == 0) continue;

            var romanCell = ws.Cell(rowIdx, 1);
            romanCell.Value = ToRomanNumeral(subjectIndex++);
            romanCell.Style.Font.Bold = true;
            romanCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            romanCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

            var subRange = ws.Range(rowIdx, 2, rowIdx, 6);
            subRange.Merge();
            ws.Cell(rowIdx, 2).Value = sub.Name.Trim();
            ws.Cell(rowIdx, 2).Style.Font.Bold = true;
            subRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            subRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            subRange.Style.Alignment.WrapText = true;

            var subRowRange = ws.Range(rowIdx, 1, rowIdx, 6);
            subRowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            subRowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            ws.Row(rowIdx).Height = 22;
            rowIdx++;

            int tt = 1;
            foreach (var st in students)
            {
                var cStt = ws.Cell(rowIdx, 1);
                var cFirst = ws.Cell(rowIdx, 2);
                var cLast = ws.Cell(rowIdx, 3);
                var cDob = ws.Cell(rowIdx, 4);
                var cAvg = ws.Cell(rowIdx, 5);
                var cNote = ws.Cell(rowIdx, 6);

                cStt.Value = tt++;
                cStt.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cFirst.Value = st.FirstName;
                cFirst.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cLast.Value = st.LastName;
                cLast.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                cDob.Value = st.BirthDate;
                cDob.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cAvg.Value = string.Empty;
                cNote.Value = string.Empty;

                var rowRange = ws.Range(rowIdx, 1, rowIdx, 6);
                rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                rowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                rowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                // Bỏ đường kẻ dọc giữa Họ đệm (B) và Tên (C) cho liền mạch
                cFirst.Style.Border.RightBorder = XLBorderStyleValues.None;
                cLast.Style.Border.LeftBorder = XLBorderStyleValues.None;

                ws.Row(rowIdx).Height = 21;
                rowIdx++;
            }
        }

        // Chân trang: KT. TRƯỞNG PHÒNG ĐÀO TẠO / PHÓ TRƯỞNG PHÒNG / 4 dòng trống / Họ tên
        var sigLine1 = ws.Range(rowIdx, 4, rowIdx, 6);
        sigLine1.Merge();
        ws.Cell(rowIdx, 4).Value = "KT. TRƯỞNG PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, 4).Style.Font.Bold = true;
        sigLine1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine1.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx).Height = 20;

        var sigLine2 = ws.Range(rowIdx + 1, 4, rowIdx + 1, 6);
        sigLine2.Merge();
        ws.Cell(rowIdx + 1, 4).Value = "PHÓ TRƯỞNG PHÒNG";
        ws.Cell(rowIdx + 1, 4).Style.Font.Bold = true;
        sigLine2.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine2.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 1).Height = 20;

        for (int b = 2; b <= 5; b++)
            ws.Row(rowIdx + b).Height = 18;

        var sigName = ws.Range(rowIdx + 6, 4, rowIdx + 6, 6);
        sigName.Merge();
        ws.Cell(rowIdx + 6, 4).Value = ResolveRetakeStudySignerName(settings);
        ws.Cell(rowIdx + 6, 4).Style.Font.Bold = true;
        sigName.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigName.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 6).Height = 22;

        ws.Column(1).Width = 6.5;
        ws.Column(2).Width = 22;
        ws.Column(3).Width = 12;
        ws.Column(4).Width = 15;
        ws.Column(5).Width = 10;
        ws.Column(6).Width = 16;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.Margins.Left = 0.4;
        ws.PageSetup.Margins.Right = 0.4;
        ws.PageSetup.Margins.Top = 0.45;
        ws.PageSetup.Margins.Bottom = 0.45;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static List<(string SemesterTab, GeneratedReportDocument Document)> BuildRetakeStudyPrintableDocuments(
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        AppSettings? settings = null)
    {
        var bySemester = GroupRetakeStudyBySemester(groups);
        var signer = ResolveRetakeStudySignerName(settings);
        var classLine = FormatRetakeStudyClassLine(sc);
        var result = new List<(string, GeneratedReportDocument)>();

        foreach (var (tabName, semTag, items) in bySemester)
        {
            var dt = new DataTable();
            dt.Columns.Add("TT");
            dt.Columns.Add("Họ đệm");
            dt.Columns.Add("Tên");
            dt.Columns.Add("Ngày sinh");
            dt.Columns.Add("ĐTB");
            dt.Columns.Add("Ghi chú");

            int subIdx = 1;
            foreach (var (sub, students) in items)
            {
                if (students.Count == 0) continue;
                dt.Rows.Add(ToRomanNumeral(subIdx++), sub.Name.Trim(), string.Empty, string.Empty, string.Empty, string.Empty);
                int tt = 1;
                foreach (var st in students)
                {
                    dt.Rows.Add(tt++, st.FirstName, st.LastName, st.BirthDate, string.Empty, string.Empty);
                }
            }

            result.Add((tabName, new GeneratedReportDocument
            {
                GoverningBody = string.Empty,
                SchoolName = string.Empty,
                ReportTitle = $"DANH SÁCH HỌC SINH HỌC LẠI  ({semTag})",
                SubtitleLines = [classLine],
                Table = dt,
                Signatures =
                [
                    new(string.Empty, string.Empty, string.Empty),
                    new("KT. TRƯỞNG PHÒNG ĐÀO TẠO\nPHÓ TRƯỞNG PHÒNG", string.Empty, signer)
                ],
                IsLandscape = false
            }));
        }

        return result;
    }

    /// <summary>
    /// Xuất gộp nhiều lớp vào chung 1 Sheet duy nhất ("DANH SÁCH HỌC SINH THI LẠI", 6 cột A..F).
    /// Tên mỗi môn có hậu tố "(Kỳ x)" nếu môn thuộc học kỳ xác định; mỗi lớp đánh lại số La Mã từ I.
    /// </summary>
    public static void ExportMultiClassRetakeSingleSheetWorkbook(
        IReadOnlyList<(SchoolClass SchoolClass, List<(SubjectModule Subject, List<StudentProfile> Students)> Groups)> classEntries,
        string outputPath,
        AppSettings? settings = null)
    {
        var activeClasses = classEntries
            .Select(c => (c.SchoolClass, Groups: c.Groups.Where(g => g.Students.Count > 0).ToList()))
            .Where(c => c.Groups.Count > 0)
            .ToList();

        if (activeClasses.Count == 0)
            throw new InvalidOperationException("Không có lớp nào có học viên thi lại được chọn.");

        using var wb = new XLWorkbook();
        WriteMultiClassRetakeSingleSheet(wb, "DS_ThiLai", activeClasses, settings);

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);
        wb.SaveAs(outputPath);
    }

    public static void WriteMultiClassRetakeSingleSheet(
        XLWorkbook wb,
        string sheetName,
        IReadOnlyList<(SchoolClass SchoolClass, List<(SubjectModule Subject, List<StudentProfile> Students)> Groups)> classEntries,
        AppSettings? settings = null)
    {
        var safeName = ExcelImportService.MakeUniqueExcelSheetName(wb, sheetName);
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 12;

        // Dòng 1: Tiêu đề chung
        var titleRange = ws.Range(1, 1, 1, 6);
        titleRange.Merge();
        ws.Cell(1, 1).Value = "DANH SÁCH HỌC SINH THI LẠI";
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 13.5;
        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        titleRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(1).Height = 26;
        ws.Row(2).Height = 12;

        int rowIdx = 3;
        foreach (var (sc, groups) in classEntries)
        {
            var activeGroups = groups.Where(g => g.Students.Count > 0).ToList();
            if (activeGroups.Count == 0) continue;

            // Dòng tên lớp & khóa
            var classRange = ws.Range(rowIdx, 1, rowIdx, 6);
            classRange.Merge();
            ws.Cell(rowIdx, 1).Value = FormatRetakeStudyClassLine(sc);
            ws.Cell(rowIdx, 1).Style.Font.Bold = true;
            ws.Cell(rowIdx, 1).Style.Font.FontSize = 12;
            classRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            classRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            classRange.Style.Alignment.WrapText = true;
            ws.Row(rowIdx).Height = 22;
            rowIdx++;

            // Dòng header 6 cột (TT | Họ và tên (B:C) | Ngày sinh | ĐTB | Ghi chú)
            ws.Cell(rowIdx, 1).Value = "TT";
            ws.Range(rowIdx, 2, rowIdx, 3).Merge().Value = "Họ và tên";
            ws.Cell(rowIdx, 4).Value = "Ngày sinh";
            ws.Cell(rowIdx, 5).Value = "ĐTB";
            ws.Cell(rowIdx, 6).Value = "Ghi chú";

            var headerRange = ws.Range(rowIdx, 1, rowIdx, 6);
            headerRange.Style.Font.Bold = true;
            headerRange.Style.Font.FontSize = 12;
            headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            headerRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            headerRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            ws.Row(rowIdx).Height = 22;
            rowIdx++;

            // Sắp xếp môn theo học kỳ tăng dần, reset số La Mã I cho mỗi lớp
            var orderedGroups = activeGroups
                .OrderBy(g =>
                {
                    int n = SemesterCatalog.GetSemesterNumber(g.Subject.Semester);
                    return n > 0 ? n : 99;
                })
                .ToList();

            int subIdx = 1;
            foreach (var (sub, students) in orderedGroups)
            {
                var romanCell = ws.Cell(rowIdx, 1);
                romanCell.Value = ToRomanNumeral(subIdx++);
                romanCell.Style.Font.Bold = true;
                romanCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                romanCell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                var semShort = SemesterCatalog.GetShortTabName(sub.Semester);
                var subLabel = (!string.IsNullOrWhiteSpace(semShort) && !semShort.Equals("Toàn khóa", StringComparison.OrdinalIgnoreCase))
                    ? $"{sub.Name.Trim()} ({semShort})"
                    : sub.Name.Trim();

                var subRange = ws.Range(rowIdx, 2, rowIdx, 6);
                subRange.Merge();
                ws.Cell(rowIdx, 2).Value = subLabel;
                ws.Cell(rowIdx, 2).Style.Font.Bold = true;
                subRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                subRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                subRange.Style.Alignment.WrapText = true;

                var subRowRange = ws.Range(rowIdx, 1, rowIdx, 6);
                subRowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                subRowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                ws.Row(rowIdx).Height = 22;
                rowIdx++;

                int tt = 1;
                foreach (var st in students)
                {
                    var cStt = ws.Cell(rowIdx, 1);
                    var cFirst = ws.Cell(rowIdx, 2);
                    var cLast = ws.Cell(rowIdx, 3);
                    var cDob = ws.Cell(rowIdx, 4);
                    var cAvg = ws.Cell(rowIdx, 5);
                    var cNote = ws.Cell(rowIdx, 6);

                    cStt.Value = tt++;
                    cStt.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    cFirst.Value = st.FirstName;
                    cFirst.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                    cLast.Value = st.LastName;
                    cLast.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                    cDob.Value = st.BirthDate;
                    cDob.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    cAvg.Value = string.Empty;
                    cNote.Value = string.Empty;

                    var rowRange = ws.Range(rowIdx, 1, rowIdx, 6);
                    rowRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                    rowRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    rowRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                    cFirst.Style.Border.RightBorder = XLBorderStyleValues.None;
                    cLast.Style.Border.LeftBorder = XLBorderStyleValues.None;

                    ws.Row(rowIdx).Height = 21;
                    rowIdx++;
                }
            }
        }

        // Chân trang ký tên cuối cùng (sau tất cả các lớp)
        var sigLine1 = ws.Range(rowIdx, 4, rowIdx, 6);
        sigLine1.Merge();
        ws.Cell(rowIdx, 4).Value = "KT. TRƯỞNG PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, 4).Style.Font.Bold = true;
        sigLine1.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine1.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx).Height = 20;

        var sigLine2 = ws.Range(rowIdx + 1, 4, rowIdx + 1, 6);
        sigLine2.Merge();
        ws.Cell(rowIdx + 1, 4).Value = "PHÓ TRƯỞNG PHÒNG";
        ws.Cell(rowIdx + 1, 4).Style.Font.Bold = true;
        sigLine2.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigLine2.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 1).Height = 20;

        for (int b = 2; b <= 5; b++)
            ws.Row(rowIdx + b).Height = 18;

        var sigName = ws.Range(rowIdx + 6, 4, rowIdx + 6, 6);
        sigName.Merge();
        ws.Cell(rowIdx + 6, 4).Value = ResolveRetakeStudySignerName(settings);
        ws.Cell(rowIdx + 6, 4).Style.Font.Bold = true;
        sigName.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sigName.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(rowIdx + 6).Height = 22;

        ws.Column(1).Width = 6.5;
        ws.Column(2).Width = 22;
        ws.Column(3).Width = 12;
        ws.Column(4).Width = 15;
        ws.Column(5).Width = 10;
        ws.Column(6).Width = 16;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.Margins.Left = 0.4;
        ws.PageSetup.Margins.Right = 0.4;
        ws.PageSetup.Margins.Top = 0.45;
        ws.PageSetup.Margins.Bottom = 0.45;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static GeneratedReportDocument BuildMultiClassRetakePrintableDocument(
        IReadOnlyList<(SchoolClass SchoolClass, List<(SubjectModule Subject, List<StudentProfile> Students)> Groups)> classEntries,
        AppSettings? settings = null)
    {
        var signer = ResolveRetakeStudySignerName(settings);
        var dt = new DataTable();
        dt.Columns.Add("TT");
        dt.Columns.Add("Họ đệm");
        dt.Columns.Add("Tên");
        dt.Columns.Add("Ngày sinh");
        dt.Columns.Add("ĐTB");
        dt.Columns.Add("Ghi chú");

        foreach (var (sc, groups) in classEntries)
        {
            var activeGroups = groups.Where(g => g.Students.Count > 0)
                .OrderBy(g =>
                {
                    int n = SemesterCatalog.GetSemesterNumber(g.Subject.Semester);
                    return n > 0 ? n : 99;
                })
                .ToList();
            if (activeGroups.Count == 0) continue;

            dt.Rows.Add("LỚP", FormatRetakeStudyClassLine(sc), string.Empty, string.Empty, string.Empty, string.Empty);

            int subIdx = 1;
            foreach (var (sub, students) in activeGroups)
            {
                var semShort = SemesterCatalog.GetShortTabName(sub.Semester);
                var subLabel = (!string.IsNullOrWhiteSpace(semShort) && !semShort.Equals("Toàn khóa", StringComparison.OrdinalIgnoreCase))
                    ? $"{sub.Name.Trim()} ({semShort})"
                    : sub.Name.Trim();

                dt.Rows.Add(ToRomanNumeral(subIdx++), subLabel, string.Empty, string.Empty, string.Empty, string.Empty);
                int tt = 1;
                foreach (var st in students)
                {
                    dt.Rows.Add(tt++, st.FirstName, st.LastName, st.BirthDate, string.Empty, string.Empty);
                }
            }
        }

        return new GeneratedReportDocument
        {
            GoverningBody = string.Empty,
            SchoolName = string.Empty,
            ReportTitle = "DANH SÁCH HỌC SINH THI LẠI",
            Table = dt,
            Signatures =
            [
                new(string.Empty, string.Empty, string.Empty),
                new("KT. TRƯỞNG PHÒNG ĐÀO TẠO\nPHÓ TRƯỞNG PHÒNG", string.Empty, signer)
            ],
            IsLandscape = false
        };
    }

    /// <summary>
    /// Xuất Sheet Danh sách học sinh dự thi KT môn học/môđun (LẦN 2) đúng chuẩn biểu mẫu File 1 (10 cột A..J).
    /// </summary>
    public static void WriteRetakeExamListSheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass sc,
        SubjectModule sub,
        IReadOnlyList<StudentProfile> students,
        AppSettings settings,
        string? examDateOverride = null,
        string? examRoomOverride = null)
    {
        var safeName = ExcelImportService.MakeUniqueExcelSheetName(wb, sheetName);
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        // Dòng 1..2: Cơ quan chủ quản & Quốc hiệu
        ws.Cell(1, 1).Value = settings.GoverningBody;
        ws.Range(1, 1, 1, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 1).Value = settings.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Range(2, 1, 2, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(1, 6).Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        ws.Cell(1, 6).Style.Font.Bold = true;
        ws.Range(1, 6, 1, 10).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 6).Value = "Độc lập - Tự do - Hạnh phúc";
        ws.Cell(2, 6).Style.Font.Bold = true;
        ws.Cell(2, 6).Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Range(2, 6, 2, 10).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Dòng 3: Tiêu đề
        ws.Cell(3, 1).Value = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)";
        ws.Cell(3, 1).Style.Font.Bold = true;
        ws.Cell(3, 1).Style.Font.FontSize = 13;
        ws.Range(3, 1, 3, 10).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Row(3).Height = 24;

        // Dòng 4..6: Thông tin môn, lớp, khóa, ngày thi, địa điểm
        var examDateText = !string.IsNullOrWhiteSpace(examDateOverride)
            ? examDateOverride.Trim()
            : (!string.IsNullOrWhiteSpace(sub.ExamDate) ? sub.ExamDate : "…………………………………….");
        var examRoomText = !string.IsNullOrWhiteSpace(examRoomOverride)
            ? examRoomOverride.Trim()
            : sub.ExamRoom;
        var semLabel = string.IsNullOrWhiteSpace(sub.Semester) ? string.Empty : SemesterCatalog.GetOfficialHeaderTitle(sub.Semester);

        ws.Cell(4, 2).Value = $"Tên MH/MĐ:    {sub.Name}";
        ws.Cell(4, 2).Style.Font.Bold = true;
        ws.Range(4, 2, 4, 6).Merge();
        ws.Cell(4, 7).Value = semLabel;
        ws.Range(4, 7, 4, 10).Merge();

        ws.Cell(5, 2).Value = $"Lớp:  {sc.Name}";
        ws.Range(5, 2, 5, 6).Merge();
        ws.Cell(5, 7).Value = $"Khóa học: {sc.AcademicYears}";
        ws.Range(5, 7, 5, 10).Merge();

        ws.Cell(6, 2).Value = $"Ngày thi KT:  {examDateText}";
        ws.Range(6, 2, 6, 6).Merge();
        ws.Cell(6, 7).Value = $"Địa điểm:    {examRoomText}";
        ws.Range(6, 7, 6, 10).Merge();

        // Dòng 8..9: Tiêu đề bảng 10 cột chuẩn File 1
        ws.Cell(8, 1).Value = "TT";
        ws.Range(8, 1, 9, 1).Merge();
        ws.Cell(8, 2).Value = "SBD";
        ws.Range(8, 2, 9, 2).Merge();
        ws.Cell(8, 3).Value = "Mã số HS, SV";
        ws.Range(8, 3, 9, 3).Merge();
        ws.Cell(8, 4).Value = "Họ và tên";
        ws.Range(8, 4, 9, 5).Merge();
        ws.Cell(8, 6).Value = "Ngày sinh";
        ws.Range(8, 6, 9, 6).Merge();
        ws.Cell(8, 7).Value = "Số tờ giấy thi";
        ws.Range(8, 7, 9, 7).Merge();
        ws.Cell(8, 8).Value = "Ký tên";
        ws.Range(8, 8, 9, 8).Merge();
        ws.Cell(8, 9).Value = "Số phách";
        ws.Range(8, 9, 9, 9).Merge();
        ws.Cell(8, 10).Value = "Ghi chú";
        ws.Range(8, 10, 9, 10).Merge();

        var headerRange = ws.Range(8, 1, 9, 10);
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        headerRange.Style.Alignment.WrapText = true;
        ws.Row(8).Height = 20;
        ws.Row(9).Height = 20;

        // Dòng 10+: Dữ liệu học sinh dự thi lại
        int rowIdx = 10;
        int tt = 1;
        foreach (var st in students)
        {
            ws.Cell(rowIdx, 1).Value = tt;
            ws.Cell(rowIdx, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 2).Value = tt;
            ws.Cell(rowIdx, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 3).Value = st.StudentCode;
            ws.Cell(rowIdx, 4).Value = st.FirstName;
            ws.Cell(rowIdx, 5).Value = st.LastName;
            ws.Cell(rowIdx, 6).Value = st.BirthDate;
            ws.Cell(rowIdx, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Row(rowIdx).Height = 22;
            rowIdx++;
            tt++;
        }

        int lastDataRow = Math.Max(9, rowIdx - 1);
        var tbl = ws.Range(8, 1, lastDataRow, 10);
        tbl.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tbl.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        // Ghi chú cuối bảng đúng mẫu File 1
        ws.Cell(rowIdx, 1).Value = "Ghi chú:";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;
        ws.Range(rowIdx, 1, rowIdx, 10).Merge();
        rowIdx++;

        ws.Cell(rowIdx, 1).Value = "   Số bài: ….., Số tờ giấy thi: ……";
        ws.Range(rowIdx, 1, rowIdx, 10).Merge();
        rowIdx++;

        ws.Cell(rowIdx, 1).Value = $"   Danh sách gồm {students.Count} học sinh";
        ws.Range(rowIdx, 1, rowIdx, 10).Merge();
        rowIdx++;

        ws.Cell(rowIdx, 1).Value = "   Số dự thi là ..… học sinh";
        ws.Range(rowIdx, 1, rowIdx, 10).Merge();
        rowIdx++;

        ws.Cell(rowIdx, 1).Value = "   Số vắng dự thi là…… học sinh";
        ws.Range(rowIdx, 1, rowIdx, 10).Merge();
        rowIdx++;

        // Khối chữ ký
        ws.Cell(rowIdx, 1).Value = "PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;
        ws.Range(rowIdx, 1, rowIdx, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rowIdx, 6).Value = "CÁN BỘ COI THI";
        ws.Cell(rowIdx, 6).Style.Font.Bold = true;
        ws.Range(rowIdx, 6, rowIdx, 10).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rowIdx + 1, 7).Value = 1;
        ws.Cell(rowIdx + 1, 7).Style.Font.Bold = true;
        ws.Cell(rowIdx + 1, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rowIdx + 1, 8).Value = 2;
        ws.Cell(rowIdx + 1, 8).Style.Font.Bold = true;
        ws.Range(rowIdx + 1, 8, rowIdx + 1, 9).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var leftSigner = !string.IsNullOrWhiteSpace(settings.TrainingHeadName)
            ? settings.TrainingHeadName
            : settings.CompilerName;
        if (!string.IsNullOrWhiteSpace(leftSigner))
        {
            ws.Cell(rowIdx + 4, 1).Value = leftSigner;
            ws.Cell(rowIdx + 4, 1).Style.Font.Bold = true;
            ws.Range(rowIdx + 4, 1, rowIdx + 4, 5).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        // Độ rộng cột tối ưu cho A4 Dọc
        ws.Column(1).Width = 5;
        ws.Column(2).Width = 6;
        ws.Column(3).Width = 14;
        ws.Column(4).Width = 17;
        ws.Column(5).Width = 9.5;
        ws.Column(6).Width = 12;
        ws.Column(7).Width = 11;
        ws.Column(8).Width = 11;
        ws.Column(9).Width = 10;
        ws.Column(10).Width = 13;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static void ExportRetakeExamListWorkbook(
        SchoolClass sc,
        IReadOnlyList<(SubjectModule Subject, List<StudentProfile> Students)> groups,
        AppSettings settings,
        string outputPath,
        string? examDateOverride = null,
        string? examRoomOverride = null)
    {
        if (groups.Count == 0 || groups.All(g => g.Students.Count == 0))
            throw new InvalidOperationException("Không có học sinh nào được tích chọn trong Danh sách Thi lại.");

        using var wb = new XLWorkbook();
        foreach (var (sub, students) in groups)
        {
            if (students.Count == 0) continue;
            var shortSub = sub.Name.Length > 20 ? sub.Name[..20].Trim() : sub.Name;
            WriteRetakeExamListSheet(wb, $"ThiLai_{shortSub}", sc, sub, students, settings, examDateOverride, examRoomOverride);
        }
        wb.SaveAs(outputPath);
    }

    public static GeneratedReportDocument BuildRetakeExamPrintableDocument(
        SchoolClass sc,
        SubjectModule sub,
        IReadOnlyList<StudentProfile> students,
        AppSettings settings,
        string? examDateOverride = null,
        string? examRoomOverride = null)
    {
        var dt = CreateTable("TT", "SBD", "Mã số HS, SV", "Họ đệm", "Tên", "Ngày sinh", "Số tờ giấy thi", "Ký tên", "Số phách", "Ghi chú");
        int tt = 1;
        foreach (var st in students)
        {
            dt.Rows.Add(tt, tt, st.StudentCode, st.FirstName, st.LastName, st.BirthDate, "", "", "", "");
            tt++;
        }

        var examDateText = !string.IsNullOrWhiteSpace(examDateOverride)
            ? examDateOverride.Trim()
            : (!string.IsNullOrWhiteSpace(sub.ExamDate) ? sub.ExamDate : "…………………………………….");
        var examRoomText = !string.IsNullOrWhiteSpace(examRoomOverride)
            ? examRoomOverride.Trim()
            : sub.ExamRoom;
        var leftSigner = !string.IsNullOrWhiteSpace(settings.TrainingHeadName)
            ? settings.TrainingHeadName
            : settings.CompilerName;

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (LẦN 2)",
            SubtitleLines =
            [
                $"Tên MH/MĐ: {sub.Name}   |   {SemesterCatalog.GetOfficialHeaderTitle(sub.Semester)}",
                $"Lớp: {sc.Name}   |   Khóa học: {sc.AcademicYears}",
                $"Ngày thi KT: {examDateText}   |   Địa điểm: {examRoomText}"
            ],
            Table = dt,
            FooterNotes =
            [
                "Ghi chú:",
                "   Số bài: ….., Số tờ giấy thi: ……",
                $"   Danh sách gồm {students.Count} học sinh",
                "   Số dự thi là ..… học sinh",
                "   Số vắng dự thi là…… học sinh"
            ],
            SignDateText = $"{settings.ProvinceName}, ngày {DateTime.Now:dd} tháng {DateTime.Now:MM} năm {DateTime.Now:yyyy}",
            Signatures =
            [
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", leftSigner),
                new("CÁN BỘ COI THI", "1. ....................     2. ....................", "")
            ],
            IsLandscape = false
        };
    }

    /// <summary>
    /// Xuất Sheet "TK" — BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN TOÀN KHÓA chuẩn mẫu:
    /// - Dòng 7: Đánh số thứ tự từng môn học (1, 2, 3... N và N+1, N+2 cho môn điều kiện GDQP/GDTC)
    /// - Dòng 8: Số tín chỉ tương đương của từng môn học & Tổng tín chỉ toàn khóa ngay trên cột Điểm TBC TK
    /// - Dòng 9: 12 cột thông tin học viên + Các môn học (kèm tín chỉ) + Điểm TBC TK + Xếp loại HTTK + Xếp loại HKTK + Môn điều kiện + Ghi chú
    /// - Có thể chọn ẩn hoặc giữ lại & tô nền vàng nhạt cho các học viên đã bị Flag nghỉ học.
    /// </summary>
    public static void WriteCourseTotalTkSheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass sc,
        IReadOnlyList<SubjectModule> allSubjects,
        AppSettings settings,
        bool highlightFlaggedDroppedInsteadOfHiding = false)
    {
        var safeName = sheetName.Length > 31 ? sheetName[..31] : sheetName;
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        var ordered = allSubjects
            .OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester))
            .ToList();

        var regularSubjects = ordered.Where(s => !GradeCalculator.IsConditionalCertificateSubject(s)).ToList();
        var conditionalSubjects = ordered.Where(GradeCalculator.IsConditionalCertificateSubject).ToList();

        var activeStudents = highlightFlaggedDroppedInsteadOfHiding
            ? sc.Students.ToList()
            : sc.Students.Where(s => string.IsNullOrWhiteSpace(s.DropoutFromSemester)).ToList();

        int firstSubCol = 13; // Cột M (sau 12 cột thông tin học viên)
        int tbcCol = firstSubCol + regularSubjects.Count;
        int xlHtCol = tbcCol + 1;
        int xlHkCol = tbcCol + 2;
        int firstCondCol = tbcCol + 3;
        int noteCol = firstCondCol + conditionalSubjects.Count;
        int totalCols = Math.Max(16, noteCol);
        int leftEnd = Math.Max(8, totalCols / 2);

        // Dòng 1-2: Quốc hiệu & Cơ quan chủ quản
        ws.Cell(1, 1).Value = settings.GoverningBody;
        ws.Range(1, 1, 1, leftEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 1).Value = settings.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Range(2, 1, 2, leftEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(1, leftEnd + 1).Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        ws.Cell(1, leftEnd + 1).Style.Font.Bold = true;
        ws.Range(1, leftEnd + 1, 1, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(2, leftEnd + 1).Value = "Độc lập - Tự do - Hạnh phúc";
        ws.Cell(2, leftEnd + 1).Style.Font.Bold = true;
        ws.Cell(2, leftEnd + 1).Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Range(2, leftEnd + 1, 2, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Dòng 4-6: Tiêu đề bảng tổng kết toàn khóa
        ws.Cell(4, 1).Value = "BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN TOÀN KHÓA";
        ws.Cell(4, 1).Style.Font.Bold = true;
        ws.Cell(4, 1).Style.Font.FontSize = 14;
        ws.Range(4, 1, 4, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(5, 1).Value = $"Lớp: {sc.Name}";
        ws.Cell(5, 1).Style.Font.Bold = true;
        ws.Cell(5, 1).Style.Font.FontSize = 12;
        ws.Range(5, 1, 5, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(6, 1).Value = $"Khóa học {sc.AcademicYears}";
        ws.Cell(6, 1).Style.Font.Bold = true;
        ws.Range(6, 1, 6, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Dòng 7: Số thứ tự các môn học (1, 2, 3...)
        // Dòng 8: Số tín chỉ tương đương của từng môn & Tổng tín chỉ toàn khóa (chỉ cộng các môn không tích ExcludeFromSummary)
        double totalRegularCredits = regularSubjects
            .Where(s => !s.ExcludeFromSummary)
            .Sum(s => s.Credits > 0 ? s.Credits : 1.0);
        for (int i = 0; i < regularSubjects.Count; i++)
        {
            int c = firstSubCol + i;
            ws.Cell(7, c).Value = i + 1;
            ws.Cell(7, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(7, c).Style.Font.FontColor = XLColor.FromHtml("#64748B");

            ws.Cell(8, c).Value = regularSubjects[i].Credits;
            ws.Cell(8, c).Style.Font.Bold = true;
            ws.Cell(8, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        ws.Cell(8, tbcCol).Value = totalRegularCredits;
        ws.Cell(8, tbcCol).Style.Font.Bold = true;
        ws.Cell(8, tbcCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        for (int j = 0; j < conditionalSubjects.Count; j++)
        {
            int c = firstCondCol + j;
            ws.Cell(7, c).Value = regularSubjects.Count + j + 1;
            ws.Cell(7, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(7, c).Style.Font.FontColor = XLColor.FromHtml("#64748B");

            ws.Cell(8, c).Value = conditionalSubjects[j].Credits;
            ws.Cell(8, c).Style.Font.Bold = true;
            ws.Cell(8, c).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        // Dòng 9: Tiêu đề cột chuẩn mẫu TK
        ws.Cell(9, 1).Value = "TT";
        ws.Cell(9, 2).Value = "MÃ SV";
        ws.Cell(9, 3).Value = "Họ và tên học sinh";
        ws.Range(9, 3, 9, 4).Merge();
        ws.Cell(9, 5).Value = "GHÉP TÊN";
        ws.Cell(9, 6).Value = "Năm sinh";
        ws.Cell(9, 7).Value = "GIỚI TÍNH";
        ws.Cell(9, 8).Value = "Dân tộc";
        ws.Cell(9, 9).Value = "NƠI SINH";
        ws.Cell(9, 10).Value = "Nơi TT MỚI";
        ws.Cell(9, 11).Value = "Họ tên bố";
        ws.Cell(9, 12).Value = "Họ tên mẹ";

        for (int i = 0; i < regularSubjects.Count; i++)
        {
            var sub = regularSubjects[i];
            ws.Cell(9, firstSubCol + i).Value = $"{sub.Name} ({sub.Credits:0.#})";
        }

        ws.Cell(9, tbcCol).Value = "Điểm TBC TK";
        ws.Cell(9, xlHtCol).Value = "Xếp loại HTTK";
        ws.Cell(9, xlHkCol).Value = "Xếp loại HKTK";

        for (int j = 0; j < conditionalSubjects.Count; j++)
        {
            ws.Cell(9, firstCondCol + j).Value = conditionalSubjects[j].Name;
        }

        ws.Cell(9, noteCol).Value = "Ghi chú";

        var headerRng = ws.Range(9, 1, 9, totalCols);
        headerRng.Style.Font.Bold = true;
        headerRng.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        headerRng.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRng.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        headerRng.Style.Alignment.WrapText = true;
        ws.Row(9).Height = 42;

        // Dòng 10+: Dữ liệu học viên
        int rowIdx = 10;
        int tt = 1;
        foreach (var st in activeStudents)
        {
            // Tô nền vàng nhạt trước cho HV bị Flag nghỉ học (để các ô điểm = 0 vẫn giữ được nền xám nhạt phía trên)
            if (highlightFlaggedDroppedInsteadOfHiding && st.IsFlaggedDropped)
            {
                ws.Range(rowIdx, 1, rowIdx, totalCols).Style.Fill.BackgroundColor = DroppedStudentHighlightFill;
            }

            ws.Cell(rowIdx, 1).Value = tt++;
            ws.Cell(rowIdx, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 2).Value = st.StudentCode;
            ws.Cell(rowIdx, 3).Value = st.FirstName;
            ws.Cell(rowIdx, 4).Value = st.LastName;
            ws.Cell(rowIdx, 5).Value = st.FullName;
            ws.Cell(rowIdx, 6).Value = st.BirthDate;
            ws.Cell(rowIdx, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 7).Value = st.Gender;
            ws.Cell(rowIdx, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, 8).Value = st.Ethnicity;
            ws.Cell(rowIdx, 9).Value = !string.IsNullOrWhiteSpace(st.BirthPlace) ? st.BirthPlace : st.Province;
            ws.Cell(rowIdx, 10).Value = st.PermanentAddress;
            ws.Cell(rowIdx, 11).Value = st.FatherName;
            ws.Cell(rowIdx, 12).Value = st.MotherName;

            double weightedSum = 0;
            bool hasAnyScore = false;
            for (int i = 0; i < regularSubjects.Count; i++)
            {
                var sub = regularSubjects[i];
                var g = FindGrade(sub, st.StudentCode);
                var eff = g.EffectiveFinalScore;
                if (eff.HasValue)
                {
                    SetOptNum(ws.Cell(rowIdx, firstSubCol + i), eff.Value);
                    if (!sub.ExcludeFromSummary)
                    {
                        hasAnyScore = true;
                        weightedSum += eff.Value * (sub.Credits > 0 ? sub.Credits : 1.0);
                    }
                }
            }

            double? courseGpa = (hasAnyScore && totalRegularCredits > 0)
                ? Math.Round(weightedSum / totalRegularCredits, 1, MidpointRounding.AwayFromZero)
                : st.OverallGpa;

            SetOptNum(ws.Cell(rowIdx, tbcCol), courseGpa, bold: true);
            ws.Cell(rowIdx, xlHtCol).Value = GradeCalculator.ClassifyCourseTotalGpa(courseGpa);
            ws.Cell(rowIdx, xlHtCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rowIdx, xlHkCol).Value = string.IsNullOrWhiteSpace(st.ConductGrade) ? "Tốt" : st.ConductGrade;
            ws.Cell(rowIdx, xlHkCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            for (int j = 0; j < conditionalSubjects.Count; j++)
            {
                var cSub = conditionalSubjects[j];
                var g = FindGrade(cSub, st.StudentCode);
                SetOptNum(ws.Cell(rowIdx, firstCondCol + j), g.EffectiveFinalScore);
            }

            ws.Cell(rowIdx, noteCol).Value = !string.IsNullOrWhiteSpace(st.Note)
                ? st.Note
                : (st.IsFlaggedDropped ? st.Status : string.Empty);

            rowIdx++;
        }

        int lastDataRow = Math.Max(9, rowIdx - 1);
        var tblRange = ws.Range(9, 1, lastDataRow, totalCols);
        tblRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tblRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        // Tổng số & 3 khối chữ ký chuẩn
        ws.Cell(rowIdx, 1).Value = $"Tổng số: {activeStudents.Count:D2} sinh viên.";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;
        rowIdx++;

        int midSigStart = Math.Max(5, totalCols / 3 + 1);
        int rightSigStart = Math.Max(10, totalCols - 6);

        ws.Cell(rowIdx, 1).Value = "CB TỔNG HỢP";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;
        ws.Range(rowIdx, 1, rowIdx, 4).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rowIdx, midSigStart).Value = "KT. TRƯỞNG PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, midSigStart).Style.Font.Bold = true;
        ws.Range(rowIdx, midSigStart, rowIdx, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(rowIdx + 1, midSigStart).Value = "PHÓ TRƯỞNG PHÒNG";
        ws.Cell(rowIdx + 1, midSigStart).Style.Font.Bold = true;
        ws.Range(rowIdx + 1, midSigStart, rowIdx + 1, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rowIdx, rightSigStart).Value = "KT. HIỆU TRƯỞNG";
        ws.Cell(rowIdx, rightSigStart).Style.Font.Bold = true;
        ws.Range(rowIdx, rightSigStart, rowIdx, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(rowIdx + 1, rightSigStart).Value = "PHÓ HIỆU TRƯỞNG";
        ws.Cell(rowIdx + 1, rightSigStart).Style.Font.Bold = true;
        ws.Range(rowIdx + 1, rightSigStart, rowIdx + 1, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        if (!string.IsNullOrWhiteSpace(settings.CompilerName))
        {
            ws.Cell(rowIdx + 5, 1).Value = settings.CompilerName;
            ws.Cell(rowIdx + 5, 1).Style.Font.Bold = true;
            ws.Range(rowIdx + 5, 1, rowIdx + 5, 4).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }
        if (!string.IsNullOrWhiteSpace(settings.TrainingHeadName))
        {
            ws.Cell(rowIdx + 5, midSigStart).Value = settings.TrainingHeadName;
            ws.Cell(rowIdx + 5, midSigStart).Style.Font.Bold = true;
            ws.Range(rowIdx + 5, midSigStart, rowIdx + 5, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }
        if (!string.IsNullOrWhiteSpace(settings.VicePrincipalName))
        {
            ws.Cell(rowIdx + 5, rightSigStart).Value = settings.VicePrincipalName;
            ws.Cell(rowIdx + 5, rightSigStart).Style.Font.Bold = true;
            ws.Range(rowIdx + 5, rightSigStart, rowIdx + 5, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        // Căn độ rộng cột gọn đẹp A4 Ngang
        ws.Column(1).Width = 5;
        ws.Column(2).Width = 15;
        ws.Column(3).Width = 16;
        ws.Column(4).Width = 9;
        ws.Column(5).Width = 22;
        ws.Column(6).Width = 12;
        ws.Column(7).Width = 8;
        ws.Column(8).Width = 9;
        ws.Column(9).Width = 18;
        ws.Column(10).Width = 24;
        ws.Column(11).Width = 18;
        ws.Column(12).Width = 18;
        for (int c = firstSubCol; c < tbcCol; c++)
            ws.Column(c).Width = 9.5;
        ws.Column(tbcCol).Width = 9.5;
        ws.Column(xlHtCol).Width = 11;
        ws.Column(xlHkCol).Width = 10;
        for (int c = firstCondCol; c < noteCol; c++)
            ws.Column(c).Width = 11;
        ws.Column(noteCol).Width = 13;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static void WriteOfficialSemesterSynthesisSheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass sc,
        string? semester,
        AppSettings settings,
        bool highlightFlaggedDroppedInsteadOfHiding = false)
    {
        var safeName = sheetName.Length > 31 ? sheetName[..31] : sheetName;
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        var report = GradeCalculator.BuildSemesterSynthesis(sc, semester, includeFlaggedDropped: highlightFlaggedDroppedInsteadOfHiding);
        int subCount = report.Subjects.Count;
        int summaryStartCol = 7 + subCount * 5;
        int totalCols = summaryStartCol + 4; // 6 cột HV + 5*subCount + 5 cột tổng hợp

        int leftEnd = Math.Max(6, Math.Min(16, totalCols / 2));

        // Quốc hiệu & Tiêu đề trường
        ws.Cell(1, 1).Value = settings.GoverningBody;
        ws.Range(1, 1, 1, leftEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 1).Value = settings.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Range(2, 1, 2, leftEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(1, leftEnd + 1).Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        ws.Cell(1, leftEnd + 1).Style.Font.Bold = true;
        ws.Range(1, leftEnd + 1, 1, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(2, leftEnd + 1).Value = "Độc lập - Tự do - Hạnh phúc";
        ws.Cell(2, leftEnd + 1).Style.Font.Bold = true;
        ws.Cell(2, leftEnd + 1).Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Range(2, leftEnd + 1, 2, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(4, 1).Value = "BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN";
        ws.Cell(4, 1).Style.Font.Bold = true;
        ws.Cell(4, 1).Style.Font.FontSize = 14;
        ws.Range(4, 1, 4, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(5, 1).Value = $"LỚP: {sc.Name.ToUpperInvariant()}";
        ws.Cell(5, 1).Style.Font.Bold = true;
        ws.Cell(5, 1).Style.Font.FontSize = 12;
        ws.Range(5, 1, 5, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        bool isAllSem = string.IsNullOrWhiteSpace(semester) ||
                        semester.Contains("Tất cả", StringComparison.OrdinalIgnoreCase) ||
                        semester.Contains("Toàn khóa", StringComparison.OrdinalIgnoreCase);
        var semSubtitle = isAllSem
            ? $"Toàn khóa - Khóa học {sc.AcademicYears}"
            : $"{SemesterCatalog.GetOfficialHeaderTitle(semester)} - Khóa học {sc.AcademicYears}";
        ws.Cell(6, 1).Value = semSubtitle;
        ws.Cell(6, 1).Style.Font.Bold = true;
        ws.Range(6, 1, 6, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Dòng 8: Số tín chỉ từng môn & Tổng tín chỉ học kỳ
        for (int i = 0; i < subCount; i++)
        {
            int c = 7 + i * 5;
            ws.Cell(8, c + 3).Value = report.Subjects[i].Credits;
            ws.Cell(8, c + 3).Style.Font.Bold = true;
            ws.Cell(8, c + 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }
        if (subCount > 0)
        {
            ws.Cell(8, summaryStartCol).Value = report.TotalCredits;
            ws.Cell(8, summaryStartCol).Style.Font.Bold = true;
            ws.Cell(8, summaryStartCol).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        // Dòng 9..11: Tiêu đề bảng 3 tầng chuẩn (TT | Mã số HS, SV | Họ và tên [2 cột] | GT | Năm sinh | Các môn [KT, Thi L1/L2, Đ.MH/MĐ L1/L2] | TBC | XL | XL HK | Ghi chú | TL, HL)
        ws.Cell(9, 1).Value = "TT";
        ws.Range(9, 1, 11, 1).Merge();

        ws.Cell(9, 2).Value = "Mã số HS, SV";
        ws.Range(9, 2, 11, 2).Merge();

        ws.Cell(9, 3).Value = "Họ và tên";
        ws.Range(9, 3, 11, 4).Merge();

        ws.Cell(9, 5).Value = "GT (1. Nam, 0. Nữ)";
        ws.Range(9, 5, 11, 5).Merge();

        ws.Cell(9, 6).Value = "Năm sinh";
        ws.Range(9, 6, 11, 6).Merge();

        for (int i = 0; i < subCount; i++)
        {
            int c = 7 + i * 5;
            ws.Cell(9, c).Value = report.Subjects[i].Name;
            ws.Range(9, c, 9, c + 4).Merge();

            ws.Cell(10, c).Value = "KT";
            ws.Range(10, c, 11, c).Merge();

            ws.Cell(10, c + 1).Value = "Thi";
            ws.Range(10, c + 1, 10, c + 2).Merge();
            ws.Cell(11, c + 1).Value = "L1";
            ws.Cell(11, c + 2).Value = "L2";

            ws.Cell(10, c + 3).Value = "Đ.MH/MĐ";
            ws.Range(10, c + 3, 10, c + 4).Merge();
            ws.Cell(11, c + 3).Value = "L1";
            ws.Cell(11, c + 4).Value = "L2";
        }

        ws.Cell(9, summaryStartCol).Value = "TBC học tập";
        ws.Range(9, summaryStartCol, 11, summaryStartCol).Merge();

        ws.Cell(9, summaryStartCol + 1).Value = "XL học tập";
        ws.Range(9, summaryStartCol + 1, 11, summaryStartCol + 1).Merge();

        ws.Cell(9, summaryStartCol + 2).Value = "XL HK";
        ws.Range(9, summaryStartCol + 2, 11, summaryStartCol + 2).Merge();

        ws.Cell(9, summaryStartCol + 3).Value = "Ghi chú";
        ws.Range(9, summaryStartCol + 3, 11, summaryStartCol + 3).Merge();

        ws.Cell(9, summaryStartCol + 4).Value = "TL, HL (ĐVHT)";
        ws.Range(9, summaryStartCol + 4, 11, summaryStartCol + 4).Merge();

        var thRange = ws.Range(9, 1, 11, totalCols);
        thRange.Style.Font.Bold = true;
        thRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        thRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        thRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        thRange.Style.Alignment.WrapText = true;
        ws.Row(9).Height = 26;

        // Dòng 12+: Dữ liệu từng học viên trong kỳ
        int rIdx = 12;
        foreach (var row in report.Rows)
        {
            // Tô nền vàng nhạt trước để các ô điểm = 0 vẫn nổi bật màu xám nhạt
            if (highlightFlaggedDroppedInsteadOfHiding && row.IsFlaggedDroppedInSemester)
            {
                ws.Range(rIdx, 1, rIdx, totalCols).Style.Fill.BackgroundColor = DroppedStudentHighlightFill;
            }

            ws.Cell(rIdx, 1).Value = row.Index;
            ws.Cell(rIdx, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rIdx, 2).Value = row.Student.StudentCode;
            ws.Cell(rIdx, 3).Value = row.Student.FirstName;
            ws.Cell(rIdx, 4).Value = row.Student.LastName;
            ws.Cell(rIdx, 5).Value = row.Student.Gender;
            ws.Cell(rIdx, 5).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rIdx, 6).Value = row.Student.BirthDate;
            ws.Cell(rIdx, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

            for (int i = 0; i < subCount; i++)
            {
                int c = 7 + i * 5;
                row.SubjectGrades.TryGetValue(report.Subjects[i].Id, out var g);
                SetOptNum(ws.Cell(rIdx, c), g?.TestAverage);
                SetOptNum(ws.Cell(rIdx, c + 1), g?.Exam1);
                SetOptNum(ws.Cell(rIdx, c + 2), g?.Exam2);
                SetOptNum(ws.Cell(rIdx, c + 3), g?.Summary1, bold: true);
                SetOptNum(ws.Cell(rIdx, c + 4), g?.Summary2);
            }

            SetOptNum(ws.Cell(rIdx, summaryStartCol), row.SemesterGpa, bold: true);
            ws.Cell(rIdx, summaryStartCol + 1).Value = row.AcademicRank;
            ws.Cell(rIdx, summaryStartCol + 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rIdx, summaryStartCol + 2).Value = row.ConductRank;
            ws.Cell(rIdx, summaryStartCol + 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Cell(rIdx, summaryStartCol + 3).Value = row.Note;
            if (row.RetakeCredits > 0)
                SetOptNum(ws.Cell(rIdx, summaryStartCol + 4), row.RetakeCredits, highlightZero: false);

            rIdx++;
        }

        int lastDataRow = Math.Max(11, rIdx - 1);
        var fullTable = ws.Range(9, 1, lastDataRow, totalCols);
        fullTable.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        fullTable.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        // Tổng số học viên thực tế của kỳ này
        ws.Cell(rIdx, 1).Value = $"Tổng số: {report.Rows.Count} học sinh";
        ws.Cell(rIdx, 1).Style.Font.Bold = true;
        rIdx++;

        var now = DateTime.Now;
        int rightSigStart = Math.Max(7, totalCols - 6);
        ws.Cell(rIdx, rightSigStart).Value = $"{settings.ProvinceName}, ngày {now:dd} tháng {now:MM} năm {now:yyyy}";
        ws.Cell(rIdx, rightSigStart).Style.Font.Italic = true;
        ws.Range(rIdx, rightSigStart, rIdx, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        rIdx++;

        // 3 Khối chữ ký chuẩn
        int midSigStart = Math.Max(4, totalCols / 3 + 1);
        ws.Cell(rIdx, 1).Value = "CB TỔNG HỢP";
        ws.Cell(rIdx, 1).Style.Font.Bold = true;
        ws.Range(rIdx, 1, rIdx, 4).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rIdx, midSigStart).Value = "KT. TRƯỞNG PHÒNG ĐÀO TẠO";
        ws.Cell(rIdx, midSigStart).Style.Font.Bold = true;
        ws.Range(rIdx, midSigStart, rIdx, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(rIdx + 1, midSigStart).Value = "PHÓ TRƯỞNG PHÒNG";
        ws.Cell(rIdx + 1, midSigStart).Style.Font.Bold = true;
        ws.Range(rIdx + 1, midSigStart, rIdx + 1, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(rIdx, rightSigStart).Value = "KT. HIỆU TRƯỞNG";
        ws.Cell(rIdx, rightSigStart).Style.Font.Bold = true;
        ws.Range(rIdx, rightSigStart, rIdx, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(rIdx + 1, rightSigStart).Value = "PHÓ HIỆU TRƯỞNG";
        ws.Cell(rIdx + 1, rightSigStart).Style.Font.Bold = true;
        ws.Range(rIdx + 1, rightSigStart, rIdx + 1, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        if (!string.IsNullOrWhiteSpace(settings.CompilerName))
        {
            ws.Cell(rIdx + 5, 1).Value = settings.CompilerName;
            ws.Cell(rIdx + 5, 1).Style.Font.Bold = true;
            ws.Range(rIdx + 5, 1, rIdx + 5, 4).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }
        if (!string.IsNullOrWhiteSpace(settings.TrainingHeadName))
        {
            ws.Cell(rIdx + 5, midSigStart).Value = settings.TrainingHeadName;
            ws.Cell(rIdx + 5, midSigStart).Style.Font.Bold = true;
            ws.Range(rIdx + 5, midSigStart, rIdx + 5, Math.Min(totalCols, midSigStart + 5)).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }
        if (!string.IsNullOrWhiteSpace(settings.VicePrincipalName))
        {
            ws.Cell(rIdx + 5, rightSigStart).Value = settings.VicePrincipalName;
            ws.Cell(rIdx + 5, rightSigStart).Style.Font.Bold = true;
            ws.Range(rIdx + 5, rightSigStart, rIdx + 5, totalCols).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        // Bảng thống kê XLHT cuối trang (XS, Giỏi, Khá, TB, Yếu)
        int statRow = rIdx + 7;
        int statCol = Math.Max(3, midSigStart);
        ws.Cell(statRow, statCol).Value = "XLHT:";
        ws.Cell(statRow, statCol).Style.Font.Bold = true;

        foreach (var st in report.ClassificationStats)
        {
            ws.Cell(statRow, statCol + 1).Value = st.RankCode;
            ws.Cell(statRow, statCol + 1).Style.Font.Bold = true;
            ws.Cell(statRow, statCol + 2).Value = st.Count;
            ws.Cell(statRow, statCol + 3).Value = st.Percentage;
            ws.Cell(statRow, statCol + 4).Value = "%";
            statRow++;
        }
        ws.Cell(statRow, statCol + 2).Value = report.EvaluatedStudentCount;
        ws.Cell(statRow, statCol + 2).Style.Font.Bold = true;

        // Căn chỉnh độ rộng cột đẹp cho trang A4 Ngang
        ws.Column(1).Width = 5;
        ws.Column(2).Width = 14;
        ws.Column(3).Width = 17;
        ws.Column(4).Width = 9;
        ws.Column(5).Width = 7;
        ws.Column(6).Width = 12;
        for (int c = 7; c < summaryStartCol; c++)
            ws.Column(c).Width = 5.5;
        ws.Column(summaryStartCol).Width = 8.5;
        ws.Column(summaryStartCol + 1).Width = 8.5;
        ws.Column(summaryStartCol + 2).Width = 7.5;
        ws.Column(summaryStartCol + 3).Width = 12;
        ws.Column(summaryStartCol + 4).Width = 9;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    private static void SetOptNum(IXLCell cell, double? val, bool bold = false, bool highlightZero = true)
    {
        if (!val.HasValue) return;
        cell.Value = val.Value;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        if (bold) cell.Style.Font.Bold = true;
        if (highlightZero)
            ApplyScoreCellFill(cell, val.Value);
    }

    public static void ApplyScoreCellFill(IXLCell cell, double value)
    {
        if (Math.Abs(value) < 0.0001)
            cell.Style.Fill.BackgroundColor = ZeroScoreHighlightFill;
        else if (value > 0 && value < 5.0 - 0.0001)
            cell.Style.Fill.BackgroundColor = BelowFiveScoreHighlightFill;
    }

    public static void ExportAllInOneWorkbookFile2(
        SchoolClass schoolClass,
        string? semester,
        AppSettings settings,
        string outputPath)
    {
        using var wb = new XLWorkbook();
        var activeSub = schoolClass.Subjects.FirstOrDefault();

        // Xuất đầy đủ bộ Sheet giống hệt File 2 vào chung 1 cuốn sổ điểm Excel!
        BuiltInTemplateKind[] coreSheets =
        [
            BuiltInTemplateKind.TrichNgangTrungCap,
            BuiltInTemplateKind.TrungTuyenBienCheLop,
            BuiltInTemplateKind.XetDieuKienDuThi,
            BuiltInTemplateKind.DanhSachDuThiViet,
            BuiltInTemplateKind.DanhSachDuThiVanDap,
            BuiltInTemplateKind.PhieuTongHopDiemThi,
            BuiltInTemplateKind.DiemTongKetMonHoc,
            BuiltInTemplateKind.DiemTongKetThucTap,
            BuiltInTemplateKind.BangTongHopKetQuaHocKy,
            BuiltInTemplateKind.DanhSachThiLaiHocKy
        ];

        foreach (var k in coreSheets)
        {
            if (k == BuiltInTemplateKind.BangTongHopKetQuaHocKy)
            {
                WriteOfficialSemesterSynthesisSheet(wb, GetShortSheetName(k), schoolClass, semester, settings);
            }
            else
            {
                var doc = BuildDocument(k, schoolClass, activeSub, semester, settings);
                WriteReportDocumentToWorksheet(wb, GetShortSheetName(k), doc);
            }
        }

        wb.SaveAs(outputPath);
    }

    public static void WriteReportDocumentToWorksheet(XLWorkbook wb, string sheetName, GeneratedReportDocument doc)
    {
        var safeName = sheetName.Length > 31 ? sheetName[..31] : sheetName;
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        int colCount = Math.Max(6, doc.Table.Columns.Count);
        int halfCol = Math.Max(3, colCount / 2);

        // Quốc hiệu & Cơ quan chủ quản
        ws.Cell(1, 1).Value = doc.GoverningBody;
        ws.Range(1, 1, 1, halfCol).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Cell(2, 1).Value = doc.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Range(2, 1, 2, halfCol).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(1, halfCol + 1).Value = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
        ws.Cell(1, halfCol + 1).Style.Font.Bold = true;
        ws.Range(1, halfCol + 1, 1, colCount).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(2, halfCol + 1).Value = "Độc lập - Tự do - Hạnh phúc";
        ws.Cell(2, halfCol + 1).Style.Font.Bold = true;
        ws.Cell(2, halfCol + 1).Style.Font.Underline = XLFontUnderlineValues.Single;
        ws.Range(2, halfCol + 1, 2, colCount).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        int row = 4;
        ws.Cell(row, 1).Value = doc.ReportTitle;
        ws.Cell(row, 1).Style.Font.Bold = true;
        ws.Cell(row, 1).Style.Font.FontSize = 13;
        ws.Range(row, 1, row, colCount).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        row++;

        foreach (var subLine in doc.SubtitleLines)
        {
            ws.Cell(row, 1).Value = subLine;
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Range(row, 1, row, colCount).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            row++;
        }

        row++; // khoảng trống trước bảng
        int headerRow = row;
        for (int c = 0; c < doc.Table.Columns.Count; c++)
        {
            var cell = ws.Cell(headerRow, c + 1);
            cell.Value = doc.Table.Columns[c].ColumnName;
            cell.Style.Font.Bold = true;
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            cell.Style.Alignment.WrapText = true;
        }
        ws.Row(headerRow).Height = 28;
        row++;

        foreach (DataRow dr in doc.Table.Rows)
        {
            bool isGroupHeader = dr[0]?.ToString() is { Length: > 0 } s0 && IsRomanHeader(s0) && string.IsNullOrWhiteSpace(dr[Math.Min(2, doc.Table.Columns.Count - 1)]?.ToString());
            for (int c = 0; c < doc.Table.Columns.Count; c++)
            {
                var raw = dr[c]?.ToString() ?? string.Empty;
                var colName = doc.Table.Columns[c].ColumnName;
                var cell = ws.Cell(row, c + 1);
                if (double.TryParse(raw, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var num) &&
                    !colName.Contains("Điện thoại", StringComparison.OrdinalIgnoreCase) &&
                    !colName.Contains("Mã", StringComparison.OrdinalIgnoreCase))
                {
                    cell.Value = num;
                    if (IsScoreColumnName(colName))
                        ApplyScoreCellFill(cell, num);
                }
                else
                {
                    cell.Value = raw;
                }

                if (isGroupHeader)
                    cell.Style.Font.Bold = true;
            }
            row++;
        }

        int lastTableRow = Math.Max(headerRow, row - 1);
        var tblRange = ws.Range(headerRow, 1, lastTableRow, doc.Table.Columns.Count);
        tblRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tblRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        row++;
        foreach (var note in doc.FooterNotes)
        {
            ws.Cell(row, 1).Value = note;
            ws.Cell(row, 1).Style.Font.Italic = note.StartsWith("-") || note.StartsWith("Chú ý");
            ws.Range(row, 1, row, colCount).Merge();
            row++;
        }

        if (!string.IsNullOrWhiteSpace(doc.SignDateText))
        {
            ws.Cell(row, Math.Max(1, colCount - 3)).Value = doc.SignDateText;
            ws.Cell(row, Math.Max(1, colCount - 3)).Style.Font.Italic = true;
            ws.Range(row, Math.Max(1, colCount - 3), row, colCount).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            row++;
        }

        if (doc.Signatures.Count > 0)
        {
            int blockWidth = Math.Max(1, colCount / doc.Signatures.Count);
            for (int i = 0; i < doc.Signatures.Count; i++)
            {
                int cStart = i * blockWidth + 1;
                int cEnd = (i == doc.Signatures.Count - 1) ? colCount : Math.Min(colCount, cStart + blockWidth - 1);
                var sig = doc.Signatures[i];

                ws.Cell(row, cStart).Value = sig.Title;
                ws.Cell(row, cStart).Style.Font.Bold = true;
                ws.Range(row, cStart, row, cEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                ws.Cell(row + 1, cStart).Value = sig.Subtitle;
                ws.Cell(row + 1, cStart).Style.Font.Italic = true;
                ws.Range(row + 1, cStart, row + 1, cEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                if (!string.IsNullOrWhiteSpace(sig.PersonName))
                {
                    ws.Cell(row + 5, cStart).Value = sig.PersonName;
                    ws.Cell(row + 5, cStart).Style.Font.Bold = true;
                    ws.Range(row + 5, cStart, row + 5, cEnd).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }
            }
        }

        ws.Columns().AdjustToContents(4, lastTableRow);
        foreach (var col in ws.ColumnsUsed())
        {
            if (col.Width > 38) col.Width = 38;
            if (col.Width < 5) col.Width = 5.5;
        }

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = doc.IsLandscape ? XLPageOrientation.Landscape : XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    private static bool IsRomanHeader(string val)
        => val is "I" or "II" or "III" or "IV" or "V" or "VI" or "VII" or "VIII" or "IX" or "X";

    private static bool IsScoreColumnName(string colName)
    {
        if (string.IsNullOrWhiteSpace(colName)) return false;
        if (colName.Equals("TT", StringComparison.OrdinalIgnoreCase) ||
            colName.Equals("STT", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("SBD", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Vắng", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("%", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Tờ", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Phách", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Đề", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Tín chỉ", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("TL", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Nhóm", StringComparison.OrdinalIgnoreCase) ||
            colName.Contains("Lần học", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }
        return true;
    }

    private static string GetShortSheetName(BuiltInTemplateKind kind) => kind switch
    {
        BuiltInTemplateKind.TrichNgangTrungCap => "1_TrichNgang",
        BuiltInTemplateKind.TrungTuyenBienCheLop => "2_BienCheLop",
        BuiltInTemplateKind.XetDieuKienDuThi => "3_XetDKDuThi",
        BuiltInTemplateKind.DanhSachDuThiViet => "4_DSDuThi_Viet",
        BuiltInTemplateKind.DanhSachDuThiVanDap => "5_DSDuThi_VanDap",
        BuiltInTemplateKind.PhieuTongHopDiemThi => "6_PhieuTHDiemThi",
        BuiltInTemplateKind.DiemTongKetMonHoc => "7_DiemTongKetMon",
        BuiltInTemplateKind.DiemTongKetThucTap => "8_DiemThucTap",
        BuiltInTemplateKind.BangTongHopKetQuaHocKy => "9_TongHopHocKy",
        BuiltInTemplateKind.DanhSachThiLaiHocKy => "10_DSThiLai",
        BuiltInTemplateKind.BangDiemChiTietFile1 => "File1_ChiTiet",
        BuiltInTemplateKind.HoSoSinhVienFile3 => "File3_HoSo",
        BuiltInTemplateKind.BangTongKetToanKhoaTk => "TK",
        _ => "BaoCao"
    };

    private static GeneratedReportDocument BuildTrichNgang(SchoolClass sc, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "Mã SV", "Họ đệm", "Tên", "Giới tính", "Ngày sinh", "Dân tộc", "Điện thoại",
            "Hộ khẩu thường trú", "Họ tên mẹ", "Họ tên cha", "Hệ TN", "Nơi tốt nghiệp", "Năm TN", "CBTS", "Trạng thái", "Ghi chú");

        int tt = 1;
        foreach (var s in sc.Students)
        {
            dt.Rows.Add(tt++, s.StudentCode, s.FirstName, s.LastName, s.Gender, s.BirthDate, s.Ethnicity, s.Phone,
                s.PermanentAddress, s.MotherName, s.FatherName, s.GraduationSystem, s.HighSchoolName, s.GraduationYear,
                s.AdmissionsOfficer, s.Status, s.Note);
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = $"DANH SÁCH TRÍCH NGANG {sc.EducationLevel.ToUpperInvariant()}",
            SubtitleLines = [$"Lớp: {sc.Name} — Khóa học: {sc.AcademicYears}"],
            Table = dt,
            FooterNotes = [$"Tổng số: {sc.Students.Count} học sinh/sinh viên."],
            SignDateText = signDate,
            Signatures =
            [
                new("NGƯỜI LẬP BIỂU", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName)
            ],
            IsLandscape = true
        };
    }

    private static GeneratedReportDocument BuildBienCheLop(SchoolClass sc, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "Mã số HS, SV", "Họ đệm", "Tên", "Ngày sinh", "Phái", "Dân tộc", "Hộ khẩu thường trú", "Hệ tốt nghiệp", "Ngành học", "Ghi chú");
        int tt = 1;
        foreach (var s in sc.Students)
        {
            dt.Rows.Add(tt++, s.StudentCode, s.FirstName, s.LastName, s.BirthDate, s.Gender, s.Ethnicity,
                s.PermanentAddress, s.GraduationSystem, sc.MajorName, s.Note);
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH HỌC SINH TRÚNG TUYỂN BIÊN CHẾ LỚP",
            SubtitleLines =
            [
                $"LỚP: {sc.Name.ToUpperInvariant()}",
                $"(Ban hành kèm theo Quyết định số: {sc.DecisionNumber} ngày {sc.DecisionDate} của Hiệu trưởng {settings.SchoolName})"
            ],
            Table = dt,
            FooterNotes = [$"Cộng: {sc.Students.Count} học sinh."],
            SignDateText = signDate,
            Signatures =
            [
                new("", "", ""),
                new("HIỆU TRƯỞNG", "(Ký, đóng dấu)", settings.PrincipalName)
            ],
            IsLandscape = false
        };
    }

    private static List<StudentProfile> GetSemesterStudents(SchoolClass sc, string? semester, bool excludeGeneralDropouts = false)
    {
        return sc.Students
            .Where(s => s.IsEnrolledInSemester(semester) && (!excludeGeneralDropouts || !s.IsWithdrawnOrDropped))
            .ToList();
    }

    private static GeneratedReportDocument BuildXetDieuKien(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("STT", "Mã số HS,SV", "Họ đệm", "Tên", "Năm sinh",
            "HS1 (1)", "HS1 (2)", "HS1 (3)", "HS2 (1)", "HS2 (2)", "HS2 (3)", "HS2 (4)",
            "ĐIỂM TB KT", "Giờ vắng (%)", "Điều kiện dự thi kết thúc MH/MĐ", "Ghi chú");

        var students = GetSemesterStudents(sc, sub?.Semester);
        int stt = 1;
        int eligibleCount = 0;
        foreach (var s in students)
        {
            var g = FindGrade(sub, s.StudentCode);
            var label = GradeCalculator.GetEligibilityLabel(g, s, settings.MinEligibleTestAverage, settings.MaxAllowedAbsencePercent);
            if (label == "Đủ điều kiện") eligibleCount++;

            dt.Rows.Add(stt++, s.StudentCode, s.FirstName, s.LastName, s.BirthYear,
                Fmt(g.Mark11), Fmt(g.Mark12), Fmt(g.Mark13),
                Fmt(g.Mark21), Fmt(g.Mark22), Fmt(g.Mark23), Fmt(g.Mark24),
                Fmt(g.TestAverage), g.AbsencePercent > 0 ? Fmt(g.AbsencePercent) : "",
                label, FirstNonEmpty(g.Note, s.Note));
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH KẾT QUẢ XÉT ĐIỀU KIỆN DỰ THI KẾT THÚC MH/MĐ",
            SubtitleLines =
            [
                $"Tên Môn học/mô đun: {sub?.Name ?? "..."}   |   Lớp: {sc.Name}",
                $"Số tín chỉ: {sub?.Credits ?? 0}   |   Số giờ: {sub?.TotalHours ?? 0} (LT: {sub?.TheoryHours ?? 0}; TH: {sub?.PracticeHours ?? 0})   |   GV bộ môn: {sub?.TeacherName ?? "..."}"
            ],
            Table = dt,
            FooterNotes =
            [
                $"Tổng số học viên trong kỳ: {students.Count} — Đủ điều kiện dự thi: {eligibleCount} — Không đủ điều kiện: {students.Count - eligibleCount}.",
                "Chú ý: Đủ điều kiện dự thi ghi 'Đủ điều kiện'; Không đủ điều kiện dự thi ghi 'Không đủ điều kiện'."
            ],
            SignDateText = signDate,
            Signatures =
            [
                new("GIẢNG VIÊN GIẢNG DẠY", "(Ký và ghi rõ họ tên)", sub?.TeacherName ?? ""),
                new("TRƯỞNG KHOA", "(Ký và ghi rõ họ tên)", settings.DepartmentHeadName)
            ],
            IsLandscape = true
        };
    }

    private static GeneratedReportDocument BuildDuThiViet(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "SBD", "Mã số HS, SV", "Họ đệm", "Tên", "Ngày sinh", "Số tờ giấy thi", "Ký tên", "Số phách", "Ghi chú");
        var activeStudents = GetSemesterStudents(sc, sub?.Semester, excludeGeneralDropouts: true);

        int tt = 1;
        foreach (var s in activeStudents)
        {
            var g = FindGrade(sub, s.StudentCode);
            int sbd = g.ExamNumber ?? tt;
            dt.Rows.Add(tt, sbd, s.StudentCode, s.FirstName, s.LastName, s.BirthDate, g.PaperSheets, "", g.SealCode, g.Note);
            tt++;
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN",
            SubtitleLines =
            [
                $"Tên MH/MĐ: {sub?.Name ?? "..."}   |   {sub?.Semester ?? "Học kỳ I"}",
                $"Lớp: {sc.Name}   |   Khóa học: {sc.AcademicYears}",
                $"Ngày thi KT: {FirstNonEmpty(sub?.ExamDate, "..../..../20...")}   |   Địa điểm: {FirstNonEmpty(sub?.ExamRoom, "Phòng thi ...")}"
            ],
            Table = dt,
            FooterNotes =
            [
                $"Ghi chú: Danh sách gồm {activeStudents.Count} học sinh.   Số bài: ........   Số tờ giấy thi: ........",
                "Số dự thi là: ........ học sinh.   Số vắng dự thi là: ........ học sinh."
            ],
            SignDateText = signDate,
            Signatures =
            [
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName),
                new("CÁN BỘ COI THI 1", "(Ký, ghi rõ họ tên)", ""),
                new("CÁN BỘ COI THI 2", "(Ký, ghi rõ họ tên)", "")
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildDuThiVanDap(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "SBD", "Mã số HS,SV", "Họ đệm", "Tên", "Ngày sinh", "Đề số", "Ký tên", "Điểm (Số)", "Điểm (Chữ)", "Ghi chú");
        var activeStudents = GetSemesterStudents(sc, sub?.Semester, excludeGeneralDropouts: true);

        int tt = 1;
        foreach (var s in activeStudents)
        {
            var g = FindGrade(sub, s.StudentCode);
            var score = g.OralScore ?? g.Exam1;
            dt.Rows.Add(tt, g.ExamNumber ?? tt, s.StudentCode, s.FirstName, s.LastName, s.BirthDate,
                g.QuestionCode, "", Fmt(score), GradeCalculator.ScoreToVietnameseWords(score), g.Note);
            tt++;
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH HỌC SINH DỰ THI KT MÔN HỌC/MÔĐUN (VẤN ĐÁP / THỰC HÀNH)",
            SubtitleLines =
            [
                $"Tên MH/MĐ: {sub?.Name ?? "..."}   |   {sub?.Semester ?? "Học kỳ I"}",
                $"Lớp: {sc.Name}   |   Khóa học: {sc.AcademicYears}",
                $"Ngày thi KT: {FirstNonEmpty(sub?.ExamDate, "..../..../20...")}   |   Địa điểm: {FirstNonEmpty(sub?.ExamRoom, "Phòng TH")}"
            ],
            Table = dt,
            FooterNotes =
            [
                $"Ghi chú: Danh sách gồm {activeStudents.Count} học sinh — Số dự thi: ........ học sinh — Số vắng: ........ học sinh."
            ],
            SignDateText = signDate,
            Signatures =
            [
                new("CÁN BỘ CHẤM THI 1", "(Ký, ghi rõ họ tên)", ""),
                new("CÁN BỘ CHẤM THI 2", "(Ký, ghi rõ họ tên)", ""),
                new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", settings.DepartmentHeadName)
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildPhieuTongHopThi(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("STT", "SBD", "Mã số HS,SV", "Họ đệm", "Tên", "Ngày sinh", "Điểm Viết", "Điểm Vấn đáp", "Tổng (Điểm thi)", "Ghi chú");
        var activeStudents = GetSemesterStudents(sc, sub?.Semester, excludeGeneralDropouts: true);

        int stt = 1;
        foreach (var s in activeStudents)
        {
            var g = FindGrade(sub, s.StudentCode);
            dt.Rows.Add(stt, g.ExamNumber ?? stt, s.StudentCode, s.FirstName, s.LastName, s.BirthDate,
                Fmt(g.WrittenScore), Fmt(g.OralScore), Fmt(g.Exam1), g.Note);
            stt++;
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = $"PHIẾU TỔNG HỢP ĐIỂM THI — {(sub?.Name ?? "MÔN HỌC").ToUpperInvariant()}",
            SubtitleLines =
            [
                $"Lớp: {sc.Name}   |   {sub?.Semester ?? "Học kỳ I"} (Khóa học {sc.AcademicYears})"
            ],
            Table = dt,
            FooterNotes = [$"Tổng số: {activeStudents.Count} học sinh."],
            SignDateText = signDate,
            Signatures =
            [
                new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", settings.DepartmentHeadName),
                new("GIÁM KHẢO 1", "(Ký, ghi rõ họ tên)", sub?.TeacherName ?? ""),
                new("GIÁM KHẢO 2", "(Ký, ghi rõ họ tên)", "")
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildDiemTongKetMon(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "Họ đệm", "Tên", "Năm sinh", "SBD", "Phách", "Điểm thi kết thúc MH/MĐ", "Điểm trung bình kiểm tra", "Điểm môn học/Mô đun", "Ghi chú");
        var activeStudents = GetSemesterStudents(sc, sub?.Semester, excludeGeneralDropouts: true);

        int tt = 1;
        foreach (var s in activeStudents)
        {
            var g = FindGrade(sub, s.StudentCode);
            dt.Rows.Add(tt, s.FirstName, s.LastName, s.BirthDate, g.ExamNumber ?? tt, g.SealCode,
                Fmt(g.EffectiveExamScore), Fmt(g.TestAverage), Fmt(g.EffectiveFinalScore), FirstNonEmpty(g.Note, s.Note));
            tt++;
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN",
            SubtitleLines =
            [
                $"Lớp: {sc.Name}",
                $"{sub?.Semester ?? "Học kỳ I"} - Khóa học {sc.AcademicYears}",
                $"Tên môn học/mô đun: {sub?.Name ?? "..."} — Số tín chỉ: {sub?.Credits ?? 3}"
            ],
            Table = dt,
            FooterNotes =
            [
                "Chú ý:",
                "- Điểm thi do cán bộ Phòng Đào tạo tổng hợp và ghi vào.",
                "- Điểm TBĐKT (theo hệ số) và điểm MH/MĐ do giáo viên giảng dạy MH/MĐ đó tổng hợp và ghi vào.",
                "- Điểm MH/MĐ được tính: 0,4 * Điểm TBĐKT + 0,6 * Điểm thi kết thúc MH/MĐ."
            ],
            SignDateText = signDate,
            Signatures =
            [
                new("NGƯỜI LẬP", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName),
                new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", settings.DepartmentHeadName),
                new("GV GIẢNG DẠY", "(Ký, ghi rõ họ tên)", sub?.TeacherName ?? "")
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildDiemThucTap(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("TT", "Họ đệm", "Tên", "Năm sinh", "Điểm GV hướng dẫn chấm", "Điểm doanh nghiệp chấm", "Điểm TK MH/MĐ", "Ghi chú");
        var students = GetSemesterStudents(sc, sub?.Semester);
        int tt = 1;
        foreach (var s in students)
        {
            var g = FindGrade(sub, s.StudentCode);
            dt.Rows.Add(tt++, s.FirstName, s.LastName, s.BirthDate,
                Fmt(g.SupervisorScore), Fmt(g.EnterpriseScore), Fmt(g.EffectiveFinalScore), FirstNonEmpty(g.Note, s.Note));
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "ĐIỂM TỔNG KẾT MÔN HỌC/MÔ ĐUN (THỰC TẬP TRẢI NGHIỆM / DOANH NGHIỆP)",
            SubtitleLines =
            [
                $"Lớp: {sc.Name}",
                $"{sub?.Semester ?? "Học kỳ I"} (Năm học {sc.AcademicYears})",
                $"Tên môn học/Mô đun: {sub?.Name ?? "Thực tập tham quan trải nghiệm thực tế"} — Số tín chỉ: {sub?.Credits ?? 3}"
            ],
            Table = dt,
            FooterNotes = [$"Danh sách gồm {students.Count} học sinh."],
            SignDateText = signDate,
            Signatures =
            [
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName),
                new("TRƯỞNG KHOA", "(Ký, ghi rõ họ tên)", settings.DepartmentHeadName),
                new("GIÁO VIÊN HƯỚNG DẪN", "(Ký, ghi rõ họ tên)", sub?.TeacherName ?? "")
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildTongHopHocKy(SchoolClass sc, string? semester, AppSettings settings, string signDate)
    {
        var report = GradeCalculator.BuildSemesterSynthesis(sc, semester);
        var cols = new List<string> { "TT", "Mã số HS, SV", "Họ đệm", "Tên", "GT", "Năm sinh" };

        foreach (var sub in report.Subjects)
        {
            var shortSub = sub.Name.Length > 18 ? sub.Name[..18] : sub.Name;
            cols.Add($"{shortSub} ({sub.Credits}TC) - KT");
            cols.Add($"{shortSub} - Thi");
            cols.Add($"{shortSub} - Đ.MH");
        }

        cols.AddRange(["TBC học tập", "XL học tập", "XL HK", "TL, HL (ĐVHT)", "Ghi chú"]);
        var dt = CreateTable(cols.ToArray());

        foreach (var row in report.Rows)
        {
            var values = new List<object?>
            {
                row.Index,
                row.Student.StudentCode,
                row.Student.FirstName,
                row.Student.LastName,
                row.Student.Gender,
                row.Student.BirthDate
            };

            foreach (var sub in report.Subjects)
            {
                row.SubjectGrades.TryGetValue(sub.Id, out var g);
                values.Add(Fmt(g?.TestAverage));
                values.Add(Fmt(g?.EffectiveExamScore));
                values.Add(Fmt(g?.EffectiveFinalScore));
            }

            values.Add(Fmt(row.SemesterGpa));
            values.Add(row.AcademicRank);
            values.Add(row.ConductRank);
            values.Add(row.RetakeCredits > 0 ? Fmt(row.RetakeCredits) : "");
            values.Add(row.Note);
            dt.Rows.Add(values.ToArray());
        }

        var statLines = new List<string>
        {
            $"Tổng số danh sách học kỳ: {report.Rows.Count} học sinh (Số HS dự xét xếp loại: {report.EvaluatedStudentCount} HS — Tổng tín chỉ: {report.TotalCredits})."
        };
        var statSummary = string.Join("   |   ", report.ClassificationStats.Select(st => $"{st.RankCode}: {st.Count} ({st.Percentage:F2}%)"));
        statLines.Add($"Thống kê XLHT:   {statSummary}");

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN",
            SubtitleLines =
            [
                $"LỚP: {sc.Name.ToUpperInvariant()}",
                $"{report.SemesterTitle} — Khóa học {sc.AcademicYears}"
            ],
            Table = dt,
            FooterNotes = statLines,
            SignDateText = signDate,
            Signatures =
            [
                new("CB TỔNG HỢP", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("KT. TRƯỞNG PHÒNG ĐÀO TẠO", "PHÓ TRƯỞNG PHÒNG", settings.TrainingHeadName),
                new("KT. HIỆU TRƯỞNG", "PHÓ HIỆU TRƯỞNG", settings.VicePrincipalName)
            ],
            IsLandscape = true
        };
    }

    private static GeneratedReportDocument BuildDanhSachThiLai(SchoolClass sc, string? semester, AppSettings settings, string signDate)
    {
        var report = GradeCalculator.BuildSemesterSynthesis(sc, semester);
        var dt = CreateTable("TT", "Mã số HS, SV", "Họ và tên", "Ngày sinh", "Điểm KT", "Điểm Thi L1", "Điểm TK L1", "Ghi chú");

        if (report.RetakeGroups.Count == 0)
        {
            dt.Rows.Add("-", "-", "Không có học sinh nào phải thi lại trong học kỳ này.", "", "", "", "", "");
        }
        else
        {
            foreach (var grp in report.RetakeGroups)
            {
                dt.Rows.Add(grp.RomanIndex, grp.Subject.Name, "", "", "", "", "", $"{grp.Students.Count} HS thi lại");
                int idx = 1;
                foreach (var (st, gr) in grp.Students)
                {
                    dt.Rows.Add(idx++, st.StudentCode, st.FullName, st.BirthDate,
                        Fmt(gr.TestAverage), Fmt(gr.Exam1), Fmt(gr.Summary1), gr.Note);
                }
            }
        }

        int totalInstances = report.RetakeGroups.Sum(g => g.Students.Count);

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = $"DANH SÁCH HỌC SINH THI LẠI ({report.SemesterTitle.ToUpperInvariant()})",
            SubtitleLines = [$"Lớp: {sc.Name} — Khóa học: {sc.AcademicYears}"],
            Table = dt,
            FooterNotes = [$"Tổng cộng: {report.RetakeGroups.Count} môn học có học sinh thi lại ({totalInstances} lượt thi lại)."],
            SignDateText = signDate,
            Signatures =
            [
                new("NGƯỜI LẬP BIỂU", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName)
            ],
            IsLandscape = false
        };
    }

    private static GeneratedReportDocument BuildFile1Preview(SchoolClass sc, SubjectModule? sub, AppSettings settings, string signDate)
    {
        var dt = CreateTable("Mã SV", "Họ đệm", "Tên", "Ngày sinh", "HS 11", "HS 12", "HS 13", "HS 14", "HS 21", "HS 22", "HS 23", "HS 24", "HS 25", "HS 26", "TBKT", "Thi 1", "Thi 2", "Thi 3", "Lần 1", "Lần 2", "Lần 3", "Lần học");
        foreach (var s in sc.Students)
        {
            var g = FindGrade(sub, s.StudentCode);
            dt.Rows.Add(s.StudentCode, s.FirstName, s.LastName, s.BirthDate,
                Fmt(g.Mark11), Fmt(g.Mark12), Fmt(g.Mark13), Fmt(g.Mark14),
                Fmt(g.Mark21), Fmt(g.Mark22), Fmt(g.Mark23), Fmt(g.Mark24), Fmt(g.Mark25), Fmt(g.Mark26),
                Fmt(g.TestAverage), Fmt(g.Exam1), Fmt(g.Exam2), Fmt(g.Exam3),
                Fmt(g.Summary1), Fmt(g.Summary2), Fmt(g.Summary3), g.AttemptCount.ToString());
        }

        var codePart = !string.IsNullOrWhiteSpace(sc.ClassCode) ? sc.ClassCode : ExcelImportService.BuildClassAcronym(sc.Name);
        var subPart = sub?.DisplayCodeAndName ?? "...";

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = $"BẢNG ĐIỂM MÔN {subPart.ToUpperInvariant()} _ LỚP {codePart.ToUpperInvariant()}",
            SubtitleLines = [$"Lớp: {sc.Name} — Niên học: {sub?.AcademicYear ?? sc.AcademicYears} — {sub?.Semester ?? "Học kỳ 1"}"],
            Table = dt,
            FooterNotes = [$"Tổng số: {sc.Students.Count} học viên (Khi xuất Excel sẽ bao gồm đầy đủ 30 cột chuẩn BẢNG ĐIỂM MÔN)."],
            SignDateText = signDate,
            Signatures =
            [
                new("PHÒNG ĐÀO TẠO", "(Ký, ghi rõ họ tên)", settings.TrainingHeadName),
                new("NGƯỜI LẬP BIỂU", "(Ký, ghi rõ họ tên)", settings.CompilerName)
            ],
            IsLandscape = true
        };
    }

    private static GeneratedReportDocument BuildFile3Preview(SchoolClass sc, AppSettings settings, string signDate)
    {
        var dt = CreateTable("Mã SV", "Họ đệm", "Tên", "Giới tính", "Ngày sinh", "Dân tộc", "Điện thoại", "Hộ khẩu thường trú", "Tên mẹ", "Tên cha", "Trạng thái", "Xếp loại", "TCB");
        foreach (var s in sc.Students)
        {
            dt.Rows.Add(s.StudentCode, s.FirstName, s.LastName, s.Gender, s.BirthDate, s.Ethnicity, s.Phone,
                s.PermanentAddress, s.MotherName, s.FatherName, s.Status, s.OverallClassification, Fmt(s.OverallGpa));
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "DANH SÁCH HỌC VIÊN (MẪU CHUẨN 51 CỘT)",
            SubtitleLines = [$"Lớp: {sc.Name}"],
            Table = dt,
            FooterNotes = [$"Tổng số: {sc.Students.Count} học viên (Khi xuất Excel sẽ xuất đầy đủ 51 cột chuẩn HỒ SƠ SINH VIÊN)."],
            SignDateText = signDate,
            Signatures = [],
            IsLandscape = true
        };
    }

    private static GeneratedReportDocument BuildTongKetToanKhoaPreview(SchoolClass sc, AppSettings settings, string signDate)
    {
        var ordered = sc.Subjects.OrderBy(s => SemesterCatalog.GetSemesterNumber(s.Semester)).ToList();
        var regularSubs = ordered.Where(s => !GradeCalculator.IsConditionalCertificateSubject(s)).ToList();
        var condSubs = ordered.Where(GradeCalculator.IsConditionalCertificateSubject).ToList();
        var activeStudents = sc.Students.Where(s => string.IsNullOrWhiteSpace(s.DropoutFromSemester)).ToList();
        double totalCr = regularSubs
            .Where(s => !s.ExcludeFromSummary)
            .Sum(s => s.Credits > 0 ? s.Credits : 1.0);

        var cols = new List<string> { "TT", "MÃ SV", "Họ và tên", "Năm sinh", "Giới tính", "Dân tộc", "Nơi TT mới" };
        foreach (var s in regularSubs) cols.Add($"{s.Name} ({s.Credits:0.#}TC)");
        cols.AddRange(["Điểm TBC TK", "Xếp loại HTTK", "Xếp loại HKTK"]);
        foreach (var cs in condSubs) cols.Add(cs.Name);
        cols.Add("Ghi chú");

        var dt = CreateTable(cols.ToArray());
        int tt = 1;
        foreach (var st in activeStudents)
        {
            var vals = new List<object?> { tt++, st.StudentCode, st.FullName, st.BirthDate, st.Gender, st.Ethnicity, st.PermanentAddress };
            double wSum = 0;
            bool hasScore = false;
            foreach (var s in regularSubs)
            {
                var eff = FindGrade(s, st.StudentCode).EffectiveFinalScore;
                vals.Add(Fmt(eff));
                if (eff.HasValue && !s.ExcludeFromSummary)
                {
                    hasScore = true;
                    wSum += eff.Value * (s.Credits > 0 ? s.Credits : 1.0);
                }
            }
            double? gpa = (hasScore && totalCr > 0) ? Math.Round(wSum / totalCr, 1, MidpointRounding.AwayFromZero) : st.OverallGpa;
            vals.Add(Fmt(gpa));
            vals.Add(GradeCalculator.ClassifyCourseTotalGpa(gpa));
            vals.Add(string.IsNullOrWhiteSpace(st.ConductGrade) ? "Tốt" : st.ConductGrade);
            foreach (var cs in condSubs) vals.Add(Fmt(FindGrade(cs, st.StudentCode).EffectiveFinalScore));
            vals.Add(st.Note);
            dt.Rows.Add(vals.ToArray());
        }

        return new GeneratedReportDocument
        {
            GoverningBody = settings.GoverningBody,
            SchoolName = settings.SchoolName,
            ReportTitle = "BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN TOÀN KHÓA (SHEET TK)",
            SubtitleLines = [$"Lớp: {sc.Name} — Khóa học: {sc.AcademicYears} — Tổng tín chỉ tích lũy: {totalCr:0.#} TC"],
            Table = dt,
            FooterNotes = [$"Tổng số: {activeStudents.Count} sinh viên (đã loại trừ {sc.Students.Count - activeStudents.Count} học viên bị Flag nghỉ học). Khi xuất Excel sẽ có đầy đủ 12 cột hồ sơ, dòng STT môn (dòng 7) và dòng Tín chỉ từng môn (dòng 8)."],
            SignDateText = signDate,
            Signatures =
            [
                new("CB TỔNG HỢP", "(Ký, ghi rõ họ tên)", settings.CompilerName),
                new("KT. TRƯỞNG PHÒNG ĐÀO TẠO", "PHÓ TRƯỞNG PHÒNG", settings.TrainingHeadName),
                new("KT. HIỆU TRƯỞNG", "PHÓ HIỆU TRƯỞNG", settings.VicePrincipalName)
            ],
            IsLandscape = true
        };
    }

    private static DataTable CreateTable(params string[] columns)
    {
        var dt = new DataTable();
        foreach (var c in columns)
            dt.Columns.Add(c, typeof(string));
        return dt;
    }

    private static StudentSubjectGrade FindGrade(SubjectModule? sub, string code)
        => sub?.Grades.FirstOrDefault(x => x.StudentCode.Equals(code, StringComparison.OrdinalIgnoreCase))
           ?? new StudentSubjectGrade { StudentCode = code };

    private static string Fmt(double? val)
        => val.HasValue ? val.Value.ToString("0.#", System.Globalization.CultureInfo.InvariantCulture) : string.Empty;

    private static string FirstNonEmpty(string? a, string? b)
        => !string.IsNullOrWhiteSpace(a) ? a : (b ?? string.Empty);
}
