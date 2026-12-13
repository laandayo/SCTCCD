using System.Globalization;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed record BindableFieldDescriptor(string Key, string DisplayName, string Group);

public static class FieldCatalog
{
    public static IReadOnlyList<BindableFieldDescriptor> StudentFields { get; } =
    [
        // Thứ tự & Phòng thi
        new("STT", "Số thứ tự (TT / STT)", "1. Thứ tự & Phòng thi"),
        new("SBD", "Số báo danh (SBD)", "1. Thứ tự & Phòng thi"),
        new("StudentCode", "Mã số HS, SV (Mã SV)", "1. Thứ tự & Phòng thi"),
        new("PaperSheets", "Số tờ giấy thi", "1. Thứ tự & Phòng thi"),
        new("SealCode", "Số phách", "1. Thứ tự & Phòng thi"),
        new("QuestionCode", "Đề số", "1. Thứ tự & Phòng thi"),

        // Thông tin cá nhân (File 3)
        new("FirstName", "Họ đệm", "2. Hồ sơ cá nhân"),
        new("LastName", "Tên", "2. Hồ sơ cá nhân"),
        new("FullName", "Họ và tên đầy đủ", "2. Hồ sơ cá nhân"),
        new("Gender", "Giới tính (Nam / Nữ)", "2. Hồ sơ cá nhân"),
        new("GenderCode", "Mã giới tính (1. Nam, 0. Nữ)", "2. Hồ sơ cá nhân"),
        new("BirthDate", "Ngày tháng năm sinh (dd/MM/yyyy)", "2. Hồ sơ cá nhân"),
        new("BirthDay", "Ngày sinh (dd)", "2. Hồ sơ cá nhân"),
        new("BirthMonth", "Tháng sinh (MM)", "2. Hồ sơ cá nhân"),
        new("BirthYear", "Năm sinh (yyyy)", "2. Hồ sơ cá nhân"),
        new("Ethnicity", "Dân tộc", "2. Hồ sơ cá nhân"),
        new("Religion", "Tôn giáo", "2. Hồ sơ cá nhân"),
        new("IdCardNumber", "Số CMND / CCCD", "2. Hồ sơ cá nhân"),
        new("Phone", "Số điện thoại", "2. Hồ sơ cá nhân"),
        new("PermanentAddress", "Hộ khẩu thường trú", "2. Hồ sơ cá nhân"),
        new("ContactAddress", "Địa chỉ liên lạc", "2. Hồ sơ cá nhân"),
        new("Province", "Tỉnh / Thành phố", "2. Hồ sơ cá nhân"),
        new("District", "Quận / Huyện / Xã / Phường", "2. Hồ sơ cá nhân"),
        new("MotherName", "Họ tên mẹ", "2. Hồ sơ cá nhân"),
        new("MotherPhone", "Điện thoại mẹ", "2. Hồ sơ cá nhân"),
        new("FatherName", "Họ tên cha", "2. Hồ sơ cá nhân"),
        new("FatherPhone", "Điện thoại cha", "2. Hồ sơ cá nhân"),

        // Tuyển sinh & Lớp học (File 3)
        new("ClassName", "Tên lớp học", "3. Tuyển sinh & Trạng thái"),
        new("EducationLevel", "Bậc đào tạo", "3. Tuyển sinh & Trạng thái"),
        new("GraduationSystem", "Hệ tốt nghiệp (THCS / THPT)", "3. Tuyển sinh & Trạng thái"),
        new("HighSchoolName", "Nơi tốt nghiệp / Trường THPT", "3. Tuyển sinh & Trạng thái"),
        new("GraduationYear", "Năm tốt nghiệp", "3. Tuyển sinh & Trạng thái"),
        new("AdmissionScore1", "Điểm xét tuyển 1 (Toán / ĐM1)", "3. Tuyển sinh & Trạng thái"),
        new("AdmissionScore2", "Điểm xét tuyển 2 (Văn / ĐM2)", "3. Tuyển sinh & Trạng thái"),
        new("AdmissionTotal", "Tổng điểm xét tuyển", "3. Tuyển sinh & Trạng thái"),
        new("AdmissionsOfficer", "Cán bộ tuyển sinh (CBTS)", "3. Tuyển sinh & Trạng thái"),
        new("Status", "Trạng thái học sinh (Đang học / Thôi học...)", "3. Tuyển sinh & Trạng thái"),
        new("StudentNote", "Ghi chú hồ sơ", "3. Tuyển sinh & Trạng thái"),

        // Điểm môn học chi tiết (Mẫu Danh sách điểm 30 cột)
        new("Mark11", "Điểm Hệ số 1 - HS 11", "4. Điểm môn học đang chọn"),
        new("Mark12", "Điểm Hệ số 1 - HS 12", "4. Điểm môn học đang chọn"),
        new("Mark13", "Điểm Hệ số 1 - HS 13", "4. Điểm môn học đang chọn"),
        new("Mark14", "Điểm Hệ số 1 - HS 14", "4. Điểm môn học đang chọn"),
        new("Mark21", "Điểm Hệ số 2 - HS 21", "4. Điểm môn học đang chọn"),
        new("Mark22", "Điểm Hệ số 2 - HS 22", "4. Điểm môn học đang chọn"),
        new("Mark23", "Điểm Hệ số 2 - HS 23", "4. Điểm môn học đang chọn"),
        new("Mark24", "Điểm Hệ số 2 - HS 24", "4. Điểm môn học đang chọn"),
        new("Mark25", "Điểm Hệ số 2 - HS 25", "4. Điểm môn học đang chọn"),
        new("Mark26", "Điểm Hệ số 2 - HS 26", "4. Điểm môn học đang chọn"),
        new("TestAverage", "Điểm TB kiểm tra (TBKT)", "4. Điểm môn học đang chọn"),
        new("AbsencePercent", "Tỷ lệ giờ vắng mặt (%)", "4. Điểm môn học đang chọn"),
        new("Eligibility", "Điều kiện dự thi (Đủ / Không đủ)", "4. Điểm môn học đang chọn"),
        new("WrittenScore", "Điểm thi Viết", "4. Điểm môn học đang chọn"),
        new("OralScore", "Điểm thi Vấn đáp", "4. Điểm môn học đang chọn"),
        new("SupervisorScore", "Điểm GV hướng dẫn chấm", "4. Điểm môn học đang chọn"),
        new("EnterpriseScore", "Điểm Doanh nghiệp chấm", "4. Điểm môn học đang chọn"),
        new("Exam1", "Điểm thi hết môn - Thi 1", "4. Điểm môn học đang chọn"),
        new("Exam1Words", "Điểm thi Lần 1 bằng chữ", "4. Điểm môn học đang chọn"),
        new("Exam2", "Điểm thi hết môn - Thi 2", "4. Điểm môn học đang chọn"),
        new("Exam3", "Điểm thi hết môn - Thi 3", "4. Điểm môn học đang chọn"),
        new("Summary1", "Điểm tổng kết môn - Lần 1 (TKM)", "4. Điểm môn học đang chọn"),
        new("Summary1Words", "Điểm tổng kết môn bằng chữ", "4. Điểm môn học đang chọn"),
        new("Summary2", "Điểm tổng kết môn - Lần 2", "4. Điểm môn học đang chọn"),
        new("Summary3", "Điểm tổng kết môn - Lần 3", "4. Điểm môn học đang chọn"),
        new("AttemptCount", "Lần học", "4. Điểm môn học đang chọn"),
        new("GradeNote", "Ghi chú điểm môn học", "4. Điểm môn học đang chọn"),

        // Tổng hợp học kỳ / Toàn khóa
        new("SemesterGpa", "Điểm TBC học tập học kỳ", "5. Tổng hợp học kỳ"),
        new("AcademicRank", "Xếp loại học tập (XS/Giỏi/Khá/TB/Yếu)", "5. Tổng hợp học kỳ"),
        new("ConductRank", "Xếp loại rèn luyện / hạnh kiểm", "5. Tổng hợp học kỳ"),
        new("RetakeCredits", "Số tín chỉ thi lại / học lại", "5. Tổng hợp học kỳ"),
        new("Empty", "(Để trống - Cột ký tên / điền tay)", "6. Khác")
    ];

    public static IReadOnlyList<(string Tag, string Description)> DocumentPlaceholders { get; } =
    [
        ("{{GoverningBody}}", "Cơ quan chủ quản (UBND Tỉnh...)"),
        ("{{SchoolName}}", "Tên trường đào tạo"),
        ("{{ProvinceName}}", "Tên tỉnh/thành phố (ngày ký)"),
        ("{{ClassName}}", "Tên lớp học đang chọn"),
        ("{{ClassCode}}", "Mã lớp ngắn gọn"),
        ("{{CohortLabel}}", "Khóa (ví dụ: Khóa 29)"),
        ("{{AcademicYears}}", "Niên khóa (ví dụ: 2025 - 2027)"),
        ("{{MajorName}}", "Tên ngành / nghề đào tạo"),
        ("{{DecisionNumber}}", "Số quyết định biên chế lớp"),
        ("{{Semester}}", "Tên học kỳ đang chọn"),
        ("{{SubjectName}}", "Tên môn học / mô đun"),
        ("{{Credits}}", "Số tín chỉ môn học"),
        ("{{TotalHours}}", "Tổng số giờ môn học"),
        ("{{TheoryHours}}", "Số giờ lý thuyết (LT)"),
        ("{{PracticeHours}}", "Số giờ thực hành (TH)"),
        ("{{TeacherName}}", "Họ tên giảng viên giảng dạy"),
        ("{{ExamDate}}", "Ngày thi kết thúc môn"),
        ("{{ExamRoom}}", "Địa điểm / Phòng thi"),
        ("{{TotalStudents}}", "Tổng số học sinh trong danh sách"),
        ("{{PrincipalName}}", "Họ tên Hiệu trưởng"),
        ("{{VicePrincipalName}}", "Họ tên Phó Hiệu trưởng"),
        ("{{TrainingHeadName}}", "Họ tên Trưởng/Phó Phòng Đào tạo"),
        ("{{DepartmentHeadName}}", "Họ tên Trưởng khoa"),
        ("{{CompilerName}}", "Họ tên Người lập biểu"),
        ("{{TodayDateLine}}", "Dòng ngày tháng năm hiện tại (Tỉnh, ngày ... tháng ... năm ...)")
    ];

    public static object? ResolveFieldValue(
        string fieldKey,
        int stt,
        int sbd,
        StudentProfile student,
        StudentSubjectGrade? grade,
        SemesterStudentSummary? semSummary,
        AppSettings settings)
    {
        return fieldKey switch
        {
            "STT" => stt,
            "SBD" => grade?.ExamNumber ?? sbd,
            "StudentCode" => student.StudentCode,
            "PaperSheets" => grade?.PaperSheets ?? string.Empty,
            "SealCode" => grade?.SealCode ?? string.Empty,
            "QuestionCode" => grade?.QuestionCode ?? string.Empty,

            "FirstName" => student.FirstName,
            "LastName" => student.LastName,
            "FullName" => student.FullName,
            "Gender" => student.Gender,
            "GenderCode" => student.GenderNumericCode,
            "BirthDate" => student.BirthDate,
            "BirthDay" => student.BirthDay,
            "BirthMonth" => student.BirthMonth,
            "BirthYear" => student.BirthYear,
            "Ethnicity" => student.Ethnicity,
            "Religion" => student.Religion,
            "IdCardNumber" => student.IdCardNumber,
            "Phone" => student.Phone,
            "PermanentAddress" => student.PermanentAddress,
            "ContactAddress" => student.ContactAddress,
            "Province" => student.Province,
            "District" => student.District,
            "MotherName" => student.MotherName,
            "MotherPhone" => student.MotherPhone,
            "FatherName" => student.FatherName,
            "FatherPhone" => student.FatherPhone,

            "ClassName" => student.ClassName,
            "EducationLevel" => student.EducationLevel,
            "GraduationSystem" => student.GraduationSystem,
            "HighSchoolName" => student.HighSchoolName,
            "GraduationYear" => student.GraduationYear,
            "AdmissionScore1" => student.AdmissionScore1,
            "AdmissionScore2" => student.AdmissionScore2,
            "AdmissionTotal" => (student.AdmissionScore1.HasValue || student.AdmissionScore2.HasValue)
                ? (student.AdmissionScore1 ?? 0) + (student.AdmissionScore2 ?? 0) + (student.AdmissionScore3 ?? 0)
                : null,
            "AdmissionsOfficer" => student.AdmissionsOfficer,
            "Status" => student.Status,
            "StudentNote" => student.Note,

            "Mark11" => grade?.Mark11,
            "Mark12" => grade?.Mark12,
            "Mark13" => grade?.Mark13,
            "Mark14" => grade?.Mark14,
            "Mark21" => grade?.Mark21,
            "Mark22" => grade?.Mark22,
            "Mark23" => grade?.Mark23,
            "Mark24" => grade?.Mark24,
            "Mark25" => grade?.Mark25,
            "Mark26" => grade?.Mark26,
            "TestAverage" => grade?.TestAverage,
            "AbsencePercent" => grade is not null && grade.AbsencePercent > 0 ? grade.AbsencePercent : null,
            "Eligibility" => grade is not null
                ? GradeCalculator.GetEligibilityLabel(grade, student, settings.MinEligibleTestAverage, settings.MaxAllowedAbsencePercent)
                : string.Empty,
            "WrittenScore" => grade?.WrittenScore,
            "OralScore" => grade?.OralScore,
            "SupervisorScore" => grade?.SupervisorScore,
            "EnterpriseScore" => grade?.EnterpriseScore,
            "Exam1" => grade?.Exam1,
            "Exam1Words" => GradeCalculator.ScoreToVietnameseWords(grade?.Exam1),
            "Exam2" => grade?.Exam2,
            "Exam3" => grade?.Exam3,
            "Summary1" => grade?.Summary1,
            "Summary1Words" => GradeCalculator.ScoreToVietnameseWords(grade?.Summary1),
            "Summary2" => grade?.Summary2,
            "Summary3" => grade?.Summary3,
            "AttemptCount" => grade?.AttemptCount,
            "GradeNote" => !string.IsNullOrWhiteSpace(grade?.Note) ? grade!.Note : student.Note,

            "SemesterGpa" => semSummary?.SemesterGpa ?? student.OverallGpa,
            "AcademicRank" => !string.IsNullOrWhiteSpace(semSummary?.AcademicRank) ? semSummary!.AcademicRank : student.OverallClassification,
            "ConductRank" => !string.IsNullOrWhiteSpace(semSummary?.ConductRank) ? semSummary!.ConductRank : student.ConductGrade,
            "RetakeCredits" => semSummary is not null && semSummary.RetakeCredits > 0 ? semSummary.RetakeCredits : null,
            "Empty" => string.Empty,
            _ => student.ExtraFields.TryGetValue(fieldKey, out var extra) ? extra : string.Empty
        };
    }

    public static string ReplacePlaceholders(
        string templateText,
        SchoolClass schoolClass,
        SubjectModule? subject,
        string? semester,
        int totalStudents,
        AppSettings settings)
    {
        if (string.IsNullOrEmpty(templateText)) return string.Empty;
        var now = DateTime.Now;
        var dateLine = $"{settings.ProvinceName}, ngày {now:dd} tháng {now:MM} năm {now:yyyy}";

        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["{{GoverningBody}}"] = settings.GoverningBody,
            ["{{SchoolName}}"] = settings.SchoolName,
            ["{{ProvinceName}}"] = settings.ProvinceName,
            ["{{ClassName}}"] = schoolClass.Name,
            ["{{ClassCode}}"] = schoolClass.ClassCode,
            ["{{CohortLabel}}"] = schoolClass.CohortLabel,
            ["{{AcademicYears}}"] = schoolClass.AcademicYears,
            ["{{MajorName}}"] = schoolClass.MajorName,
            ["{{DecisionNumber}}"] = schoolClass.DecisionNumber,
            ["{{Semester}}"] = semester ?? subject?.Semester ?? "Học kỳ I",
            ["{{SubjectName}}"] = subject?.Name ?? string.Empty,
            ["{{Credits}}"] = subject?.Credits.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
            ["{{TotalHours}}"] = subject?.TotalHours.ToString() ?? string.Empty,
            ["{{TheoryHours}}"] = subject?.TheoryHours.ToString() ?? string.Empty,
            ["{{PracticeHours}}"] = subject?.PracticeHours.ToString() ?? string.Empty,
            ["{{TeacherName}}"] = !string.IsNullOrWhiteSpace(subject?.TeacherName) ? subject!.TeacherName : schoolClass.HomeroomTeacher,
            ["{{ExamDate}}"] = subject?.ExamDate ?? string.Empty,
            ["{{ExamRoom}}"] = subject?.ExamRoom ?? string.Empty,
            ["{{TotalStudents}}"] = totalStudents.ToString(),
            ["{{PrincipalName}}"] = settings.PrincipalName,
            ["{{VicePrincipalName}}"] = settings.VicePrincipalName,
            ["{{TrainingHeadName}}"] = settings.TrainingHeadName,
            ["{{DepartmentHeadName}}"] = settings.DepartmentHeadName,
            ["{{CompilerName}}"] = settings.CompilerName,
            ["{{TodayDateLine}}"] = dateLine
        };

        var output = templateText;
        foreach (var (tag, val) in map)
        {
            output = output.Replace(tag, val, StringComparison.OrdinalIgnoreCase);
        }
        return output;
    }
}
