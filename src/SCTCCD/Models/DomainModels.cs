using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;

namespace SCTCCD.Models;

public sealed record SemesterOption(
    int Number,
    string CanonicalName,
    string ShortTabName,
    string OfficialHeaderTitle);

public static class SemesterCatalog
{
    public static IReadOnlyList<SemesterOption> All { get; } =
    [
        new(1, "Học kỳ 1 (Năm thứ 1)", "Kỳ 1", "Học kì 1 (Năm thứ 1)"),
        new(2, "Học kỳ 2 (Năm thứ 1)", "Kỳ 2", "Học kì 2 (Năm thứ 1)"),
        new(3, "Học kỳ 3 (HK1 - Năm thứ 2)", "Kỳ 3", "Học kì 1 (Năm thứ 2)"),
        new(4, "Học kỳ 4 (HK2 - Năm thứ 2)", "Kỳ 4", "Học kì 2 (Năm thứ 2)"),
        new(5, "Học kỳ 5 (HK1 - Năm thứ 3)", "Kỳ 5", "Học kì 1 (Năm thứ 3)"),
        new(6, "Học kỳ 6 (Thực tập / Tốt nghiệp)", "Kỳ 6", "Học kì 2 (Năm thứ 3)")
    ];

    public static IReadOnlyList<string> DropoutChoices { get; } =
    [
        "Đang học đủ các kỳ",
        "Bỏ học từ Kỳ 1",
        "Bỏ học từ Kỳ 2",
        "Bỏ học từ Kỳ 3",
        "Bỏ học từ Kỳ 4",
        "Bỏ học từ Kỳ 5",
        "Bỏ học từ Kỳ 6"
    ];

    public static int GetSemesterNumber(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return 0;
        var s = raw.Trim();

        // Kiểm tra khớp trực tiếp theo số kỳ tường minh: "Kỳ 1..6", "Học kỳ 1..6", "HỌC KÌ 1..6", "Bỏ học từ Kỳ 2"
        for (int n = 1; n <= 6; n++)
        {
            if (s.Contains($"Kỳ {n}", StringComparison.OrdinalIgnoreCase) ||
                s.Contains($"Kì {n}", StringComparison.OrdinalIgnoreCase) ||
                s.Contains($"HK{n}", StringComparison.OrdinalIgnoreCase) ||
                s.Contains($"HK {n}", StringComparison.OrdinalIgnoreCase))
            {
                // Lưu ý: "Học kì 1 (Năm thứ 2)" thực chất là Kỳ 3, "Học kì 2 (Năm thứ 2)" là Kỳ 4!
                if (n == 1 && (s.Contains("Năm thứ 2", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ hai", StringComparison.OrdinalIgnoreCase)))
                    return 3;
                if (n == 2 && (s.Contains("Năm thứ 2", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ hai", StringComparison.OrdinalIgnoreCase)))
                    return 4;
                if (n == 1 && (s.Contains("Năm thứ 3", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ ba", StringComparison.OrdinalIgnoreCase)))
                    return 5;
                if (n == 2 && (s.Contains("Năm thứ 3", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ ba", StringComparison.OrdinalIgnoreCase)))
                    return 6;
                return n;
            }
        }

        // Khớp số La Mã: Học kỳ I / Học kỳ II kèm Năm thứ nhất / Năm thứ hai
        bool isYear2 = s.Contains("Năm thứ hai", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ 2", StringComparison.OrdinalIgnoreCase);
        bool isYear3 = s.Contains("Năm thứ ba", StringComparison.OrdinalIgnoreCase) || s.Contains("Năm thứ 3", StringComparison.OrdinalIgnoreCase);

        if (s.Contains("Học kỳ II", StringComparison.OrdinalIgnoreCase) || s.Contains("Học kì II", StringComparison.OrdinalIgnoreCase))
            return isYear3 ? 6 : (isYear2 ? 4 : 2);
        if (s.Contains("Học kỳ I", StringComparison.OrdinalIgnoreCase) || s.Contains("Học kì I", StringComparison.OrdinalIgnoreCase))
            return isYear3 ? 5 : (isYear2 ? 3 : 1);

        if (s.Contains("Thực tập", StringComparison.OrdinalIgnoreCase) || s.Contains("Tốt nghiệp", StringComparison.OrdinalIgnoreCase))
            return 6;

        return 0;
    }

    public static string NormalizeSemester(string? raw)
    {
        int num = GetSemesterNumber(raw);
        if (num >= 1 && num <= All.Count)
            return All[num - 1].CanonicalName;
        return string.IsNullOrWhiteSpace(raw) ? All[0].CanonicalName : raw.Trim();
    }

    public static string GetShortTabName(string? raw)
    {
        int num = GetSemesterNumber(raw);
        if (num >= 1 && num <= All.Count)
            return All[num - 1].ShortTabName;
        return string.IsNullOrWhiteSpace(raw) ? "Kỳ 1" : raw.Trim();
    }

    public static string GetOfficialHeaderTitle(string? raw)
    {
        int num = GetSemesterNumber(raw);
        if (num >= 1 && num <= All.Count)
            return All[num - 1].OfficialHeaderTitle;
        return string.IsNullOrWhiteSpace(raw) ? "Học kì 1 (Năm thứ 1)" : raw.Trim();
    }

    public static bool AreSameSemester(string? semA, string? semB)
    {
        int nA = GetSemesterNumber(semA);
        int nB = GetSemesterNumber(semB);
        if (nA > 0 && nB > 0) return nA == nB;
        return string.Equals(semA?.Trim(), semB?.Trim(), StringComparison.OrdinalIgnoreCase);
    }
}

public static partial class CohortCatalogHelper
{
    [GeneratedRegex(@"(?:^|[\s_\-,])(?:khoa)\s*(\d{1,3})\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex WordKhoaRegex();

    [GeneratedRegex(@"k(\d{1,3})(?=[a-z]|\b)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex ShortKRegex();

    public static Dictionary<string, string> CreateDefaultCohortYearMap() => new(StringComparer.OrdinalIgnoreCase)
    {
        ["Khóa 26"] = "2022 - 2024",
        ["Khóa 27"] = "2023 - 2025",
        ["Khóa 28"] = "2024 - 2026",
        ["Khóa 29"] = "2025 - 2027",
        ["Khóa 30"] = "2026 - 2028"
    };

    public static string ExtractCohortLabel(string? classNameOrCode)
    {
        if (string.IsNullOrWhiteSpace(classNameOrCode))
            return string.Empty;

        var folded = FoldBasicAscii(classNameOrCode);
        var m = WordKhoaRegex().Match(folded);
        if (m.Success)
            return FormatCohortNumber(m.Groups[1].Value);

        var mk = ShortKRegex().Match(folded);
        if (mk.Success)
            return FormatCohortNumber(mk.Groups[1].Value);

        return string.Empty;
    }

    public static string NormalizeCohortLabel(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var extracted = ExtractCohortLabel(raw);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        var digits = new string(raw.Where(char.IsDigit).ToArray());
        return digits.Length > 0 ? FormatCohortNumber(digits) : raw.Trim();
    }

    public static string ResolveAcademicYearsForCohort(string? cohortLabel, IDictionary<string, string>? customMap = null)
    {
        var norm = NormalizeCohortLabel(cohortLabel);
        if (string.IsNullOrWhiteSpace(norm))
            return "2025 - 2027";

        if (customMap is not null)
        {
            foreach (var kv in customMap)
            {
                if (string.Equals(NormalizeCohortLabel(kv.Key), norm, StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(kv.Value))
                {
                    return kv.Value.Trim();
                }
            }
        }

        var digits = new string(norm.Where(char.IsDigit).ToArray());
        if (int.TryParse(digits, out int num) && num >= 10 && num <= 99)
        {
            int startYear = 1996 + num; // Khóa 28 -> 2024 - 2026, Khóa 29 -> 2025 - 2027
            return $"{startYear} - {startYear + 2}";
        }

        return "2025 - 2027";
    }

    public static int BulkApplyCohortAndYears(
        IEnumerable<SchoolClass> classes,
        IDictionary<string, string>? customMap = null,
        bool detectFromNameFirst = true)
    {
        int updated = 0;
        foreach (var sc in classes)
        {
            string prevCohort = sc.CohortLabel;
            string prevYears = sc.AcademicYears;

            string detected = ExtractCohortLabel(sc.Name);
            if (string.IsNullOrWhiteSpace(detected))
                detected = ExtractCohortLabel(sc.ClassCode);

            if (detectFromNameFirst && !string.IsNullOrWhiteSpace(detected))
                sc.CohortLabel = detected;
            else if (string.IsNullOrWhiteSpace(sc.CohortLabel) && !string.IsNullOrWhiteSpace(detected))
                sc.CohortLabel = detected;
            else
                sc.CohortLabel = NormalizeCohortLabel(sc.CohortLabel);

            if (!string.IsNullOrWhiteSpace(sc.CohortLabel))
            {
                sc.AcademicYears = ResolveAcademicYearsForCohort(sc.CohortLabel, customMap);
            }

            if (!string.Equals(prevCohort, sc.CohortLabel, StringComparison.Ordinal) ||
                !string.Equals(prevYears, sc.AcademicYears, StringComparison.Ordinal))
            {
                sc.IsDirtyForSql = true;
                sc.LastModifiedUtc = DateTime.UtcNow;
                updated++;
            }
        }
        return updated;
    }

    public static string ResolveClassCohortLabel(SchoolClass sc)
    {
        if (!string.IsNullOrWhiteSpace(sc.CohortLabel))
            return NormalizeCohortLabel(sc.CohortLabel);

        var extracted = ExtractCohortLabel(sc.Name);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        return ExtractCohortLabel(sc.ClassCode);
    }

    public static List<string> GetDistinctCohortLabels(IEnumerable<SchoolClass> classes)
    {
        bool hasUnassigned = false;
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var sc in classes)
        {
            var label = ResolveClassCohortLabel(sc);
            if (string.IsNullOrWhiteSpace(label))
                hasUnassigned = true;
            else
                set.Add(label);
        }

        var ordered = set
            .OrderBy(lbl =>
            {
                var digits = new string(lbl.Where(char.IsDigit).ToArray());
                return int.TryParse(digits, out int num) ? num : int.MaxValue;
            })
            .ThenBy(lbl => lbl, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (hasUnassigned)
            ordered.Add("Chưa phân khóa");

        return ordered;
    }

    public static List<SchoolClass> FilterClassesByCohort(IEnumerable<SchoolClass> classes, string? cohortFilter)
    {
        if (string.IsNullOrWhiteSpace(cohortFilter) ||
            cohortFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase) ||
            cohortFilter.Equals("Tất cả khóa", StringComparison.OrdinalIgnoreCase))
        {
            return classes.ToList();
        }

        if (cohortFilter.Equals("Chưa phân khóa", StringComparison.OrdinalIgnoreCase))
        {
            return classes.Where(sc => string.IsNullOrWhiteSpace(ResolveClassCohortLabel(sc))).ToList();
        }

        var normFilter = NormalizeCohortLabel(cohortFilter);
        return classes
            .Where(sc => string.Equals(ResolveClassCohortLabel(sc), normFilter, StringComparison.OrdinalIgnoreCase))
            .ToList();
    }

    private static string FormatCohortNumber(string rawDigits)
    {
        if (!int.TryParse(rawDigits, out int num) || num <= 0)
            return string.Empty;
        return rawDigits.StartsWith('0') && num < 10
            ? $"Khóa {num:D2}"
            : $"Khóa {num}";
    }

    private static string FoldBasicAscii(string input)
    {
        var decomposed = input.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(decomposed.Length);
        foreach (var ch in decomposed)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
                sb.Append(ch == 'đ' ? 'd' : (ch == 'Đ' ? 'D' : ch));
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }
}

public enum SubjectExamMode
{
    Standard = 0,           // 0.4 * TBKT + 0.6 * Điểm thi
    WrittenAndOral = 1,     // Điểm thi = Trung bình / Tổng hợp Viết + Vấn đáp (ví dụ Tiếng Anh)
    OralOrPractical = 2,    // Thi Vấn đáp / Thực hành (có Đề số, Điểm số, Điểm chữ)
    Internship = 3          // Thực tập (Điểm GVHD + Điểm Doanh nghiệp)
}

public sealed class CohortWorkspace
{
    public List<SchoolClass> Classes { get; set; } = [];
    public List<CustomTemplateDefinition> CustomTemplates { get; set; } = [];
    public List<SubjectCatalogItem> SubjectCatalog { get; set; } = [];
    public List<string> ExamRooms { get; set; } = [];
    public List<ExamPaperScheduleItem> ExamPaperSchedules { get; set; } = [];
    public List<ConductRecord> ConductRecords { get; set; } = [];
    public List<DepartmentGroup> Departments { get; set; } = [];
    public List<TeacherProfile> Teachers { get; set; } = [];
    public List<string> ConductAcademicYears { get; set; } = [];
    public DateTime LastUpdatedUtc { get; set; } = DateTime.UtcNow;
}

public sealed class TeacherProfile
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string FullName { get; set; } = string.Empty;
    public string Phone { get; set; } = string.Empty;
    public string Department { get; set; } = string.Empty;
    public string Note { get; set; } = string.Empty;
    public List<string> HomeroomClassIds { get; set; } = [];
}

public sealed class ConductRecord
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string StudentCode { get; set; } = string.Empty;
    public string ClassId { get; set; } = string.Empty;
    public string ClassName { get; set; } = string.Empty;
    public string FirstName { get; set; } = string.Empty;
    public string LastName { get; set; } = string.Empty;
    public string BirthDate { get; set; } = string.Empty;
    public string Gender { get; set; } = string.Empty;
    public string AcademicYear { get; set; } = string.Empty; // VD: "2024-2025", "2025-2026"
    public double? Score { get; set; }
    public string Classification { get; set; } = string.Empty;
    public double? OverallScore { get; set; }
    public string OverallClassification { get; set; } = string.Empty;

    public string FullName => $"{FirstName} {LastName}".Trim();
}

public sealed class DepartmentGroup
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public string ShortName { get; set; } = string.Empty;
    public int SortOrder { get; set; }
    public List<string> ClassIds { get; set; } = [];

    public string DisplayShort => string.IsNullOrWhiteSpace(ShortName) ? Name : ShortName;
}

public sealed class ExamPaperScheduleItem
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string ClassId { get; set; } = string.Empty;
    public string Semester { get; set; } = string.Empty;
    public string SubjectCode { get; set; } = string.Empty;
    public string SubjectName { get; set; } = string.Empty;
    public double Credits { get; set; } = 3;
    public string SourceLabel { get; set; } = "DB";
    public int ExamType { get; set; } = 0;           // 0=Written, 1=Practical, 2=English
    public string ExamSession { get; set; } = "Sáng"; // "Sáng" / "Chiều"
    public string ExamDateIso { get; set; } = string.Empty; // "yyyy-MM-dd"
    public string ExamRoom { get; set; } = string.Empty;
    public bool IsSelected { get; set; } = true;
    public long AddedOrder { get; set; }
}

public sealed class SubjectCatalogItem
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string SubjectCode { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public double Credits { get; set; } = 3;
    public bool ExcludeFromSummary { get; set; } = false;
    public string Note { get; set; } = string.Empty;
}

public sealed class SchoolClass
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public string ClassCode { get; set; } = string.Empty;
    public string CohortLabel { get; set; } = string.Empty;     // Ví dụ: Khóa 28, Khóa 29
    public string AcademicYears { get; set; } = "2025 - 2027";  // Khóa học: 2025 - 2027
    public string MajorName { get; set; } = string.Empty;
    public string EducationLevel { get; set; } = "Trung cấp";
    public string DecisionNumber { get; set; } = "     /QĐ-CĐCNN";
    public string DecisionDate { get; set; } = "05/08/2025";
    public string HomeroomTeacher { get; set; } = string.Empty;

    public long SqlRowVersion { get; set; }
    public DateTime LastModifiedUtc { get; set; } = DateTime.UtcNow;

    [System.Text.Json.Serialization.JsonIgnore]
    public bool IsDirtyForSql { get; set; }

    public List<StudentProfile> Students { get; set; } = [];
    public List<SubjectModule> Subjects { get; set; } = [];

    public override string ToString() => string.IsNullOrWhiteSpace(Name) ? ClassCode : Name;
}

public sealed class StudentProfile : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));

    public bool IsSelected { get; set; }
    public string StudentCode { get; set; } = string.Empty;
    public string FirstName { get; set; } = string.Empty;       // Họ đệm
    public string LastName { get; set; } = string.Empty;        // Tên
    public string FullName => $"{FirstName} {LastName}".Trim();

    public string Gender { get; set; } = "Nam";                 // Nam / Nữ
    public string GenderNumericCode => Gender.Contains("Nữ", StringComparison.OrdinalIgnoreCase) || Gender.Trim() == "0" ? "0" : "1";

    public string BirthDate { get; set; } = string.Empty;       // Chuẩn hóa dd/MM/yyyy
    public string BirthDay => SplitBirthPart(0);
    public string BirthMonth => SplitBirthPart(1);
    public string BirthYear => ExtractBirthYear();

    public string ClassGroup { get; set; } = "0";
    public string IdCardNumber { get; set; } = string.Empty;    // CMND / CCCD
    public string BirthPlace { get; set; } = string.Empty;
    public string Ethnicity { get; set; } = "Kinh";
    public string EthnicityCode { get; set; } = string.Empty;
    public string Religion { get; set; } = string.Empty;
    public string ClassName { get; set; } = string.Empty;
    public string EducationLevel { get; set; } = "Trung cấp";
    public string CulturalClass { get; set; } = string.Empty;   // Lớp VH
    public string Phone { get; set; } = string.Empty;

    // Tuyển sinh & Học vấn đầu vào
    public double? AdmissionScore1 { get; set; }                // Điểm 1 / Toán / ĐM1
    public double? AdmissionScore2 { get; set; }                // Điểm 2 / Văn / ĐM2
    public double? AdmissionScore3 { get; set; }                // Điểm 3
    public double? PriorityScore { get; set; }                  // ĐBQ
    public string AdmissionsOfficer { get; set; } = string.Empty; // Cán bộ tuyển sinh (CBTS)
    public string PermanentAddress { get; set; } = string.Empty;  // Hộ khẩu thường trú
    public string GraduationSystem { get; set; } = "THCS";        // TĐHV / Hệ tốt nghiệp (THCS / THPT)
    public string ContactAddress { get; set; } = string.Empty;
    public string HighSchoolName { get; set; } = string.Empty;    // Trường THPT / Nơi tốt nghiệp
    public string GraduationYear { get; set; } = string.Empty;    // Năm TN
    public string DiplomaSerial { get; set; } = string.Empty;     // Số hiệu BTN

    // Phụ huynh
    public string MotherName { get; set; } = string.Empty;
    public string MotherPhone { get; set; } = string.Empty;
    public string FatherName { get; set; } = string.Empty;
    public string FatherPhone { get; set; } = string.Empty;

    // Hồ sơ đính kèm (từ File 3 & File 2 Trích ngang)
    public bool DocWorkConfirm { get; set; }
    public bool DocAdmissionNotice { get; set; }
    public bool DocBirthCert { get; set; }
    public bool DocIdCard { get; set; }
    public bool DocHousehold { get; set; }
    public bool DocTempGrad { get; set; }
    public bool DocDiploma { get; set; }
    public string DocOtherCert { get; set; } = string.Empty;
    public bool DocTranscript { get; set; }
    public bool DocSchoolRecord { get; set; }
    public bool DocHealthCert { get; set; }
    public bool DocPhoto { get; set; }
    public bool TuitionPhase1 { get; set; }
    public bool TuitionDebt { get; set; }

    // Quản lý trạng thái & Xếp loại toàn khóa (File 3)
    public string Decision { get; set; } = string.Empty;

    private string _status = "Đang học";
    public string Status            // Đang học, Tốt nghiệp, Thôi học, Rút HS
    {
        get => _status;
        set
        {
            var next = value ?? string.Empty;
            if (string.Equals(_status, next, StringComparison.Ordinal)) return;
            _status = next;
            OnPropertyChanged();
            OnPropertyChanged(nameof(IsWithdrawnOrDropped));
        }
    }

    public string Note { get; set; } = string.Empty;
    public string OverallClassification { get; set; } = string.Empty;
    public double? OverallGpa { get; set; }
    public string Province { get; set; } = "Quảng Trị";
    public string ProvinceCode { get; set; } = string.Empty;
    public string District { get; set; } = string.Empty;
    public string DistrictCode { get; set; } = string.Empty;
    public string ExemptionCategory { get; set; } = string.Empty;
    public double ExemptionPercent { get; set; }

    // Hạnh kiểm / Rèn luyện theo kỳ
    public string ConductGrade { get; set; } = string.Empty;    // XL HK

    // Quản lý học viên bỏ học / nghỉ học từ một học kỳ cụ thể (Ví dụ: "Bỏ học từ Kỳ 2" -> Kỳ 1 vẫn hiển thị, từ Kỳ 2 trở đi tự ẩn!)
    private string _dropoutFromSemester = string.Empty;
    public string DropoutFromSemester
    {
        get => _dropoutFromSemester;
        set
        {
            var next = value ?? string.Empty;
            if (string.Equals(_dropoutFromSemester, next, StringComparison.Ordinal)) return;
            _dropoutFromSemester = next;
            OnPropertyChanged();
            OnPropertyChanged(nameof(IsFlaggedDropped));
            OnPropertyChanged(nameof(DropoutDisplayChoice));
            OnPropertyChanged(nameof(IsWithdrawnOrDropped));
        }
    }

    public bool IsFlaggedDropped => !string.IsNullOrWhiteSpace(_dropoutFromSemester);

    public string DropoutDisplayChoice
    {
        get
        {
            int n = SemesterCatalog.GetSemesterNumber(_dropoutFromSemester);
            if (n >= 1 && n <= 6) return $"Bỏ học từ Kỳ {n}";
            return "Đang học đủ các kỳ";
        }
        set
        {
            int n = SemesterCatalog.GetSemesterNumber(value);
            if (n >= 1 && n <= 6)
            {
                DropoutFromSemester = $"Kỳ {n}";
                Status = $"Bỏ học từ Kỳ {n}";
            }
            else
            {
                DropoutFromSemester = string.Empty;
                if (Status.Contains("Bỏ học từ Kỳ", StringComparison.OrdinalIgnoreCase))
                {
                    Status = "Đang học";
                }
            }

            OnPropertyChanged();
            OnPropertyChanged(nameof(DropoutFromSemester));
            OnPropertyChanged(nameof(IsFlaggedDropped));
            OnPropertyChanged(nameof(IsWithdrawnOrDropped));
            OnPropertyChanged(nameof(Status));
        }
    }

    // Lưu thêm các trường tự do nếu người dùng bổ sung
    public Dictionary<string, string> ExtraFields { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    private bool IsGenerallyDroppedWithoutSemester =>
        string.IsNullOrWhiteSpace(DropoutFromSemester) &&
        (Status.Contains("Thôi học", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Bỏ học", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Nghỉ học", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Nghỉ từ", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Rút", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Xóa tên", StringComparison.OrdinalIgnoreCase) ||
         Status.Contains("Bảo lưu", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Rút HS", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Thôi học", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Bỏ học", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Nghỉ học", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Nghỉ từ", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Xóa tên", StringComparison.OrdinalIgnoreCase) ||
         Note.Contains("Bảo lưu", StringComparison.OrdinalIgnoreCase));

    public bool IsWithdrawnOrDropped =>
        !string.IsNullOrWhiteSpace(DropoutFromSemester) || IsGenerallyDroppedWithoutSemester;

    /// <summary>
    /// Kiểm tra học viên có hiển thị trong danh sách của học kỳ chỉ định hay không.
    /// Khi người dùng chọn "Bỏ học từ Kỳ 2": Kỳ 1 trả về TRUE (hiển thị đủ 25 HV), từ Kỳ 2 trở đi trả về FALSE (chỉ còn 22 HV).
    /// </summary>
    public bool IsEnrolledInSemester(string? semester)
    {
        int dropSem = SemesterCatalog.GetSemesterNumber(DropoutFromSemester);
        if (dropSem <= 0)
            return true;

        int targetSem = SemesterCatalog.GetSemesterNumber(semester);
        if (targetSem > 0)
            return targetSem < dropSem;

        // Chế độ xem Toàn khóa: chỉ ẩn học viên đã bỏ học ngay từ Kỳ 1
        return dropSem > 1;
    }

    private string SplitBirthPart(int index)
    {
        if (string.IsNullOrWhiteSpace(BirthDate)) return string.Empty;
        var norm = NormalizeBirthDate(BirthDate);
        var parts = norm.Split('/');
        return index >= 0 && index < parts.Length ? parts[index] : string.Empty;
    }

    private string ExtractBirthYear()
    {
        if (string.IsNullOrWhiteSpace(BirthDate)) return string.Empty;
        var norm = NormalizeBirthDate(BirthDate);
        var parts = norm.Split('/');
        if (parts.Length == 3 && parts[2].Length == 4) return parts[2];
        return BirthDate.Length >= 4 ? BirthDate[^4..] : BirthDate;
    }

    public static string NormalizeBirthDate(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var s = raw.Trim();
        if (DateTime.TryParseExact(s, ["dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "MM/dd/yyyy"],
            System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None, out var dt))
        {
            return dt.ToString("dd/MM/yyyy");
        }
        if (DateTime.TryParse(s, out var dt2))
        {
            return dt2.ToString("dd/MM/yyyy");
        }
        return s;
    }
}

public sealed class SubjectModule
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public string SubjectCode { get; set; } = string.Empty;
    public string AcademicYear { get; set; } = "2025 - 2026";
    public string Semester { get; set; } = "Học kỳ I (Năm thứ nhất)";
    public double Credits { get; set; } = 3;
    public int TotalHours { get; set; } = 60;
    public int TheoryHours { get; set; } = 20;
    public int PracticeHours { get; set; } = 40;
    public string TeacherName { get; set; } = string.Empty;
    public string ExamDate { get; set; } = string.Empty;
    public string ExamRoom { get; set; } = string.Empty;
    public SubjectExamMode ExamMode { get; set; } = SubjectExamMode.Standard;
    public double TestWeight { get; set; } = 0.4;
    public double ExamWeight { get; set; } = 0.6;
    public bool ExcludeFromSummary { get; set; } = false;

    public List<StudentSubjectGrade> Grades { get; set; } = [];

    public string DisplayCodeAndName => string.IsNullOrWhiteSpace(SubjectCode)
        ? Name
        : $"{SubjectCode} - {Name}";

    public override string ToString() => string.IsNullOrWhiteSpace(Semester)
        ? DisplayCodeAndName
        : $"{DisplayCodeAndName} [{Semester}]";
}

public sealed class StudentSubjectGrade
{
    public string StudentCode { get; set; } = string.Empty;

    // KT Thường xuyên - Hệ số 1 (HS 11..HS 14)
    public double? Mark11 { get; set; }
    public double? Mark12 { get; set; }
    public double? Mark13 { get; set; }
    public double? Mark14 { get; set; }

    // KT Định kỳ - Hệ số 2 (HS 21..HS 26, mở rộng tới 211)
    public double? Mark21 { get; set; }
    public double? Mark22 { get; set; }
    public double? Mark23 { get; set; }
    public double? Mark24 { get; set; }
    public double? Mark25 { get; set; }
    public double? Mark26 { get; set; }
    public double? Mark27 { get; set; }
    public double? Mark28 { get; set; }
    public double? Mark29 { get; set; }
    public double? Mark210 { get; set; }
    public double? Mark211 { get; set; }

    // TBKT (Điểm trung bình kiểm tra)
    public double? TestAverage { get; set; }

    // Xét điều kiện dự thi
    public double AbsencePercent { get; set; }
    public string? EligibilityOverride { get; set; }

    // Thông tin phòng thi / bài thi
    public int? ExamNumber { get; set; }               // SBD
    public string PaperSheets { get; set; } = string.Empty; // Số tờ giấy thi
    public string SealCode { get; set; } = string.Empty;    // Số phách
    public string QuestionCode { get; set; } = string.Empty;// Đề số

    // Điểm thành phần thi đặc thù
    public double? WrittenScore { get; set; }          // Điểm Viết
    public double? OralScore { get; set; }             // Điểm Vấn đáp
    public double? SupervisorScore { get; set; }       // Điểm GV hướng dẫn chấm
    public double? EnterpriseScore { get; set; }       // Điểm doanh nghiệp chấm

    // KT Hết môn (Thi 1, Thi 2, Thi 3) & TKM (Lần 1, Lần 2, Lần 3)
    public double? Exam1 { get; set; }
    public double? Exam2 { get; set; }
    public double? Exam3 { get; set; }
    public double? Summary1 { get; set; }
    public double? Summary2 { get; set; }
    public double? Summary3 { get; set; }

    // Lần học, Đăng ký & Hệ thống (Mẫu Danh sách điểm 30 cột)
    public string StudyGroup { get; set; } = "0";      // Nhóm
    public int AttemptCount { get; set; } = 1;         // Lần học
    public bool NotRegistered { get; set; }            // Không ĐK
    public bool TransferredGrade { get; set; }         // Điểm chuyển
    public bool Exempted { get; set; }                 // Miễn học
    public string CreatedDate { get; set; } = string.Empty;  // Ngày tạo
    public string CreatedBy { get; set; } = string.Empty;    // Người tạo
    public string ModifiedDate { get; set; } = string.Empty; // Ngày sửa
    public string ModifiedBy { get; set; } = string.Empty;   // Người sửa

    public string Note { get; set; } = string.Empty;

    /// <summary>
    /// Khi bật khóa (true), dòng điểm sẽ được tô xanh lá (tông Chế độ Dò), chặn chỉnh sửa trực tiếp
    /// và tự động bỏ qua khi Import / Bulk Import lại bảng điểm.
    /// </summary>
    public bool IsLocked { get; set; }

    public IEnumerable<double> GetRegularMarks()
    {
        if (Mark11.HasValue) yield return Mark11.Value;
        if (Mark12.HasValue) yield return Mark12.Value;
        if (Mark13.HasValue) yield return Mark13.Value;
        if (Mark14.HasValue) yield return Mark14.Value;
    }

    public IEnumerable<double> GetPeriodicMarks()
    {
        double?[] m2 = [Mark21, Mark22, Mark23, Mark24, Mark25, Mark26, Mark27, Mark28, Mark29, Mark210, Mark211];
        foreach (var m in m2)
        {
            if (m.HasValue) yield return m.Value;
        }
    }

    public bool HasComponentMarks => GetRegularMarks().Any() || GetPeriodicMarks().Any();

    public double? EffectiveFinalScore => Summary3 ?? Summary2 ?? Summary1;
    public double? EffectiveExamScore => Exam3 ?? Exam2 ?? Exam1;
}

public sealed class CustomTemplateDefinition
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = "Mẫu tùy biến mới";
    public string Category { get; set; } = "Mẫu người dùng";
    public string Description { get; set; } = string.Empty;
    public string SourceExcelFileName { get; set; } = string.Empty;

    // Lưu nội dung file .xlsx mẫu dưới dạng Base64 để mẫu luôn hoạt động độc lập, mang sang máy khác không bị mất file gốc!
    public string TemplateFileBase64 { get; set; } = string.Empty;
    public string TargetSheetName { get; set; } = string.Empty;

    // Dòng bắt đầu danh sách học sinh trong file Excel (1-based, ví dụ dòng 9)
    public int DataStartRow { get; set; } = 9;

    // Có tự động chèn thêm dòng (clone định dạng từ DataStartRow) để đẩy chữ ký chân trang xuống không
    public bool InsertRowsPreservingFooter { get; set; } = true;

    // Số dòng dữ liệu cũ có sẵn trong file mẫu cần xóa trước khi đổ danh sách mới (nếu người dùng import file mẫu có sẵn 35 dòng cũ)
    public int ExistingSampleRowCount { get; set; } = 1;

    // Lọc danh sách học sinh khi đổ ra mẫu (All, EligibleOnly, RetakeOnly, ActiveOnly)
    public string StudentFilterMode { get; set; } = "All";

    // Ánh xạ ô cố định Header/Footer: ví dụ CellAddress="B4" -> Expression="Lớp: {{ClassName}}"
    public List<CellPlaceholderMapping> CellMappings { get; set; } = [];

    // Ánh xạ cột lặp theo từng học sinh: ví dụ ColumnLetter="B" -> FieldKey="StudentCode"
    public List<ColumnFieldMapping> ColumnMappings { get; set; } = [];

    public DateTime CreatedAtUtc { get; set; } = DateTime.UtcNow;
}

public sealed class CellPlaceholderMapping
{
    public string CellAddress { get; set; } = string.Empty; // Ví dụ: A4, F5
    public string TemplateText { get; set; } = string.Empty; // Ví dụ: Lớp: {{ClassName}}
}

public sealed class ColumnFieldMapping
{
    public string ColumnLetter { get; set; } = "A";         // Ví dụ: A, B, C...
    public string FieldKey { get; set; } = "STT";           // Khóa trường dữ liệu
    public string HeaderLabel { get; set; } = string.Empty; // Ghi chú tên cột để dễ nhìn
}
