namespace SCTCCD.Models;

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
    public DateTime LastUpdatedUtc { get; set; } = DateTime.UtcNow;
}

public sealed class SchoolClass
{
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public string ClassCode { get; set; } = string.Empty;
    public string CohortLabel { get; set; } = string.Empty;     // Ví dụ: Khóa 28, Khóa 29
    public string AcademicYears { get; set; } = "2025 - 2027";  // Khóa học: 2025 - 2027
    public string MajorName { get; set; } = "Kỹ thuật chế biến món ăn";
    public string EducationLevel { get; set; } = "Trung cấp";
    public string DecisionNumber { get; set; } = "     /QĐ-CĐCNN";
    public string DecisionDate { get; set; } = "05/08/2025";
    public string HomeroomTeacher { get; set; } = string.Empty;

    public List<StudentProfile> Students { get; set; } = [];
    public List<SubjectModule> Subjects { get; set; } = [];

    public override string ToString() => string.IsNullOrWhiteSpace(Name) ? ClassCode : Name;
}

public sealed class StudentProfile
{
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
    public string Status { get; set; } = "Đang học";            // Đang học, Tốt nghiệp, Thôi học, Rút HS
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

    // Lưu thêm các trường tự do nếu người dùng bổ sung
    public Dictionary<string, string> ExtraFields { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    public bool IsWithdrawnOrDropped =>
        Status.Contains("Thôi học", StringComparison.OrdinalIgnoreCase) ||
        Status.Contains("Rút", StringComparison.OrdinalIgnoreCase) ||
        Note.Contains("Rút HS", StringComparison.OrdinalIgnoreCase) ||
        Note.Contains("Thôi học", StringComparison.OrdinalIgnoreCase);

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
