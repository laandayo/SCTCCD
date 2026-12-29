using System.Globalization;
using System.IO;
using System.Text.Json;
using ClosedXML.Excel;
using Microsoft.Data.SqlClient;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed record SqlConnectionCheckResult(
    bool Success,
    bool SchemaReady,
    string ServerVersion,
    string Message);

public sealed record SqlBackupResult(
    bool Success,
    string BackupFilePath,
    string Message);

public sealed record SqlIncrementalSyncResult(
    bool Success,
    bool HasConflict,
    long NewRowVersion,
    string Message);

public sealed record CrossSchoolGradeSearchFilter(
    string? Keyword = null,
    string? ClassFilter = null,
    string? SemesterFilter = null,
    string? ResultFilter = null, // "ALL", "PASSED", "RETAKE", "DROPPED"
    int MaxRows = 1000);

public sealed record CrossSchoolGradeRow(
    string ClassCode,
    string ClassName,
    string Semester,
    string SubjectCode,
    string SubjectName,
    double Credits,
    string StudentCode,
    string FullName,
    string Gender,
    string BirthDate,
    string DropoutFromSemester,
    double? TestAverage,
    double? Exam1,
    double? Exam2,
    double? Summary1,
    double? Summary2,
    double? FinalScore,
    string Note)
{
    public string FinalScoreDisplay => FinalScore.HasValue ? FinalScore.Value.ToString("0.0", CultureInfo.InvariantCulture) : "—";
    public string TestAverageDisplay => TestAverage.HasValue ? TestAverage.Value.ToString("0.0", CultureInfo.InvariantCulture) : "—";
    public string Exam1Display => Exam1.HasValue ? Exam1.Value.ToString("0.0", CultureInfo.InvariantCulture) : "—";
    public string Exam2Display => Exam2.HasValue ? Exam2.Value.ToString("0.0", CultureInfo.InvariantCulture) : "—";
    public string StatusBadge
    {
        get
        {
            if (!string.IsNullOrWhiteSpace(DropoutFromSemester)) return $"🚩 Nghỉ ({DropoutFromSemester})";
            if (!FinalScore.HasValue) return "Chưa có điểm";
            return FinalScore.Value >= 5.0 ? "✅ Đạt" : "⚠️ Thi lại";
        }
    }
}

public sealed record AppSyncLogRow(
    long Id,
    DateTime SyncedAtUtc,
    string MachineName,
    string UserName,
    string ActionType,
    string Summary)
{
    public string SyncedAtLocalDisplay => SyncedAtUtc.ToLocalTime().ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
}

public sealed class SqlServerStorageService
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true
    };

    private static readonly string[] RequiredTables =
    [
        "dbo.SchoolClasses",
        "dbo.Students",
        "dbo.Subjects",
        "dbo.StudentGrades",
        "dbo.CustomTemplates"
    ];

    /// <summary>
    /// Mật khẩu SQL Login chỉ được giữ trong bộ nhớ phiên chạy, tuyệt đối không lưu ra settings.json.
    /// </summary>
    public string? RuntimeSqlPassword { get; set; }

    /// <summary>
    /// Định danh duy nhất cho phiên chạy hiện tại để phân biệt thay đổi từ máy khác với chính máy này.
    /// </summary>
    public string ClientInstanceId { get; } = $"{Environment.MachineName}_{Guid.NewGuid().ToString("N")[..8]}";

    public string BuildConnectionString(AppSettings cfg, string? runtimePassword = null)
    {
        var server = string.IsNullOrWhiteSpace(cfg.SqlServerInstance) ? @".\SQLEXPRESS" : cfg.SqlServerInstance.Trim();
        var database = string.IsNullOrWhiteSpace(cfg.SqlDatabaseName) ? "SCTCCD_DB" : cfg.SqlDatabaseName.Trim();

        var builder = new SqlConnectionStringBuilder
        {
            DataSource = server,
            InitialCatalog = database,
            IntegratedSecurity = cfg.SqlUseWindowsAuth,
            TrustServerCertificate = cfg.SqlTrustServerCertificate,
            Encrypt = true,
            ConnectTimeout = Math.Clamp(cfg.SqlConnectionTimeoutSeconds, 3, 60)
        };

        if (!cfg.SqlUseWindowsAuth)
        {
            builder.UserID = cfg.SqlUsername?.Trim() ?? string.Empty;
            var pwd = runtimePassword ?? RuntimeSqlPassword ?? string.Empty;
            builder.Password = pwd;
        }

        return builder.ConnectionString;
    }

    public async Task<string?> GetDefaultBackupDirectoryAsync(
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        try
        {
            await using var conn = new SqlConnection(BuildConnectionString(cfg, runtimePassword));
            await conn.OpenAsync(ct);
            await using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT CAST(SERVERPROPERTY('InstanceDefaultBackupPath') AS NVARCHAR(4000));";
            var raw = (await cmd.ExecuteScalarAsync(ct))?.ToString()?.Trim();
            return string.IsNullOrWhiteSpace(raw) ? null : raw;
        }
        catch
        {
            return null;
        }
    }

    public async Task<SqlBackupResult> BackupDatabaseAsync(
        AppSettings cfg,
        string backupFilePath,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(backupFilePath))
            return new SqlBackupResult(false, string.Empty, "Đường dẫn tệp sao lưu (.bak) không được để trống.");

        var fullPath = backupFilePath.Trim();
        if (!fullPath.EndsWith(".bak", StringComparison.OrdinalIgnoreCase))
            fullPath += ".bak";

        var dbName = string.IsNullOrWhiteSpace(cfg.SqlDatabaseName) ? "SCTCCD_DB" : cfg.SqlDatabaseName.Trim();
        var safeDb = dbName.Replace("]", "]]");
        var backupName = $"{dbName} Full Backup {DateTime.Now:yyyy-MM-dd HH:mm:ss}";

        try
        {
            await using var conn = new SqlConnection(BuildConnectionString(cfg, runtimePassword));
            await conn.OpenAsync(ct);

            await using var cmd = conn.CreateCommand();
            cmd.CommandTimeout = 300;
            cmd.CommandText = $"BACKUP DATABASE [{safeDb}] TO DISK = @backupPath WITH FORMAT, INIT, NAME = @backupName, STATS = 10;";
            cmd.Parameters.AddWithValue("@backupPath", fullPath);
            cmd.Parameters.AddWithValue("@backupName", backupName);
            await cmd.ExecuteNonQueryAsync(ct);

            return new SqlBackupResult(true, fullPath, $"Sao lưu thành công Database '{dbName}' ra tệp:\n{fullPath}");
        }
        catch (SqlException ex)
        {
            return new SqlBackupResult(
                false,
                fullPath,
                $"Lỗi SQL Server khi sao lưu ({ex.Number}): {ex.Message}\n\n" +
                "Lưu ý: Dịch vụ SQL Server phải có quyền ghi vào thư mục đích. Nếu lưu ở Desktop/ổ khác bị từ chối quyền, hãy lưu vào thư mục Backup mặc định của SQL Server.");
        }
        catch (Exception ex)
        {
            return new SqlBackupResult(false, fullPath, $"Không thể sao lưu Database: {ex.Message}");
        }
    }

    public async Task<SqlConnectionCheckResult> TestConnectionAsync(AppSettings cfg, string? runtimePassword = null, CancellationToken ct = default)
    {
        try
        {
            var connStr = BuildConnectionString(cfg, runtimePassword);
            await using var conn = new SqlConnection(connStr);
            await conn.OpenAsync(ct);

            var missing = await GetMissingTablesAsync(conn, ct);
            if (missing.Count > 0)
            {
                return new SqlConnectionCheckResult(
                    Success: true,
                    SchemaReady: false,
                    ServerVersion: conn.ServerVersion,
                    Message: $"Đã kết nối SQL Server {conn.ServerVersion}, nhưng thiếu {missing.Count} bảng ({string.Join(", ", missing)}). Hãy chạy script SCTCCD_Init_SSMS2022.sql trong SSMS 2022 trước.");
            }

            await using var countCmd = new SqlCommand("SELECT COUNT(*) FROM dbo.SchoolClasses", conn);
            var classCountObj = await countCmd.ExecuteScalarAsync(ct);
            int classCount = Convert.ToInt32(classCountObj ?? 0);

            var rt = await ReadRealtimeSupportAsync(conn, ct);
            var rtHint = rt.BrokerEnabled && rt.SignalTableExists
                ? " Đồng bộ tức thì (Service Broker): Sẵn sàng ⚡."
                : " (Lưu ý: để bật đồng bộ đẩy tức thì giữa các PC, hãy chạy lại script SCTCCD_Init_SSMS2022.sql bằng F5 trong SSMS 2022.)";

            return new SqlConnectionCheckResult(
                Success: true,
                SchemaReady: true,
                ServerVersion: conn.ServerVersion,
                Message: $"Kết nối thành công tới [{cfg.SqlDatabaseName}] trên SQL Server {conn.ServerVersion}. Hiện có {classCount} lớp học trong CSDL.{rtHint}");
        }
        catch (Exception ex)
        {
            return new SqlConnectionCheckResult(
                Success: false,
                SchemaReady: false,
                ServerVersion: string.Empty,
                Message: $"Không thể kết nối SQL Server: {ex.Message}");
        }
    }

    public async Task<CohortWorkspace> LoadWorkspaceAsync(AppSettings cfg, string? runtimePassword = null, CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        var ws = new CohortWorkspace { LastUpdatedUtc = DateTime.UtcNow };
        var classLookup = new Dictionary<string, SchoolClass>(StringComparer.OrdinalIgnoreCase);
        var subjectLookup = new Dictionary<string, SubjectModule>(StringComparer.OrdinalIgnoreCase);

        // 1. Đọc danh sách Lớp học (kèm UpdatedAtUtc và RowVersion để chống xung đột ghi đè đa máy)
        await using (var cmd = new SqlCommand("""
            SELECT Id, Name, ClassCode, CohortLabel, AcademicYears, MajorName, EducationLevel,
                   DecisionNumber, DecisionDate, HomeroomTeacher, UpdatedAtUtc, CAST(RowVersion AS BIGINT)
            FROM dbo.SchoolClasses
            ORDER BY SortOrder, Name
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var sc = new SchoolClass
                {
                    Id = GetStr(r, 0),
                    Name = GetStr(r, 1),
                    ClassCode = GetStr(r, 2),
                    CohortLabel = GetStr(r, 3),
                    AcademicYears = GetStr(r, 4),
                    MajorName = GetStr(r, 5),
                    EducationLevel = GetStr(r, 6),
                    DecisionNumber = GetStr(r, 7),
                    DecisionDate = GetStr(r, 8),
                    HomeroomTeacher = GetStr(r, 9),
                    LastModifiedUtc = r.IsDBNull(10) ? DateTime.UtcNow : r.GetDateTime(10),
                    SqlRowVersion = r.IsDBNull(11) ? 0L : r.GetInt64(11),
                    IsDirtyForSql = false
                };
                ws.Classes.Add(sc);
                classLookup[sc.Id] = sc;
            }
        }

        // 2. Đọc danh sách Học viên
        await using (var cmd = new SqlCommand("""
            SELECT ClassId, StudentCode, FirstName, LastName, Gender, BirthDate, ClassGroup,
                   IdCardNumber, BirthPlace, Ethnicity, EthnicityCode, Religion, ClassName,
                   EducationLevel, CulturalClass, Phone, AdmissionScore1, AdmissionScore2,
                   AdmissionScore3, PriorityScore, AdmissionsOfficer, PermanentAddress, GraduationSystem,
                   ContactAddress, HighSchoolName, GraduationYear, DiplomaSerial, MotherName,
                   MotherPhone, FatherName, FatherPhone, DocWorkConfirm, DocAdmissionNotice,
                   DocBirthCert, DocIdCard, DocHousehold, DocTempGrad, DocDiploma, DocOtherCert,
                   DocTranscript, DocSchoolRecord, DocHealthCert, DocPhoto, TuitionPhase1, TuitionDebt,
                   Decision, Status, Note, OverallClassification, OverallGpa, Province, ProvinceCode,
                   District, DistrictCode, ExemptionCategory, ExemptionPercent, ConductGrade,
                   DropoutFromSemester, ExtraFieldsJson
            FROM dbo.Students
            ORDER BY ClassId, SortOrder, StudentCode
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var classId = GetStr(r, 0);
                if (!classLookup.TryGetValue(classId, out var sc)) continue;

                var extraJson = GetStr(r, 58, "{}");
                Dictionary<string, string>? extra = null;
                try { extra = JsonSerializer.Deserialize<Dictionary<string, string>>(extraJson, JsonOptions); } catch { }

                sc.Students.Add(new StudentProfile
                {
                    StudentCode = GetStr(r, 1),
                    FirstName = GetStr(r, 2),
                    LastName = GetStr(r, 3),
                    Gender = GetStr(r, 4, "Nam"),
                    BirthDate = GetStr(r, 5),
                    ClassGroup = GetStr(r, 6, "0"),
                    IdCardNumber = GetStr(r, 7),
                    BirthPlace = GetStr(r, 8),
                    Ethnicity = GetStr(r, 9, "Kinh"),
                    EthnicityCode = GetStr(r, 10),
                    Religion = GetStr(r, 11),
                    ClassName = GetStr(r, 12),
                    EducationLevel = GetStr(r, 13, "Trung cấp"),
                    CulturalClass = GetStr(r, 14),
                    Phone = GetStr(r, 15),
                    AdmissionScore1 = GetNullableDouble(r, 16),
                    AdmissionScore2 = GetNullableDouble(r, 17),
                    AdmissionScore3 = GetNullableDouble(r, 18),
                    PriorityScore = GetNullableDouble(r, 19),
                    AdmissionsOfficer = GetStr(r, 20),
                    PermanentAddress = GetStr(r, 21),
                    GraduationSystem = GetStr(r, 22, "THCS"),
                    ContactAddress = GetStr(r, 23),
                    HighSchoolName = GetStr(r, 24),
                    GraduationYear = GetStr(r, 25),
                    DiplomaSerial = GetStr(r, 26),
                    MotherName = GetStr(r, 27),
                    MotherPhone = GetStr(r, 28),
                    FatherName = GetStr(r, 29),
                    FatherPhone = GetStr(r, 30),
                    DocWorkConfirm = GetBool(r, 31),
                    DocAdmissionNotice = GetBool(r, 32),
                    DocBirthCert = GetBool(r, 33),
                    DocIdCard = GetBool(r, 34),
                    DocHousehold = GetBool(r, 35),
                    DocTempGrad = GetBool(r, 36),
                    DocDiploma = GetBool(r, 37),
                    DocOtherCert = GetStr(r, 38),
                    DocTranscript = GetBool(r, 39),
                    DocSchoolRecord = GetBool(r, 40),
                    DocHealthCert = GetBool(r, 41),
                    DocPhoto = GetBool(r, 42),
                    TuitionPhase1 = GetBool(r, 43),
                    TuitionDebt = GetBool(r, 44),
                    Decision = GetStr(r, 45),
                    Status = GetStr(r, 46, "Đang học"),
                    Note = GetStr(r, 47),
                    OverallClassification = GetStr(r, 48),
                    OverallGpa = GetNullableDouble(r, 49),
                    Province = GetStr(r, 50, "Quảng Trị"),
                    ProvinceCode = GetStr(r, 51),
                    District = GetStr(r, 52),
                    DistrictCode = GetStr(r, 53),
                    ExemptionCategory = GetStr(r, 54),
                    ExemptionPercent = GetDouble(r, 55),
                    ConductGrade = GetStr(r, 56),
                    DropoutFromSemester = GetStr(r, 57),
                    ExtraFields = extra is not null
                        ? new Dictionary<string, string>(extra, StringComparer.OrdinalIgnoreCase)
                        : new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                });
            }
        }

        // 3. Đọc danh sách Môn học
        await using (var cmd = new SqlCommand("""
            SELECT Id, ClassId, Name, SubjectCode, AcademicYear, Semester, Credits,
                   TotalHours, TheoryHours, PracticeHours, TeacherName, ExamDate,
                   ExamRoom, ExamMode, TestWeight, ExamWeight, ExcludeFromSummary
            FROM dbo.Subjects
            ORDER BY ClassId, SortOrder, Name
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var classId = GetStr(r, 1);
                if (!classLookup.TryGetValue(classId, out var sc)) continue;

                var sub = new SubjectModule
                {
                    Id = GetStr(r, 0),
                    Name = GetStr(r, 2),
                    SubjectCode = GetStr(r, 3),
                    AcademicYear = GetStr(r, 4),
                    Semester = GetStr(r, 5),
                    Credits = GetDouble(r, 6, 3),
                    TotalHours = GetInt(r, 7, 60),
                    TheoryHours = GetInt(r, 8, 20),
                    PracticeHours = GetInt(r, 9, 40),
                    TeacherName = GetStr(r, 10),
                    ExamDate = GetStr(r, 11),
                    ExamRoom = GetStr(r, 12),
                    ExamMode = (SubjectExamMode)GetInt(r, 13, 0),
                    TestWeight = GetDouble(r, 14, 0.4),
                    ExamWeight = GetDouble(r, 15, 0.6),
                    ExcludeFromSummary = GetBool(r, 16, false)
                };
                sc.Subjects.Add(sub);
                subjectLookup[sub.Id] = sub;
            }
        }

        // 4. Đọc bảng điểm Học viên
        await using (var cmd = new SqlCommand("""
            SELECT SubjectId, StudentCode, Mark11, Mark12, Mark13, Mark14,
                   Mark21, Mark22, Mark23, Mark24, Mark25, Mark26, Mark27, Mark28, Mark29, Mark210, Mark211,
                   TestAverage, AbsencePercent, EligibilityOverride, ExamNumber, PaperSheets,
                   SealCode, QuestionCode, WrittenScore, OralScore, SupervisorScore, EnterpriseScore,
                   Exam1, Exam2, Exam3, Summary1, Summary2, Summary3, StudyGroup, AttemptCount,
                   NotRegistered, TransferredGrade, Exempted, CreatedDate, CreatedBy, ModifiedDate, ModifiedBy, Note, IsLocked
            FROM dbo.StudentGrades
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var subjectId = GetStr(r, 0);
                if (!subjectLookup.TryGetValue(subjectId, out var sub)) continue;

                sub.Grades.Add(new StudentSubjectGrade
                {
                    StudentCode = GetStr(r, 1),
                    Mark11 = GetNullableDouble(r, 2),
                    Mark12 = GetNullableDouble(r, 3),
                    Mark13 = GetNullableDouble(r, 4),
                    Mark14 = GetNullableDouble(r, 5),
                    Mark21 = GetNullableDouble(r, 6),
                    Mark22 = GetNullableDouble(r, 7),
                    Mark23 = GetNullableDouble(r, 8),
                    Mark24 = GetNullableDouble(r, 9),
                    Mark25 = GetNullableDouble(r, 10),
                    Mark26 = GetNullableDouble(r, 11),
                    Mark27 = GetNullableDouble(r, 12),
                    Mark28 = GetNullableDouble(r, 13),
                    Mark29 = GetNullableDouble(r, 14),
                    Mark210 = GetNullableDouble(r, 15),
                    Mark211 = GetNullableDouble(r, 16),
                    TestAverage = GetNullableDouble(r, 17),
                    AbsencePercent = GetDouble(r, 18),
                    EligibilityOverride = r.IsDBNull(19) ? null : r.GetString(19),
                    ExamNumber = GetNullableInt(r, 20),
                    PaperSheets = GetStr(r, 21),
                    SealCode = GetStr(r, 22),
                    QuestionCode = GetStr(r, 23),
                    WrittenScore = GetNullableDouble(r, 24),
                    OralScore = GetNullableDouble(r, 25),
                    SupervisorScore = GetNullableDouble(r, 26),
                    EnterpriseScore = GetNullableDouble(r, 27),
                    Exam1 = GetNullableDouble(r, 28),
                    Exam2 = GetNullableDouble(r, 29),
                    Exam3 = GetNullableDouble(r, 30),
                    Summary1 = GetNullableDouble(r, 31),
                    Summary2 = GetNullableDouble(r, 32),
                    Summary3 = GetNullableDouble(r, 33),
                    StudyGroup = GetStr(r, 34, "0"),
                    AttemptCount = GetInt(r, 35, 1),
                    NotRegistered = GetBool(r, 36),
                    TransferredGrade = GetBool(r, 37),
                    Exempted = GetBool(r, 38),
                    CreatedDate = GetStr(r, 39),
                    CreatedBy = GetStr(r, 40),
                    ModifiedDate = GetStr(r, 41),
                    ModifiedBy = GetStr(r, 42),
                    Note = GetStr(r, 43),
                    IsLocked = GetBool(r, 44, false)
                });
            }
        }

        // 5. Đọc Thư viện Mẫu Excel Tùy Biến
        await using (var cmd = new SqlCommand("""
            SELECT Id, Name, Category, Description, SourceExcelFileName, TemplateFileBase64,
                   TargetSheetName, DataStartRow, InsertRowsPreservingFooter, ExistingSampleRowCount,
                   StudentFilterMode, CellMappingsJson, ColumnMappingsJson, CreatedAtUtc
            FROM dbo.CustomTemplates
            ORDER BY CreatedAtUtc
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var cellJson = GetStr(r, 11, "[]");
                var colJson = GetStr(r, 12, "[]");

                List<CellPlaceholderMapping>? cells = null;
                List<ColumnFieldMapping>? cols = null;
                try { cells = JsonSerializer.Deserialize<List<CellPlaceholderMapping>>(cellJson, JsonOptions); } catch { }
                try { cols = JsonSerializer.Deserialize<List<ColumnFieldMapping>>(colJson, JsonOptions); } catch { }

                ws.CustomTemplates.Add(new CustomTemplateDefinition
                {
                    Id = GetStr(r, 0),
                    Name = GetStr(r, 1),
                    Category = GetStr(r, 2, "Mẫu người dùng"),
                    Description = GetStr(r, 3),
                    SourceExcelFileName = GetStr(r, 4),
                    TemplateFileBase64 = GetStr(r, 5),
                    TargetSheetName = GetStr(r, 6),
                    DataStartRow = GetInt(r, 7, 9),
                    InsertRowsPreservingFooter = GetBool(r, 8, true),
                    ExistingSampleRowCount = GetInt(r, 9, 1),
                    StudentFilterMode = GetStr(r, 10, "All"),
                    CellMappings = cells ?? [],
                    ColumnMappings = cols ?? [],
                    CreatedAtUtc = r.IsDBNull(13) ? DateTime.UtcNow : r.GetDateTime(13)
                });
            }
        }

        // 6. Đọc Danh mục Môn học chuẩn (Mã môn, Tên môn, Tín chỉ / ĐVHT)
        await using (var cmd = new SqlCommand("""
            SELECT Id, SubjectCode, Name, Credits, ExcludeFromSummary, Note
            FROM dbo.SubjectCatalog
            ORDER BY SortOrder, Name
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                ws.SubjectCatalog.Add(new SubjectCatalogItem
                {
                    Id = GetStr(r, 0),
                    SubjectCode = GetStr(r, 1),
                    Name = GetStr(r, 2),
                    Credits = GetDouble(r, 3, 3),
                    ExcludeFromSummary = GetBool(r, 4, false),
                    Note = GetStr(r, 5)
                });
            }
        }

        // 7. Đọc Danh mục Phòng thi / Địa điểm thi
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.ExamRooms', N'U') IS NOT NULL
                SELECT RoomName FROM dbo.ExamRooms ORDER BY SortOrder, RoomName;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var roomName = GetStr(r, 0).Trim();
                if (!string.IsNullOrWhiteSpace(roomName) &&
                    !ws.ExamRooms.Any(x => x.Equals(roomName, StringComparison.OrdinalIgnoreCase)))
                {
                    ws.ExamRooms.Add(roomName);
                }
            }
        }

        // 8. Đọc Lịch In Biên Bản Thi đã lưu theo lớp & học kỳ
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.ExamPaperSchedules', N'U') IS NOT NULL
                SELECT Id, ClassId, Semester, SubjectCode, SubjectName, Credits, SourceLabel, ExamType, ExamSession, ExamDateIso, ExamRoom, IsSelected, AddedOrder
                FROM dbo.ExamPaperSchedules
                ORDER BY AddedOrder DESC;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                ws.ExamPaperSchedules.Add(new ExamPaperScheduleItem
                {
                    Id = GetStr(r, 0),
                    ClassId = GetStr(r, 1),
                    Semester = GetStr(r, 2),
                    SubjectCode = GetStr(r, 3),
                    SubjectName = GetStr(r, 4),
                    Credits = GetDouble(r, 5, 3),
                    SourceLabel = GetStr(r, 6),
                    ExamType = r.IsDBNull(7) ? 0 : Convert.ToInt32(r.GetValue(7)),
                    ExamSession = string.IsNullOrWhiteSpace(GetStr(r, 8)) ? "Sáng" : GetStr(r, 8),
                    ExamDateIso = GetStr(r, 9),
                    ExamRoom = GetStr(r, 10),
                    IsSelected = GetBool(r, 11, true),
                    AddedOrder = r.IsDBNull(12) ? 0L : Convert.ToInt64(r.GetValue(12))
                });
            }
        }

        // 9. Đọc Danh sách Rèn luyện theo năm học
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.ConductRecords', N'U') IS NOT NULL
                SELECT Id, StudentCode, ClassId, ClassName, FirstName, LastName, BirthDate, Gender, AcademicYear, Score, Classification, OverallScore, OverallClassification
                FROM dbo.ConductRecords
                ORDER BY AcademicYear, ClassName, LastName, FirstName;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                ws.ConductRecords.Add(new ConductRecord
                {
                    Id = GetStr(r, 0),
                    StudentCode = GetStr(r, 1),
                    ClassId = GetStr(r, 2),
                    ClassName = GetStr(r, 3),
                    FirstName = GetStr(r, 4),
                    LastName = GetStr(r, 5),
                    BirthDate = GetStr(r, 6),
                    Gender = GetStr(r, 7),
                    AcademicYear = GetStr(r, 8),
                    Score = GetNullableDouble(r, 9),
                    Classification = GetStr(r, 10),
                    OverallScore = GetNullableDouble(r, 11),
                    OverallClassification = GetStr(r, 12)
                });
            }
        }

        // 10. Đọc Danh sách Ngành / Khoa
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.DepartmentGroups', N'U') IS NOT NULL
                SELECT Id, Name, ShortName, SortOrder, ClassIdsJson
                FROM dbo.DepartmentGroups
                ORDER BY SortOrder, Name;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var idsJson = GetStr(r, 4, "[]");
                List<string>? ids = null;
                try { ids = JsonSerializer.Deserialize<List<string>>(idsJson, JsonOptions); } catch { }
                ws.Departments.Add(new DepartmentGroup
                {
                    Id = GetStr(r, 0),
                    Name = GetStr(r, 1),
                    ShortName = GetStr(r, 2),
                    SortOrder = GetInt(r, 3, 0),
                    ClassIds = ids ?? []
                });
            }
        }

        // 11. Đọc Danh sách Giáo viên
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.Teachers', N'U') IS NOT NULL
                SELECT Id, FullName, Phone, Department, Note, HomeroomClassIdsJson
                FROM dbo.Teachers
                ORDER BY SortOrder, FullName;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var idsJson = GetStr(r, 5, "[]");
                List<string>? ids = null;
                try { ids = JsonSerializer.Deserialize<List<string>>(idsJson, JsonOptions); } catch { }
                ws.Teachers.Add(new TeacherProfile
                {
                    Id = GetStr(r, 0),
                    FullName = GetStr(r, 1),
                    Phone = GetStr(r, 2),
                    Department = GetStr(r, 3),
                    Note = GetStr(r, 4),
                    HomeroomClassIds = ids ?? []
                });
            }
        }

        // 12. Đọc Năm học Rèn luyện tạo thủ công
        await using (var cmd = new SqlCommand("""
            IF OBJECT_ID(N'dbo.ConductAcademicYears', N'U') IS NOT NULL
                SELECT AcademicYear FROM dbo.ConductAcademicYears ORDER BY AcademicYear;
            """, conn))
        await using (var r = await cmd.ExecuteReaderAsync(ct))
        {
            while (await r.ReadAsync(ct))
            {
                var y = GetStr(r, 0).Trim();
                if (!string.IsNullOrWhiteSpace(y) &&
                    !ws.ConductAcademicYears.Any(x => x.Equals(y, StringComparison.OrdinalIgnoreCase)))
                {
                    ws.ConductAcademicYears.Add(y);
                }
            }
        }

        return ws;
    }

    public async Task SaveWorkspaceAsync(CohortWorkspace workspace, AppSettings cfg, string? runtimePassword = null, CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            const string clearSql = """
                DELETE FROM dbo.StudentGrades;
                DELETE FROM dbo.Subjects;
                DELETE FROM dbo.Students;
                DELETE FROM dbo.SchoolClasses;
                DELETE FROM dbo.CustomTemplates;
                DELETE FROM dbo.SubjectCatalog;
                DELETE FROM dbo.ExamRooms;
                DELETE FROM dbo.ExamPaperSchedules;
                DELETE FROM dbo.ConductRecords;
                DELETE FROM dbo.DepartmentGroups;
                DELETE FROM dbo.Teachers;
                DELETE FROM dbo.ConductAcademicYears;
                """;
            await using (var clearCmd = new SqlCommand(clearSql, conn, tx) { CommandTimeout = 60 })
            {
                await clearCmd.ExecuteNonQueryAsync(ct);
            }

            var usedClassIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int cIdx = 0; cIdx < workspace.Classes.Count; cIdx++)
            {
                var sc = workspace.Classes[cIdx];
                if (string.IsNullOrWhiteSpace(sc.Id) || !usedClassIds.Add(sc.Id))
                {
                    sc.Id = Guid.NewGuid().ToString("N");
                    usedClassIds.Add(sc.Id);
                }

                await InsertSchoolClassAsync(conn, tx, sc, cIdx, ct);
                await InsertClassChildrenAsync(conn, tx, sc, cIdx, ct);
                sc.SqlRowVersion = await ReadClassRowVersionAsync(conn, tx, sc.Id, ct);
                sc.LastModifiedUtc = DateTime.UtcNow;
                sc.IsDirtyForSql = false;
            }

            var usedTplIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var tpl in workspace.CustomTemplates)
            {
                if (string.IsNullOrWhiteSpace(tpl.Id) || !usedTplIds.Add(tpl.Id))
                {
                    tpl.Id = Guid.NewGuid().ToString("N");
                    usedTplIds.Add(tpl.Id);
                }
                await InsertCustomTemplateAsync(conn, tx, tpl, ct);
            }

            var usedCatIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int catIdx = 0; catIdx < workspace.SubjectCatalog.Count; catIdx++)
            {
                var cat = workspace.SubjectCatalog[catIdx];
                if (string.IsNullOrWhiteSpace(cat.Id) || !usedCatIds.Add(cat.Id))
                {
                    cat.Id = Guid.NewGuid().ToString("N");
                    usedCatIds.Add(cat.Id);
                }
                await InsertSubjectCatalogItemAsync(conn, tx, cat, catIdx, ct);
            }

            await InsertExamRoomsAsync(conn, tx, workspace.ExamRooms, ct);
            await InsertExamPaperSchedulesAsync(conn, tx, workspace.ExamPaperSchedules, ct);
            await InsertConductRecordsAsync(conn, tx, workspace.ConductRecords, ct);
            await InsertDepartmentGroupsAsync(conn, tx, workspace.Departments, ct);
            await InsertTeachersAsync(conn, tx, workspace.Teachers, ct);
            await InsertConductAcademicYearsAsync(conn, tx, workspace.ConductAcademicYears, ct);

            await WriteSyncLogAsync(conn, tx, "PUSH_WORKSPACE",
                $"Đã đồng bộ toàn bộ {workspace.Classes.Count} lớp, {workspace.Classes.Sum(c => c.Students.Count)} HV, {workspace.Classes.Sum(c => c.Subjects.Count)} môn, {workspace.SubjectCatalog.Count} danh mục môn, {workspace.ConductRecords.Count} rèn luyện, {workspace.Departments.Count} ngành, {workspace.Teachers.Count} giáo viên, {workspace.CustomTemplates.Count} mẫu tùy biến.",
                ClientInstanceId,
                ct);

            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    /// <summary>
    /// Đồng bộ gia tăng theo từng lớp học với kiểm soát xung đột RowVersion (tránh máy khác ghi đè khi dùng chung SQL Server trên LAN).
    /// </summary>
    public async Task<SqlIncrementalSyncResult> SaveClassIncrementalAsync(
        SchoolClass sc,
        int sortOrder,
        AppSettings cfg,
        bool forceOverwrite = false,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(sc.Id))
            sc.Id = Guid.NewGuid().ToString("N");

        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            long? dbRowVersion = null;
            await using (var checkCmd = new SqlCommand(
                "SELECT CAST(RowVersion AS BIGINT) FROM dbo.SchoolClasses WITH (UPDLOCK, HOLDLOCK) WHERE Id = @Id", conn, tx))
            {
                checkCmd.Parameters.AddWithValue("@Id", sc.Id);
                var obj = await checkCmd.ExecuteScalarAsync(ct);
                if (obj is not null && obj is not DBNull)
                    dbRowVersion = Convert.ToInt64(obj);
            }

            if (dbRowVersion.HasValue && !forceOverwrite && sc.SqlRowVersion > 0 && dbRowVersion.Value != sc.SqlRowVersion)
            {
                await tx.RollbackAsync(ct);
                return new SqlIncrementalSyncResult(
                    Success: false,
                    HasConflict: true,
                    NewRowVersion: dbRowVersion.Value,
                    Message: $"Phát hiện xung đột đồng bộ trên lớp '{sc.Name}': Máy khác đã cập nhật lớp này trên SQL Server (phiên bản SQL: {dbRowVersion.Value}, phiên bản đang mở: {sc.SqlRowVersion}).");
            }

            if (dbRowVersion.HasValue)
            {
                await UpdateSchoolClassAsync(conn, tx, sc, sortOrder, ct);

                const string clearClassSql = """
                    DELETE g FROM dbo.StudentGrades g
                    INNER JOIN dbo.Subjects s ON s.Id = g.SubjectId
                    WHERE s.ClassId = @ClassId;
                    DELETE FROM dbo.Subjects WHERE ClassId = @ClassId;
                    DELETE FROM dbo.Students WHERE ClassId = @ClassId;
                    """;
                await using var clearCmd = new SqlCommand(clearClassSql, conn, tx) { CommandTimeout = 45 };
                clearCmd.Parameters.AddWithValue("@ClassId", sc.Id);
                await clearCmd.ExecuteNonQueryAsync(ct);
            }
            else
            {
                await InsertSchoolClassAsync(conn, tx, sc, sortOrder, ct);
            }

            await InsertClassChildrenAsync(conn, tx, sc, sortOrder, ct);

            var newVersion = await ReadClassRowVersionAsync(conn, tx, sc.Id, ct);
            var actionType = forceOverwrite ? "FORCE_SYNC_CLASS" : "SYNC_CLASS";
            await WriteSyncLogAsync(conn, tx, actionType,
                $"Đồng bộ lớp '{sc.Name}' ({sc.Students.Count} HV, {sc.Subjects.Count} môn, RowVersion={newVersion}).",
                ClientInstanceId,
                ct);

            await tx.CommitAsync(ct);

            sc.SqlRowVersion = newVersion;
            sc.LastModifiedUtc = DateTime.UtcNow;
            sc.IsDirtyForSql = false;

            return new SqlIncrementalSyncResult(
                Success: true,
                HasConflict: false,
                NewRowVersion: newVersion,
                Message: $"Đã đồng bộ lớp '{sc.Name}' lên SQL Server (RowVersion: {newVersion}).");
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task SyncCustomTemplatesAsync(
        IReadOnlyList<CustomTemplateDefinition> templates,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.CustomTemplates", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var tpl in templates)
            {
                if (string.IsNullOrWhiteSpace(tpl.Id) || !usedIds.Add(tpl.Id))
                {
                    tpl.Id = Guid.NewGuid().ToString("N");
                    usedIds.Add(tpl.Id);
                }
                await InsertCustomTemplateAsync(conn, tx, tpl, ct);
            }

            await WriteSyncLogAsync(conn, tx, "SYNC_TEMPLATES",
                $"Đã đồng bộ {templates.Count} mẫu Excel tùy biến lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task SyncSubjectCatalogAsync(
        IReadOnlyList<SubjectCatalogItem> catalog,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.SubjectCatalog", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < catalog.Count; i++)
            {
                var item = catalog[i];
                if (string.IsNullOrWhiteSpace(item.Id) || !usedIds.Add(item.Id))
                {
                    item.Id = Guid.NewGuid().ToString("N");
                    usedIds.Add(item.Id);
                }
                await InsertSubjectCatalogItemAsync(conn, tx, item, i, ct);
            }

            await WriteSyncLogAsync(conn, tx, "SYNC_CATALOG",
                $"Đã đồng bộ {catalog.Count} môn trong Danh mục Môn học lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task SyncExamRoomsAsync(
        IReadOnlyList<string> rooms,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.ExamRooms", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertExamRoomsAsync(conn, tx, rooms, ct);

            await WriteSyncLogAsync(conn, tx, "SYNC_EXAM_ROOMS",
                $"Đã đồng bộ {rooms.Count} phòng thi lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    private static async Task InsertExamRoomsAsync(SqlConnection conn, SqlTransaction tx, IReadOnlyList<string> rooms, CancellationToken ct)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int sortOrder = 0;
        foreach (var raw in rooms)
        {
            var name = raw?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(name) || !seen.Add(name)) continue;

            const string sql = """
                INSERT INTO dbo.ExamRooms (RoomName, SortOrder, UpdatedAtUtc)
                VALUES (@RoomName, @SortOrder, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 15 };
            AddStr(cmd, "@RoomName", name.Length > 150 ? name[..150] : name);
            cmd.Parameters.AddWithValue("@SortOrder", sortOrder++);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    public async Task SyncExamPaperSchedulesAsync(
        IReadOnlyList<ExamPaperScheduleItem> schedules,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.ExamPaperSchedules", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertExamPaperSchedulesAsync(conn, tx, schedules, ct);

            await WriteSyncLogAsync(conn, tx, "SYNC_EXAM_SCHEDULES",
                $"Đã đồng bộ {schedules.Count} mục lịch in biên bản thi lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    private static async Task InsertExamPaperSchedulesAsync(
        SqlConnection conn,
        SqlTransaction tx,
        IReadOnlyList<ExamPaperScheduleItem> schedules,
        CancellationToken ct)
    {
        var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in schedules)
        {
            if (string.IsNullOrWhiteSpace(item.Id) || !usedIds.Add(item.Id))
            {
                item.Id = Guid.NewGuid().ToString("N");
                usedIds.Add(item.Id);
            }

            const string sql = """
                INSERT INTO dbo.ExamPaperSchedules
                    (Id, ClassId, Semester, SubjectCode, SubjectName, Credits, SourceLabel, ExamType, ExamSession, ExamDateIso, ExamRoom, IsSelected, AddedOrder, UpdatedAtUtc)
                VALUES
                    (@Id, @ClassId, @Semester, @SubjectCode, @SubjectName, @Credits, @SourceLabel, @ExamType, @ExamSession, @ExamDateIso, @ExamRoom, @IsSelected, @AddedOrder, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 20 };
            AddStr(cmd, "@Id", item.Id);
            AddStr(cmd, "@ClassId", item.ClassId);
            AddStr(cmd, "@Semester", item.Semester);
            AddStr(cmd, "@SubjectCode", item.SubjectCode);
            AddStr(cmd, "@SubjectName", item.SubjectName.Length > 250 ? item.SubjectName[..250] : item.SubjectName);
            cmd.Parameters.AddWithValue("@Credits", item.Credits);
            AddStr(cmd, "@SourceLabel", string.IsNullOrWhiteSpace(item.SourceLabel) ? "DB" : item.SourceLabel);
            cmd.Parameters.AddWithValue("@ExamType", item.ExamType);
            AddStr(cmd, "@ExamSession", string.IsNullOrWhiteSpace(item.ExamSession) ? "Sáng" : item.ExamSession);
            AddStr(cmd, "@ExamDateIso", item.ExamDateIso);
            AddStr(cmd, "@ExamRoom", item.ExamRoom.Length > 150 ? item.ExamRoom[..150] : item.ExamRoom);
            cmd.Parameters.AddWithValue("@IsSelected", item.IsSelected);
            cmd.Parameters.AddWithValue("@AddedOrder", item.AddedOrder);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    public async Task SyncConductRecordsAsync(
        IReadOnlyList<ConductRecord> records,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);
        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.ConductRecords", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertConductRecordsAsync(conn, tx, records, ct);
            await WriteSyncLogAsync(conn, tx, "SYNC_CONDUCT",
                $"Đã đồng bộ {records.Count} bản ghi Rèn luyện lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task SyncDepartmentsAsync(
        IReadOnlyList<DepartmentGroup> departments,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);
        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.DepartmentGroups", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertDepartmentGroupsAsync(conn, tx, departments, ct);
            await WriteSyncLogAsync(conn, tx, "SYNC_DEPARTMENTS",
                $"Đã đồng bộ {departments.Count} ngành / khoa lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    private static async Task InsertConductRecordsAsync(
        SqlConnection conn,
        SqlTransaction tx,
        IReadOnlyList<ConductRecord> records,
        CancellationToken ct)
    {
        var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var item in records)
        {
            if (string.IsNullOrWhiteSpace(item.Id) || !usedIds.Add(item.Id))
            {
                item.Id = Guid.NewGuid().ToString("N");
                usedIds.Add(item.Id);
            }

            const string sql = """
                INSERT INTO dbo.ConductRecords
                    (Id, StudentCode, ClassId, ClassName, FirstName, LastName, BirthDate, Gender, AcademicYear, Score, Classification, OverallScore, OverallClassification, UpdatedAtUtc)
                VALUES
                    (@Id, @StudentCode, @ClassId, @ClassName, @FirstName, @LastName, @BirthDate, @Gender, @AcademicYear, @Score, @Classification, @OverallScore, @OverallClassification, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 20 };
            AddStr(cmd, "@Id", item.Id);
            AddStr(cmd, "@StudentCode", item.StudentCode);
            AddStr(cmd, "@ClassId", item.ClassId);
            AddStr(cmd, "@ClassName", item.ClassName.Length > 250 ? item.ClassName[..250] : item.ClassName);
            AddStr(cmd, "@FirstName", item.FirstName);
            AddStr(cmd, "@LastName", item.LastName);
            AddStr(cmd, "@BirthDate", item.BirthDate);
            AddStr(cmd, "@Gender", item.Gender);
            AddStr(cmd, "@AcademicYear", item.AcademicYear);
            AddNullable(cmd, "@Score", item.Score);
            AddStr(cmd, "@Classification", item.Classification);
            AddNullable(cmd, "@OverallScore", item.OverallScore);
            AddStr(cmd, "@OverallClassification", item.OverallClassification);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    private static async Task InsertDepartmentGroupsAsync(
        SqlConnection conn,
        SqlTransaction tx,
        IReadOnlyList<DepartmentGroup> departments,
        CancellationToken ct)
    {
        var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < departments.Count; i++)
        {
            var dep = departments[i];
            if (string.IsNullOrWhiteSpace(dep.Id) || !usedIds.Add(dep.Id))
            {
                dep.Id = Guid.NewGuid().ToString("N");
                usedIds.Add(dep.Id);
            }

            const string sql = """
                INSERT INTO dbo.DepartmentGroups (Id, Name, ShortName, SortOrder, ClassIdsJson, UpdatedAtUtc)
                VALUES (@Id, @Name, @ShortName, @SortOrder, @ClassIdsJson, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 20 };
            AddStr(cmd, "@Id", dep.Id);
            AddStr(cmd, "@Name", dep.Name.Length > 200 ? dep.Name[..200] : dep.Name);
            AddStr(cmd, "@ShortName", dep.ShortName.Length > 80 ? dep.ShortName[..80] : dep.ShortName);
            cmd.Parameters.AddWithValue("@SortOrder", i);
            AddStr(cmd, "@ClassIdsJson", JsonSerializer.Serialize(dep.ClassIds.Distinct(StringComparer.OrdinalIgnoreCase).ToList()));
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    public async Task SyncTeachersAsync(
        IReadOnlyList<TeacherProfile> teachers,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);
        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.Teachers", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertTeachersAsync(conn, tx, teachers, ct);
            await WriteSyncLogAsync(conn, tx, "SYNC_TEACHERS",
                $"Đã đồng bộ {teachers.Count} giáo viên lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task SyncConductAcademicYearsAsync(
        IReadOnlyList<string> years,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);
        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        try
        {
            await using (var delCmd = new SqlCommand("DELETE FROM dbo.ConductAcademicYears", conn, tx))
                await delCmd.ExecuteNonQueryAsync(ct);

            await InsertConductAcademicYearsAsync(conn, tx, years, ct);
            await WriteSyncLogAsync(conn, tx, "SYNC_CONDUCT_YEARS",
                $"Đã đồng bộ {years.Count} năm học rèn luyện lên SQL Server.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    private static async Task InsertTeachersAsync(
        SqlConnection conn,
        SqlTransaction tx,
        IReadOnlyList<TeacherProfile> teachers,
        CancellationToken ct)
    {
        var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < teachers.Count; i++)
        {
            var t = teachers[i];
            if (string.IsNullOrWhiteSpace(t.Id) || !usedIds.Add(t.Id))
            {
                t.Id = Guid.NewGuid().ToString("N");
                usedIds.Add(t.Id);
            }

            const string sql = """
                INSERT INTO dbo.Teachers (Id, FullName, Phone, Department, Note, HomeroomClassIdsJson, SortOrder, UpdatedAtUtc)
                VALUES (@Id, @FullName, @Phone, @Department, @Note, @HomeroomClassIdsJson, @SortOrder, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 20 };
            AddStr(cmd, "@Id", t.Id);
            AddStr(cmd, "@FullName", t.FullName.Length > 150 ? t.FullName[..150] : t.FullName);
            AddStr(cmd, "@Phone", t.Phone.Length > 50 ? t.Phone[..50] : t.Phone);
            AddStr(cmd, "@Department", t.Department.Length > 150 ? t.Department[..150] : t.Department);
            AddStr(cmd, "@Note", t.Note.Length > 300 ? t.Note[..300] : t.Note);
            AddStr(cmd, "@HomeroomClassIdsJson", JsonSerializer.Serialize(t.HomeroomClassIds.Distinct(StringComparer.OrdinalIgnoreCase).ToList()));
            cmd.Parameters.AddWithValue("@SortOrder", i);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    private static async Task InsertConductAcademicYearsAsync(
        SqlConnection conn,
        SqlTransaction tx,
        IReadOnlyList<string> years,
        CancellationToken ct)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var raw in years)
        {
            var y = raw?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(y) || !seen.Add(y)) continue;
            const string sql = """
                INSERT INTO dbo.ConductAcademicYears (AcademicYear, UpdatedAtUtc)
                VALUES (@AcademicYear, SYSUTCDATETIME());
                """;
            await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 15 };
            AddStr(cmd, "@AcademicYear", y.Length > 40 ? y[..40] : y);
            await cmd.ExecuteNonQueryAsync(ct);
        }
    }

    public async Task<int> BulkUpdateClassCohortsInSqlAsync(
        IReadOnlyList<SchoolClass> classes,
        IDictionary<string, string> cohortMap,
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var tx = (SqlTransaction)await conn.BeginTransactionAsync(ct);
        int affected = 0;
        try
        {
            // 1. Lưu bảng quy ước Khóa -> Niên khóa vào dbo.CohortAcademicYears
            await using (var delMap = new SqlCommand("DELETE FROM dbo.CohortAcademicYears", conn, tx))
                await delMap.ExecuteNonQueryAsync(ct);

            foreach (var kv in cohortMap)
            {
                if (string.IsNullOrWhiteSpace(kv.Key) || string.IsNullOrWhiteSpace(kv.Value))
                    continue;
                await using var insMap = new SqlCommand(
                    "INSERT INTO dbo.CohortAcademicYears (CohortLabel, AcademicYears, UpdatedAtUtc) VALUES (@Label, @Years, SYSUTCDATETIME())",
                    conn, tx);
                AddStr(insMap, "@Label", CohortCatalogHelper.NormalizeCohortLabel(kv.Key));
                AddStr(insMap, "@Years", kv.Value.Trim());
                await insMap.ExecuteNonQueryAsync(ct);
            }

            // 2. Cập nhật CohortLabel & AcademicYears trực tiếp cho các lớp đã có trong dbo.SchoolClasses
            foreach (var sc in classes)
            {
                if (string.IsNullOrWhiteSpace(sc.Id)) continue;
                await using var updCmd = new SqlCommand("""
                    UPDATE dbo.SchoolClasses
                    SET CohortLabel = @CohortLabel,
                        AcademicYears = @AcademicYears,
                        UpdatedAtUtc = SYSUTCDATETIME()
                    WHERE Id = @Id
                    """, conn, tx);
                AddStr(updCmd, "@Id", sc.Id);
                AddStr(updCmd, "@CohortLabel", sc.CohortLabel);
                AddStr(updCmd, "@AcademicYears", sc.AcademicYears);
                int rows = await updCmd.ExecuteNonQueryAsync(ct);
                if (rows > 0)
                {
                    affected += rows;
                    sc.SqlRowVersion = await ReadClassRowVersionAsync(conn, tx, sc.Id, ct);
                    sc.IsDirtyForSql = false;
                }
            }

            await WriteSyncLogAsync(conn, tx, "BULK_UPDATE_COHORT",
                $"Đã cập nhật hàng loạt Khóa & Niên khóa cho {affected} lớp học và {cohortMap.Count} quy tắc Khóa.",
                ClientInstanceId,
                ct);
            await tx.CommitAsync(ct);
            return affected;
        }
        catch
        {
            await tx.RollbackAsync(ct);
            throw;
        }
    }

    public async Task<Dictionary<string, string>> LoadCohortYearMapAsync(
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using var cmd = new SqlCommand("SELECT CohortLabel, AcademicYears FROM dbo.CohortAcademicYears", conn);
        await using var r = await cmd.ExecuteReaderAsync(ct);
        while (await r.ReadAsync(ct))
        {
            var label = GetStr(r, 0);
            var years = GetStr(r, 1);
            if (!string.IsNullOrWhiteSpace(label) && !string.IsNullOrWhiteSpace(years))
                result[CohortCatalogHelper.NormalizeCohortLabel(label)] = years.Trim();
        }
        return result;
    }

    public async Task<List<CrossSchoolGradeRow>> QueryCrossSchoolGradesAsync(
        AppSettings cfg,
        CrossSchoolGradeSearchFilter filter,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        var maxRows = Math.Clamp(filter.MaxRows, 10, 5000);
        var resultMode = (filter.ResultFilter ?? "ALL").Trim().ToUpperInvariant();
        var extraCondition = resultMode switch
        {
            "PASSED" => "AND COALESCE(v.[Điểm Cuối], -1) >= 5.0 AND ISNULL(v.[Flag Nghỉ Từ Kỳ], N'') = N''",
            "RETAKE" => "AND v.[Điểm Cuối] IS NOT NULL AND v.[Điểm Cuối] < 5.0 AND ISNULL(v.[Flag Nghỉ Từ Kỳ], N'') = N''",
            "DROPPED" => "AND ISNULL(v.[Flag Nghỉ Từ Kỳ], N'') <> N''",
            _ => string.Empty
        };

        var sql = $"""
            SELECT TOP ({maxRows})
                v.[Mã Lớp], v.[Tên Lớp], v.[Học Kỳ], v.[Mã Môn], v.[Tên Môn], v.[Tín Chỉ],
                v.[Mã SV], v.[Họ Và Tên], v.[Giới Tính], v.[Ngày Sinh], v.[Flag Nghỉ Từ Kỳ],
                v.[TBKT], v.[Thi L1], v.[Thi L2], v.[TKM L1], v.[TKM L2], v.[Điểm Cuối], v.[Ghi Chú]
            FROM dbo.vw_StudentGradesDetail v
            WHERE (@Keyword IS NULL
                   OR v.[Mã SV] LIKE @Keyword
                   OR v.[Họ Và Tên] LIKE @Keyword
                   OR v.[Tên Môn] LIKE @Keyword
                   OR v.[Mã Môn] LIKE @Keyword
                   OR v.[Tên Lớp] LIKE @Keyword)
              AND (@ClassFilter IS NULL OR v.[Tên Lớp] LIKE @ClassFilter OR v.[Mã Lớp] LIKE @ClassFilter)
              AND (@SemesterFilter IS NULL OR v.[Học Kỳ] LIKE @SemesterFilter)
              {extraCondition}
            ORDER BY v.[Tên Lớp], v.[Học Kỳ], v.[Tên Môn], v.[Mã SV]
            """;

        var rows = new List<CrossSchoolGradeRow>();
        await using var cmd = new SqlCommand(sql, conn) { CommandTimeout = 30 };
        cmd.Parameters.AddWithValue("@Keyword", string.IsNullOrWhiteSpace(filter.Keyword) ? DBNull.Value : $"%{filter.Keyword.Trim()}%");
        cmd.Parameters.AddWithValue("@ClassFilter", string.IsNullOrWhiteSpace(filter.ClassFilter) || filter.ClassFilter == "ALL"
            ? DBNull.Value : $"%{filter.ClassFilter.Trim()}%");
        cmd.Parameters.AddWithValue("@SemesterFilter", string.IsNullOrWhiteSpace(filter.SemesterFilter) || filter.SemesterFilter == "ALL"
            ? DBNull.Value : $"%{filter.SemesterFilter.Trim()}%");

        await using var r = await cmd.ExecuteReaderAsync(ct);
        while (await r.ReadAsync(ct))
        {
            rows.Add(new CrossSchoolGradeRow(
                ClassCode: GetStr(r, 0),
                ClassName: GetStr(r, 1),
                Semester: GetStr(r, 2),
                SubjectCode: GetStr(r, 3),
                SubjectName: GetStr(r, 4),
                Credits: GetDouble(r, 5),
                StudentCode: GetStr(r, 6),
                FullName: GetStr(r, 7),
                Gender: GetStr(r, 8),
                BirthDate: GetStr(r, 9),
                DropoutFromSemester: GetStr(r, 10),
                TestAverage: GetNullableDouble(r, 11),
                Exam1: GetNullableDouble(r, 12),
                Exam2: GetNullableDouble(r, 13),
                Summary1: GetNullableDouble(r, 14),
                Summary2: GetNullableDouble(r, 15),
                FinalScore: GetNullableDouble(r, 16),
                Note: GetStr(r, 17)));
        }

        return rows;
    }

    public static List<CrossSchoolGradeRow> QueryLocalWorkspaceGrades(CohortWorkspace workspace, CrossSchoolGradeSearchFilter filter)
    {
        var kw = filter.Keyword?.Trim();
        var clsFilter = filter.ClassFilter?.Trim();
        var semFilter = filter.SemesterFilter?.Trim();
        var resMode = (filter.ResultFilter ?? "ALL").Trim().ToUpperInvariant();
        int maxRows = Math.Clamp(filter.MaxRows, 10, 5000);

        var rows = new List<CrossSchoolGradeRow>();
        foreach (var sc in workspace.Classes)
        {
            if (!string.IsNullOrWhiteSpace(clsFilter) && !clsFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase))
            {
                if (!sc.Name.Contains(clsFilter, StringComparison.OrdinalIgnoreCase) &&
                    !sc.ClassCode.Contains(clsFilter, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
            }

            var studentMap = sc.Students.ToDictionary(s => s.StudentCode, StringComparer.OrdinalIgnoreCase);
            foreach (var sub in sc.Subjects)
            {
                if (!string.IsNullOrWhiteSpace(semFilter) && !semFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase))
                {
                    if (!SemesterCatalog.AreSameSemester(sub.Semester, semFilter) &&
                        !sub.Semester.Contains(semFilter, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                }

                foreach (var g in sub.Grades)
                {
                    studentMap.TryGetValue(g.StudentCode, out var st);
                    var fullName = st?.FullName ?? g.StudentCode;
                    var dropoutSem = st?.DropoutFromSemester ?? string.Empty;
                    var finalScore = g.EffectiveFinalScore;

                    if (!string.IsNullOrWhiteSpace(kw))
                    {
                        bool matchKw =
                            g.StudentCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                            fullName.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                            sub.Name.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                            sub.SubjectCode.Contains(kw, StringComparison.OrdinalIgnoreCase) ||
                            sc.Name.Contains(kw, StringComparison.OrdinalIgnoreCase);
                        if (!matchKw) continue;
                    }

                    bool matchResult = resMode switch
                    {
                        "PASSED" => finalScore.HasValue && finalScore.Value >= 5.0 && string.IsNullOrWhiteSpace(dropoutSem),
                        "RETAKE" => finalScore.HasValue && finalScore.Value < 5.0 && string.IsNullOrWhiteSpace(dropoutSem),
                        "DROPPED" => !string.IsNullOrWhiteSpace(dropoutSem),
                        _ => true
                    };
                    if (!matchResult) continue;

                    rows.Add(new CrossSchoolGradeRow(
                        ClassCode: sc.ClassCode,
                        ClassName: sc.Name,
                        Semester: sub.Semester,
                        SubjectCode: sub.SubjectCode,
                        SubjectName: sub.Name,
                        Credits: sub.Credits,
                        StudentCode: g.StudentCode,
                        FullName: fullName,
                        Gender: st?.Gender ?? string.Empty,
                        BirthDate: st?.BirthDate ?? string.Empty,
                        DropoutFromSemester: dropoutSem,
                        TestAverage: g.TestAverage,
                        Exam1: g.Exam1,
                        Exam2: g.Exam2,
                        Summary1: g.Summary1,
                        Summary2: g.Summary2,
                        FinalScore: finalScore,
                        Note: g.Note));

                    if (rows.Count >= maxRows) return rows;
                }
            }
        }

        return rows;
    }

    public async Task<List<AppSyncLogRow>> GetSyncLogsAsync(
        AppSettings cfg,
        int topCount = 200,
        string? actionTypeFilter = null,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);

        await EnsureSchemaReadyAsync(conn, ct);

        await using (var chk = new SqlCommand("SELECT CASE WHEN OBJECT_ID(N'dbo.AppSyncLogs', N'U') IS NULL THEN 0 ELSE 1 END", conn))
        {
            if (Convert.ToInt32(await chk.ExecuteScalarAsync(ct) ?? 0) == 0)
                return [];
        }

        int limit = Math.Clamp(topCount, 10, 2000);
        var sql = $"""
            SELECT TOP ({limit}) Id, SyncedAtUtc, MachineName, UserName, ActionType, Summary
            FROM dbo.AppSyncLogs
            WHERE (@ActionType IS NULL OR ActionType = @ActionType)
            ORDER BY SyncedAtUtc DESC, Id DESC
            """;

        var list = new List<AppSyncLogRow>();
        await using var cmd = new SqlCommand(sql, conn) { CommandTimeout = 20 };
        cmd.Parameters.AddWithValue("@ActionType",
            string.IsNullOrWhiteSpace(actionTypeFilter) || actionTypeFilter.Equals("ALL", StringComparison.OrdinalIgnoreCase)
                ? DBNull.Value
                : actionTypeFilter.Trim());

        await using var r = await cmd.ExecuteReaderAsync(ct);
        while (await r.ReadAsync(ct))
        {
            list.Add(new AppSyncLogRow(
                Id: r.GetInt64(0),
                SyncedAtUtc: r.GetDateTime(1),
                MachineName: GetStr(r, 2),
                UserName: GetStr(r, 3),
                ActionType: GetStr(r, 4),
                Summary: GetStr(r, 5)));
        }

        return list;
    }

    public static void ExportCrossSchoolSearchToExcel(IReadOnlyList<CrossSchoolGradeRow> rows, string outputPath)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("TraCuuToanTruong");

        ws.Cell(1, 1).Value = "BÁO CÁO TRA CỨU CHÉO ĐIỂM HỌC VIÊN TOÀN TRƯỜNG";
        ws.Range(1, 1, 1, 15).Merge();
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 13;
        ws.Cell(1, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(2, 1).Value = $"Ngày xuất: {DateTime.Now:dd/MM/yyyy HH:mm} | Tổng số bản ghi: {rows.Count}";
        ws.Range(2, 1, 2, 15).Merge();
        ws.Cell(2, 1).Style.Font.Italic = true;
        ws.Cell(2, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        string[] headers =
        [
            "TT", "Mã lớp", "Tên lớp", "Học kỳ", "Mã môn", "Tên môn", "TC",
            "Mã SV", "Họ và tên", "Ngày sinh", "TBKT", "Thi L1", "Thi L2", "Điểm cuối", "Trạng thái / Flag"
        ];
        for (int c = 0; c < headers.Length; c++)
        {
            var cell = ws.Cell(4, c + 1);
            cell.Value = headers[c];
            cell.Style.Font.Bold = true;
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EEF4FF");
            cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        }

        int r = 5;
        for (int i = 0; i < rows.Count; i++)
        {
            var row = rows[i];
            ws.Cell(r, 1).Value = i + 1;
            ws.Cell(r, 2).Value = row.ClassCode;
            ws.Cell(r, 3).Value = row.ClassName;
            ws.Cell(r, 4).Value = row.Semester;
            ws.Cell(r, 5).Value = row.SubjectCode;
            ws.Cell(r, 6).Value = row.SubjectName;
            ws.Cell(r, 7).Value = row.Credits;
            ws.Cell(r, 8).Value = row.StudentCode;
            ws.Cell(r, 9).Value = row.FullName;
            ws.Cell(r, 10).Value = row.BirthDate;
            SetCrossScoreCell(ws.Cell(r, 11), row.TestAverage);
            SetCrossScoreCell(ws.Cell(r, 12), row.Exam1);
            SetCrossScoreCell(ws.Cell(r, 13), row.Exam2);
            SetCrossScoreCell(ws.Cell(r, 14), row.FinalScore);
            ws.Cell(r, 15).Value = row.StatusBadge;

            ws.Range(r, 1, r, 15).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            ws.Range(r, 1, r, 15).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            r++;
        }

        ws.Columns().AdjustToContents(4, 38);
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 1);
        ws.PageSetup.CenterHorizontally = true;
        wb.SaveAs(outputPath);
    }

    private static void SetCrossScoreCell(IXLCell cell, double? val)
    {
        if (!val.HasValue) return;
        cell.Value = val.Value;
        BuiltInReportEngine.ApplyScoreCellFill(cell, val.Value);
    }

    private static async Task InsertClassChildrenAsync(SqlConnection conn, SqlTransaction tx, SchoolClass sc, int classIdx, CancellationToken ct)
    {
        var usedStudentCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int sIdx = 0; sIdx < sc.Students.Count; sIdx++)
        {
            var st = sc.Students[sIdx];
            if (string.IsNullOrWhiteSpace(st.StudentCode))
                st.StudentCode = $"HV_{classIdx + 1}_{sIdx + 1:D3}";
            if (!usedStudentCodes.Add(st.StudentCode))
                continue;

            await InsertStudentAsync(conn, tx, sc.Id, st, sIdx, ct);
        }

        var usedSubjectIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int subIdx = 0; subIdx < sc.Subjects.Count; subIdx++)
        {
            var sub = sc.Subjects[subIdx];
            if (string.IsNullOrWhiteSpace(sub.Id) || !usedSubjectIds.Add(sub.Id))
            {
                sub.Id = Guid.NewGuid().ToString("N");
                usedSubjectIds.Add(sub.Id);
            }

            await InsertSubjectAsync(conn, tx, sc.Id, sub, subIdx, ct);

            var usedGradeCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var g in sub.Grades)
            {
                if (string.IsNullOrWhiteSpace(g.StudentCode) || !usedGradeCodes.Add(g.StudentCode))
                    continue;

                await InsertGradeAsync(conn, tx, sub.Id, g, ct);
            }
        }
    }

    private static async Task UpdateSchoolClassAsync(SqlConnection conn, SqlTransaction tx, SchoolClass sc, int sortOrder, CancellationToken ct)
    {
        const string sql = """
            UPDATE dbo.SchoolClasses
            SET Name = @Name,
                ClassCode = @ClassCode,
                CohortLabel = @CohortLabel,
                AcademicYears = @AcademicYears,
                MajorName = @MajorName,
                EducationLevel = @EducationLevel,
                DecisionNumber = @DecisionNumber,
                DecisionDate = @DecisionDate,
                HomeroomTeacher = @HomeroomTeacher,
                SortOrder = @SortOrder,
                UpdatedAtUtc = SYSUTCDATETIME()
            WHERE Id = @Id
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@Id", sc.Id);
        AddStr(cmd, "@Name", sc.Name);
        AddStr(cmd, "@ClassCode", sc.ClassCode);
        AddStr(cmd, "@CohortLabel", sc.CohortLabel);
        AddStr(cmd, "@AcademicYears", sc.AcademicYears);
        AddStr(cmd, "@MajorName", sc.MajorName);
        AddStr(cmd, "@EducationLevel", sc.EducationLevel);
        AddStr(cmd, "@DecisionNumber", sc.DecisionNumber);
        AddStr(cmd, "@DecisionDate", sc.DecisionDate);
        AddStr(cmd, "@HomeroomTeacher", sc.HomeroomTeacher);
        cmd.Parameters.AddWithValue("@SortOrder", sortOrder);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task<long> ReadClassRowVersionAsync(SqlConnection conn, SqlTransaction tx, string classId, CancellationToken ct)
    {
        await using var cmd = new SqlCommand("SELECT CAST(RowVersion AS BIGINT) FROM dbo.SchoolClasses WHERE Id = @Id", conn, tx);
        cmd.Parameters.AddWithValue("@Id", classId);
        var val = await cmd.ExecuteScalarAsync(ct);
        return val is null || val is DBNull ? 0L : Convert.ToInt64(val);
    }

    public static string GetInitScriptContent()
    {
        var candidates = new[]
        {
            Path.Combine(AppContext.BaseDirectory, "database", "SCTCCD_Init_SSMS2022.sql"),
            Path.Combine(AppContext.BaseDirectory, "SCTCCD_Init_SSMS2022.sql"),
            Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "database", "SCTCCD_Init_SSMS2022.sql")),
            Path.Combine(Directory.GetCurrentDirectory(), "database", "SCTCCD_Init_SSMS2022.sql")
        };

        foreach (var path in candidates)
        {
            if (File.Exists(path))
                return File.ReadAllText(path);
        }

        throw new FileNotFoundException("Không tìm thấy file script SCTCCD_Init_SSMS2022.sql trong thư mục cài đặt.");
    }

    private static async Task EnsureSchemaReadyAsync(SqlConnection conn, CancellationToken ct)
    {
        var missing = await GetMissingTablesAsync(conn, ct);
        if (missing.Count > 0)
        {
            throw new InvalidOperationException(
                $"CSDL SQL Server chưa có đủ bảng SCTCCD ({string.Join(", ", missing)}). Vui lòng mở SSMS 2022 và chạy file database\\SCTCCD_Init_SSMS2022.sql trước.");
        }

        // Tự động nâng cấp cột RowVersion, ExcludeFromSummary & bảng SubjectCatalog cho CSDL cũ
        await using var rvCmd = new SqlCommand("""
            IF COL_LENGTH(N'dbo.SchoolClasses', N'RowVersion') IS NULL
                ALTER TABLE dbo.SchoolClasses ADD RowVersion ROWVERSION NOT NULL;
            IF COL_LENGTH(N'dbo.Subjects', N'ExcludeFromSummary') IS NULL
                ALTER TABLE dbo.Subjects ADD ExcludeFromSummary BIT NOT NULL CONSTRAINT DF_Subjects_ExcludeFromSummary DEFAULT 0;
            IF COL_LENGTH(N'dbo.StudentGrades', N'IsLocked') IS NULL
                ALTER TABLE dbo.StudentGrades ADD IsLocked BIT NOT NULL CONSTRAINT DF_StudentGrades_IsLocked DEFAULT 0;
            IF OBJECT_ID(N'dbo.SubjectCatalog', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.SubjectCatalog
                (
                    Id                 NVARCHAR(64)   NOT NULL CONSTRAINT PK_SubjectCatalog PRIMARY KEY,
                    SubjectCode        NVARCHAR(100)  NOT NULL CONSTRAINT DF_SubjectCatalog_SubjectCode DEFAULT N'',
                    Name               NVARCHAR(250)  NOT NULL,
                    Credits            FLOAT          NOT NULL CONSTRAINT DF_SubjectCatalog_Credits DEFAULT 3,
                    ExcludeFromSummary BIT            NOT NULL CONSTRAINT DF_SubjectCatalog_Exclude DEFAULT 0,
                    Note               NVARCHAR(300)  NOT NULL CONSTRAINT DF_SubjectCatalog_Note DEFAULT N'',
                    SortOrder          INT            NOT NULL CONSTRAINT DF_SubjectCatalog_SortOrder DEFAULT 0,
                    UpdatedAtUtc       DATETIME2      NOT NULL CONSTRAINT DF_SubjectCatalog_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
                CREATE INDEX IX_SubjectCatalog_SubjectCode ON dbo.SubjectCatalog (SubjectCode);
                CREATE INDEX IX_SubjectCatalog_Name ON dbo.SubjectCatalog (Name);
            END
            IF OBJECT_ID(N'dbo.CohortAcademicYears', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.CohortAcademicYears
                (
                    CohortLabel   NVARCHAR(100) NOT NULL CONSTRAINT PK_CohortAcademicYears PRIMARY KEY,
                    AcademicYears NVARCHAR(100) NOT NULL,
                    UpdatedAtUtc  DATETIME2     NOT NULL CONSTRAINT DF_CohortAcademicYears_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
            END
            IF OBJECT_ID(N'dbo.ExamRooms', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.ExamRooms
                (
                    RoomName     NVARCHAR(150) NOT NULL CONSTRAINT PK_ExamRooms PRIMARY KEY,
                    SortOrder    INT           NOT NULL CONSTRAINT DF_ExamRooms_SortOrder DEFAULT 0,
                    UpdatedAtUtc DATETIME2     NOT NULL CONSTRAINT DF_ExamRooms_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
            END
            IF OBJECT_ID(N'dbo.ExamPaperSchedules', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.ExamPaperSchedules
                (
                    Id           NVARCHAR(64)   NOT NULL CONSTRAINT PK_ExamPaperSchedules PRIMARY KEY,
                    ClassId      NVARCHAR(64)   NOT NULL,
                    Semester     NVARCHAR(100)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_Semester DEFAULT N'',
                    SubjectCode  NVARCHAR(100)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_SubjectCode DEFAULT N'',
                    SubjectName  NVARCHAR(250)  NOT NULL,
                    Credits      FLOAT          NOT NULL CONSTRAINT DF_ExamPaperSchedules_Credits DEFAULT 3,
                    SourceLabel  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_SourceLabel DEFAULT N'DB',
                    ExamType     INT            NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamType DEFAULT 0,
                    ExamSession  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamSession DEFAULT N'Sáng',
                    ExamDateIso  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamDateIso DEFAULT N'',
                    ExamRoom     NVARCHAR(150)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamRoom DEFAULT N'',
                    IsSelected   BIT            NOT NULL CONSTRAINT DF_ExamPaperSchedules_IsSelected DEFAULT 1,
                    AddedOrder   BIGINT         NOT NULL CONSTRAINT DF_ExamPaperSchedules_AddedOrder DEFAULT 0,
                    UpdatedAtUtc DATETIME2      NOT NULL CONSTRAINT DF_ExamPaperSchedules_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
                CREATE INDEX IX_ExamPaperSchedules_ClassSem ON dbo.ExamPaperSchedules (ClassId, Semester, AddedOrder DESC);
            END
            IF OBJECT_ID(N'dbo.ConductRecords', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.ConductRecords
                (
                    Id                    NVARCHAR(64)   NOT NULL CONSTRAINT PK_ConductRecords PRIMARY KEY,
                    StudentCode           NVARCHAR(64)   NOT NULL,
                    ClassId               NVARCHAR(64)   NOT NULL CONSTRAINT DF_ConductRecords_ClassId DEFAULT N'',
                    ClassName             NVARCHAR(250)  NOT NULL CONSTRAINT DF_ConductRecords_ClassName DEFAULT N'',
                    FirstName             NVARCHAR(120)  NOT NULL CONSTRAINT DF_ConductRecords_FirstName DEFAULT N'',
                    LastName              NVARCHAR(80)   NOT NULL CONSTRAINT DF_ConductRecords_LastName DEFAULT N'',
                    BirthDate             NVARCHAR(40)   NOT NULL CONSTRAINT DF_ConductRecords_BirthDate DEFAULT N'',
                    Gender                NVARCHAR(20)   NOT NULL CONSTRAINT DF_ConductRecords_Gender DEFAULT N'',
                    AcademicYear          NVARCHAR(40)   NOT NULL CONSTRAINT DF_ConductRecords_AcademicYear DEFAULT N'',
                    Score                 FLOAT          NULL,
                    Classification        NVARCHAR(60)   NOT NULL CONSTRAINT DF_ConductRecords_Classification DEFAULT N'',
                    OverallScore          FLOAT          NULL,
                    OverallClassification NVARCHAR(60)   NOT NULL CONSTRAINT DF_ConductRecords_OverallClass DEFAULT N'',
                    UpdatedAtUtc          DATETIME2      NOT NULL CONSTRAINT DF_ConductRecords_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
                CREATE INDEX IX_ConductRecords_StudentYear ON dbo.ConductRecords (StudentCode, AcademicYear);
            END
            IF OBJECT_ID(N'dbo.DepartmentGroups', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.DepartmentGroups
                (
                    Id           NVARCHAR(64)   NOT NULL CONSTRAINT PK_DepartmentGroups PRIMARY KEY,
                    Name         NVARCHAR(200)  NOT NULL,
                    ShortName    NVARCHAR(80)   NOT NULL CONSTRAINT DF_DepartmentGroups_ShortName DEFAULT N'',
                    SortOrder    INT            NOT NULL CONSTRAINT DF_DepartmentGroups_SortOrder DEFAULT 0,
                    ClassIdsJson NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_DepartmentGroups_ClassIdsJson DEFAULT N'[]',
                    UpdatedAtUtc DATETIME2      NOT NULL CONSTRAINT DF_DepartmentGroups_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
            END
            IF OBJECT_ID(N'dbo.Teachers', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.Teachers
                (
                    Id                   NVARCHAR(64)   NOT NULL CONSTRAINT PK_Teachers PRIMARY KEY,
                    FullName             NVARCHAR(150)  NOT NULL,
                    Phone                NVARCHAR(50)   NOT NULL CONSTRAINT DF_Teachers_Phone DEFAULT N'',
                    Department           NVARCHAR(150)  NOT NULL CONSTRAINT DF_Teachers_Department DEFAULT N'',
                    Note                 NVARCHAR(300)  NOT NULL CONSTRAINT DF_Teachers_Note DEFAULT N'',
                    HomeroomClassIdsJson NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_Teachers_HomeroomIds DEFAULT N'[]',
                    SortOrder            INT            NOT NULL CONSTRAINT DF_Teachers_SortOrder DEFAULT 0,
                    UpdatedAtUtc         DATETIME2      NOT NULL CONSTRAINT DF_Teachers_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
            END
            IF OBJECT_ID(N'dbo.ConductAcademicYears', N'U') IS NULL
            BEGIN
                CREATE TABLE dbo.ConductAcademicYears
                (
                    AcademicYear NVARCHAR(40) NOT NULL CONSTRAINT PK_ConductAcademicYears PRIMARY KEY,
                    UpdatedAtUtc DATETIME2    NOT NULL CONSTRAINT DF_ConductAcademicYears_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
                );
            END
            """, conn);
        await rvCmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task<List<string>> GetMissingTablesAsync(SqlConnection conn, CancellationToken ct)
    {
        var missing = new List<string>();
        foreach (var tbl in RequiredTables)
        {
            await using var cmd = new SqlCommand("SELECT CASE WHEN OBJECT_ID(@name, N'U') IS NULL THEN 0 ELSE 1 END", conn);
            cmd.Parameters.AddWithValue("@name", tbl);
            var exists = Convert.ToInt32(await cmd.ExecuteScalarAsync(ct) ?? 0) == 1;
            if (!exists) missing.Add(tbl);
        }
        return missing;
    }

    private static async Task InsertSchoolClassAsync(SqlConnection conn, SqlTransaction tx, SchoolClass sc, int sortOrder, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.SchoolClasses
                (Id, Name, ClassCode, CohortLabel, AcademicYears, MajorName, EducationLevel, DecisionNumber, DecisionDate, HomeroomTeacher, SortOrder, UpdatedAtUtc)
            VALUES
                (@Id, @Name, @ClassCode, @CohortLabel, @AcademicYears, @MajorName, @EducationLevel, @DecisionNumber, @DecisionDate, @HomeroomTeacher, @SortOrder, SYSUTCDATETIME())
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@Id", sc.Id);
        AddStr(cmd, "@Name", sc.Name);
        AddStr(cmd, "@ClassCode", sc.ClassCode);
        AddStr(cmd, "@CohortLabel", sc.CohortLabel);
        AddStr(cmd, "@AcademicYears", sc.AcademicYears);
        AddStr(cmd, "@MajorName", sc.MajorName);
        AddStr(cmd, "@EducationLevel", sc.EducationLevel);
        AddStr(cmd, "@DecisionNumber", sc.DecisionNumber);
        AddStr(cmd, "@DecisionDate", sc.DecisionDate);
        AddStr(cmd, "@HomeroomTeacher", sc.HomeroomTeacher);
        cmd.Parameters.AddWithValue("@SortOrder", sortOrder);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task InsertStudentAsync(SqlConnection conn, SqlTransaction tx, string classId, StudentProfile st, int sortOrder, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.Students
            (
                ClassId, StudentCode, FirstName, LastName, Gender, BirthDate, ClassGroup,
                IdCardNumber, BirthPlace, Ethnicity, EthnicityCode, Religion, ClassName,
                EducationLevel, CulturalClass, Phone, AdmissionScore1, AdmissionScore2,
                AdmissionScore3, PriorityScore, AdmissionsOfficer, PermanentAddress, GraduationSystem,
                ContactAddress, HighSchoolName, GraduationYear, DiplomaSerial, MotherName,
                MotherPhone, FatherName, FatherPhone, DocWorkConfirm, DocAdmissionNotice,
                DocBirthCert, DocIdCard, DocHousehold, DocTempGrad, DocDiploma, DocOtherCert,
                DocTranscript, DocSchoolRecord, DocHealthCert, DocPhoto, TuitionPhase1, TuitionDebt,
                Decision, Status, Note, OverallClassification, OverallGpa, Province, ProvinceCode,
                District, DistrictCode, ExemptionCategory, ExemptionPercent, ConductGrade,
                DropoutFromSemester, ExtraFieldsJson, SortOrder
            )
            VALUES
            (
                @ClassId, @StudentCode, @FirstName, @LastName, @Gender, @BirthDate, @ClassGroup,
                @IdCardNumber, @BirthPlace, @Ethnicity, @EthnicityCode, @Religion, @ClassName,
                @EducationLevel, @CulturalClass, @Phone, @AdmissionScore1, @AdmissionScore2,
                @AdmissionScore3, @PriorityScore, @AdmissionsOfficer, @PermanentAddress, @GraduationSystem,
                @ContactAddress, @HighSchoolName, @GraduationYear, @DiplomaSerial, @MotherName,
                @MotherPhone, @FatherName, @FatherPhone, @DocWorkConfirm, @DocAdmissionNotice,
                @DocBirthCert, @DocIdCard, @DocHousehold, @DocTempGrad, @DocDiploma, @DocOtherCert,
                @DocTranscript, @DocSchoolRecord, @DocHealthCert, @DocPhoto, @TuitionPhase1, @TuitionDebt,
                @Decision, @Status, @Note, @OverallClassification, @OverallGpa, @Province, @ProvinceCode,
                @District, @DistrictCode, @ExemptionCategory, @ExemptionPercent, @ConductGrade,
                @DropoutFromSemester, @ExtraFieldsJson, @SortOrder
            )
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@ClassId", classId);
        AddStr(cmd, "@StudentCode", st.StudentCode);
        AddStr(cmd, "@FirstName", st.FirstName);
        AddStr(cmd, "@LastName", st.LastName);
        AddStr(cmd, "@Gender", st.Gender);
        AddStr(cmd, "@BirthDate", st.BirthDate);
        AddStr(cmd, "@ClassGroup", st.ClassGroup);
        AddStr(cmd, "@IdCardNumber", st.IdCardNumber);
        AddStr(cmd, "@BirthPlace", st.BirthPlace);
        AddStr(cmd, "@Ethnicity", st.Ethnicity);
        AddStr(cmd, "@EthnicityCode", st.EthnicityCode);
        AddStr(cmd, "@Religion", st.Religion);
        AddStr(cmd, "@ClassName", st.ClassName);
        AddStr(cmd, "@EducationLevel", st.EducationLevel);
        AddStr(cmd, "@CulturalClass", st.CulturalClass);
        AddStr(cmd, "@Phone", st.Phone);
        AddNullable(cmd, "@AdmissionScore1", st.AdmissionScore1);
        AddNullable(cmd, "@AdmissionScore2", st.AdmissionScore2);
        AddNullable(cmd, "@AdmissionScore3", st.AdmissionScore3);
        AddNullable(cmd, "@PriorityScore", st.PriorityScore);
        AddStr(cmd, "@AdmissionsOfficer", st.AdmissionsOfficer);
        AddStr(cmd, "@PermanentAddress", st.PermanentAddress);
        AddStr(cmd, "@GraduationSystem", st.GraduationSystem);
        AddStr(cmd, "@ContactAddress", st.ContactAddress);
        AddStr(cmd, "@HighSchoolName", st.HighSchoolName);
        AddStr(cmd, "@GraduationYear", st.GraduationYear);
        AddStr(cmd, "@DiplomaSerial", st.DiplomaSerial);
        AddStr(cmd, "@MotherName", st.MotherName);
        AddStr(cmd, "@MotherPhone", st.MotherPhone);
        AddStr(cmd, "@FatherName", st.FatherName);
        AddStr(cmd, "@FatherPhone", st.FatherPhone);
        cmd.Parameters.AddWithValue("@DocWorkConfirm", st.DocWorkConfirm);
        cmd.Parameters.AddWithValue("@DocAdmissionNotice", st.DocAdmissionNotice);
        cmd.Parameters.AddWithValue("@DocBirthCert", st.DocBirthCert);
        cmd.Parameters.AddWithValue("@DocIdCard", st.DocIdCard);
        cmd.Parameters.AddWithValue("@DocHousehold", st.DocHousehold);
        cmd.Parameters.AddWithValue("@DocTempGrad", st.DocTempGrad);
        cmd.Parameters.AddWithValue("@DocDiploma", st.DocDiploma);
        AddStr(cmd, "@DocOtherCert", st.DocOtherCert);
        cmd.Parameters.AddWithValue("@DocTranscript", st.DocTranscript);
        cmd.Parameters.AddWithValue("@DocSchoolRecord", st.DocSchoolRecord);
        cmd.Parameters.AddWithValue("@DocHealthCert", st.DocHealthCert);
        cmd.Parameters.AddWithValue("@DocPhoto", st.DocPhoto);
        cmd.Parameters.AddWithValue("@TuitionPhase1", st.TuitionPhase1);
        cmd.Parameters.AddWithValue("@TuitionDebt", st.TuitionDebt);
        AddStr(cmd, "@Decision", st.Decision);
        AddStr(cmd, "@Status", st.Status);
        AddStr(cmd, "@Note", st.Note);
        AddStr(cmd, "@OverallClassification", st.OverallClassification);
        AddNullable(cmd, "@OverallGpa", st.OverallGpa);
        AddStr(cmd, "@Province", st.Province);
        AddStr(cmd, "@ProvinceCode", st.ProvinceCode);
        AddStr(cmd, "@District", st.District);
        AddStr(cmd, "@DistrictCode", st.DistrictCode);
        AddStr(cmd, "@ExemptionCategory", st.ExemptionCategory);
        cmd.Parameters.AddWithValue("@ExemptionPercent", st.ExemptionPercent);
        AddStr(cmd, "@ConductGrade", st.ConductGrade);
        AddStr(cmd, "@DropoutFromSemester", st.DropoutFromSemester);
        AddStr(cmd, "@ExtraFieldsJson", JsonSerializer.Serialize(st.ExtraFields ?? new Dictionary<string, string>(), JsonOptions));
        cmd.Parameters.AddWithValue("@SortOrder", sortOrder);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task InsertSubjectAsync(SqlConnection conn, SqlTransaction tx, string classId, SubjectModule sub, int sortOrder, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.Subjects
                (Id, ClassId, Name, SubjectCode, AcademicYear, Semester, Credits, TotalHours, TheoryHours, PracticeHours,
                 TeacherName, ExamDate, ExamRoom, ExamMode, TestWeight, ExamWeight, ExcludeFromSummary, SortOrder)
            VALUES
                (@Id, @ClassId, @Name, @SubjectCode, @AcademicYear, @Semester, @Credits, @TotalHours, @TheoryHours, @PracticeHours,
                 @TeacherName, @ExamDate, @ExamRoom, @ExamMode, @TestWeight, @ExamWeight, @ExcludeFromSummary, @SortOrder)
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@Id", sub.Id);
        AddStr(cmd, "@ClassId", classId);
        AddStr(cmd, "@Name", sub.Name);
        AddStr(cmd, "@SubjectCode", sub.SubjectCode);
        AddStr(cmd, "@AcademicYear", sub.AcademicYear);
        AddStr(cmd, "@Semester", sub.Semester);
        cmd.Parameters.AddWithValue("@Credits", sub.Credits);
        cmd.Parameters.AddWithValue("@TotalHours", sub.TotalHours);
        cmd.Parameters.AddWithValue("@TheoryHours", sub.TheoryHours);
        cmd.Parameters.AddWithValue("@PracticeHours", sub.PracticeHours);
        AddStr(cmd, "@TeacherName", sub.TeacherName);
        AddStr(cmd, "@ExamDate", sub.ExamDate);
        AddStr(cmd, "@ExamRoom", sub.ExamRoom);
        cmd.Parameters.AddWithValue("@ExamMode", (int)sub.ExamMode);
        cmd.Parameters.AddWithValue("@TestWeight", sub.TestWeight);
        cmd.Parameters.AddWithValue("@ExamWeight", sub.ExamWeight);
        cmd.Parameters.AddWithValue("@ExcludeFromSummary", sub.ExcludeFromSummary);
        cmd.Parameters.AddWithValue("@SortOrder", sortOrder);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task InsertGradeAsync(SqlConnection conn, SqlTransaction tx, string subjectId, StudentSubjectGrade g, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.StudentGrades
            (
                SubjectId, StudentCode, Mark11, Mark12, Mark13, Mark14,
                Mark21, Mark22, Mark23, Mark24, Mark25, Mark26, Mark27, Mark28, Mark29, Mark210, Mark211,
                TestAverage, AbsencePercent, EligibilityOverride, ExamNumber, PaperSheets,
                SealCode, QuestionCode, WrittenScore, OralScore, SupervisorScore, EnterpriseScore,
                Exam1, Exam2, Exam3, Summary1, Summary2, Summary3, StudyGroup, AttemptCount,
                NotRegistered, TransferredGrade, Exempted, CreatedDate, CreatedBy, ModifiedDate, ModifiedBy, Note, IsLocked
            )
            VALUES
            (
                @SubjectId, @StudentCode, @Mark11, @Mark12, @Mark13, @Mark14,
                @Mark21, @Mark22, @Mark23, @Mark24, @Mark25, @Mark26, @Mark27, @Mark28, @Mark29, @Mark210, @Mark211,
                @TestAverage, @AbsencePercent, @EligibilityOverride, @ExamNumber, @PaperSheets,
                @SealCode, @QuestionCode, @WrittenScore, @OralScore, @SupervisorScore, @EnterpriseScore,
                @Exam1, @Exam2, @Exam3, @Summary1, @Summary2, @Summary3, @StudyGroup, @AttemptCount,
                @NotRegistered, @TransferredGrade, @Exempted, @CreatedDate, @CreatedBy, @ModifiedDate, @ModifiedBy, @Note, @IsLocked
            )
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@SubjectId", subjectId);
        AddStr(cmd, "@StudentCode", g.StudentCode);
        AddNullable(cmd, "@Mark11", g.Mark11);
        AddNullable(cmd, "@Mark12", g.Mark12);
        AddNullable(cmd, "@Mark13", g.Mark13);
        AddNullable(cmd, "@Mark14", g.Mark14);
        AddNullable(cmd, "@Mark21", g.Mark21);
        AddNullable(cmd, "@Mark22", g.Mark22);
        AddNullable(cmd, "@Mark23", g.Mark23);
        AddNullable(cmd, "@Mark24", g.Mark24);
        AddNullable(cmd, "@Mark25", g.Mark25);
        AddNullable(cmd, "@Mark26", g.Mark26);
        AddNullable(cmd, "@Mark27", g.Mark27);
        AddNullable(cmd, "@Mark28", g.Mark28);
        AddNullable(cmd, "@Mark29", g.Mark29);
        AddNullable(cmd, "@Mark210", g.Mark210);
        AddNullable(cmd, "@Mark211", g.Mark211);
        AddNullable(cmd, "@TestAverage", g.TestAverage);
        cmd.Parameters.AddWithValue("@AbsencePercent", g.AbsencePercent);
        cmd.Parameters.AddWithValue("@EligibilityOverride", (object?)g.EligibilityOverride ?? DBNull.Value);
        cmd.Parameters.AddWithValue("@ExamNumber", (object?)g.ExamNumber ?? DBNull.Value);
        AddStr(cmd, "@PaperSheets", g.PaperSheets);
        AddStr(cmd, "@SealCode", g.SealCode);
        AddStr(cmd, "@QuestionCode", g.QuestionCode);
        AddNullable(cmd, "@WrittenScore", g.WrittenScore);
        AddNullable(cmd, "@OralScore", g.OralScore);
        AddNullable(cmd, "@SupervisorScore", g.SupervisorScore);
        AddNullable(cmd, "@EnterpriseScore", g.EnterpriseScore);
        AddNullable(cmd, "@Exam1", g.Exam1);
        AddNullable(cmd, "@Exam2", g.Exam2);
        AddNullable(cmd, "@Exam3", g.Exam3);
        AddNullable(cmd, "@Summary1", g.Summary1);
        AddNullable(cmd, "@Summary2", g.Summary2);
        AddNullable(cmd, "@Summary3", g.Summary3);
        AddStr(cmd, "@StudyGroup", g.StudyGroup);
        cmd.Parameters.AddWithValue("@AttemptCount", g.AttemptCount);
        cmd.Parameters.AddWithValue("@NotRegistered", g.NotRegistered);
        cmd.Parameters.AddWithValue("@TransferredGrade", g.TransferredGrade);
        cmd.Parameters.AddWithValue("@Exempted", g.Exempted);
        AddStr(cmd, "@CreatedDate", g.CreatedDate);
        AddStr(cmd, "@CreatedBy", g.CreatedBy);
        AddStr(cmd, "@ModifiedDate", g.ModifiedDate);
        AddStr(cmd, "@ModifiedBy", g.ModifiedBy);
        AddStr(cmd, "@Note", g.Note);
        cmd.Parameters.AddWithValue("@IsLocked", g.IsLocked);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task InsertCustomTemplateAsync(SqlConnection conn, SqlTransaction tx, CustomTemplateDefinition tpl, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.CustomTemplates
                (Id, Name, Category, Description, SourceExcelFileName, TemplateFileBase64,
                 TargetSheetName, DataStartRow, InsertRowsPreservingFooter, ExistingSampleRowCount,
                 StudentFilterMode, CellMappingsJson, ColumnMappingsJson, CreatedAtUtc)
            VALUES
                (@Id, @Name, @Category, @Description, @SourceExcelFileName, @TemplateFileBase64,
                 @TargetSheetName, @DataStartRow, @InsertRowsPreservingFooter, @ExistingSampleRowCount,
                 @StudentFilterMode, @CellMappingsJson, @ColumnMappingsJson, @CreatedAtUtc)
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@Id", tpl.Id);
        AddStr(cmd, "@Name", tpl.Name);
        AddStr(cmd, "@Category", tpl.Category);
        AddStr(cmd, "@Description", tpl.Description);
        AddStr(cmd, "@SourceExcelFileName", tpl.SourceExcelFileName);
        AddStr(cmd, "@TemplateFileBase64", tpl.TemplateFileBase64);
        AddStr(cmd, "@TargetSheetName", tpl.TargetSheetName);
        cmd.Parameters.AddWithValue("@DataStartRow", tpl.DataStartRow);
        cmd.Parameters.AddWithValue("@InsertRowsPreservingFooter", tpl.InsertRowsPreservingFooter);
        cmd.Parameters.AddWithValue("@ExistingSampleRowCount", tpl.ExistingSampleRowCount);
        AddStr(cmd, "@StudentFilterMode", tpl.StudentFilterMode);
        AddStr(cmd, "@CellMappingsJson", JsonSerializer.Serialize(tpl.CellMappings ?? [], JsonOptions));
        AddStr(cmd, "@ColumnMappingsJson", JsonSerializer.Serialize(tpl.ColumnMappings ?? [], JsonOptions));
        cmd.Parameters.AddWithValue("@CreatedAtUtc", tpl.CreatedAtUtc == default ? DateTime.UtcNow : tpl.CreatedAtUtc);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    private static async Task InsertSubjectCatalogItemAsync(SqlConnection conn, SqlTransaction tx, SubjectCatalogItem item, int sortOrder, CancellationToken ct)
    {
        const string sql = """
            INSERT INTO dbo.SubjectCatalog
                (Id, SubjectCode, Name, Credits, ExcludeFromSummary, Note, SortOrder, UpdatedAtUtc)
            VALUES
                (@Id, @SubjectCode, @Name, @Credits, @ExcludeFromSummary, @Note, @SortOrder, SYSUTCDATETIME())
            """;
        await using var cmd = new SqlCommand(sql, conn, tx) { CommandTimeout = 30 };
        AddStr(cmd, "@Id", item.Id);
        AddStr(cmd, "@SubjectCode", item.SubjectCode);
        AddStr(cmd, "@Name", item.Name);
        cmd.Parameters.AddWithValue("@Credits", item.Credits);
        cmd.Parameters.AddWithValue("@ExcludeFromSummary", item.ExcludeFromSummary);
        AddStr(cmd, "@Note", item.Note);
        cmd.Parameters.AddWithValue("@SortOrder", sortOrder);
        await cmd.ExecuteNonQueryAsync(ct);
    }

    public async Task<(bool BrokerEnabled, bool SignalTableExists, long CurrentVersion)> CheckRealtimeSupportAsync(
        AppSettings cfg,
        string? runtimePassword = null,
        CancellationToken ct = default)
    {
        var connStr = BuildConnectionString(cfg, runtimePassword);
        await using var conn = new SqlConnection(connStr);
        await conn.OpenAsync(ct);
        return await ReadRealtimeSupportAsync(conn, ct);
    }

    private static async Task<(bool BrokerEnabled, bool SignalTableExists, long CurrentVersion)> ReadRealtimeSupportAsync(
        SqlConnection conn,
        CancellationToken ct)
    {
        bool brokerEnabled = false;
        await using (var brokerCmd = new SqlCommand(
            "SELECT ISNULL(CAST(is_broker_enabled AS INT), 0) FROM sys.databases WHERE database_id = DB_ID()", conn))
        {
            brokerEnabled = Convert.ToInt32(await brokerCmd.ExecuteScalarAsync(ct) ?? 0) == 1;
        }

        bool tableExists = false;
        await using (var tblCmd = new SqlCommand(
            "SELECT CASE WHEN OBJECT_ID(N'dbo.WorkspaceChangeSignal', N'U') IS NULL THEN 0 ELSE 1 END", conn))
        {
            tableExists = Convert.ToInt32(await tblCmd.ExecuteScalarAsync(ct) ?? 0) == 1;
        }

        long version = 0;
        if (tableExists)
        {
            await using var verCmd = new SqlCommand(
                "SELECT ISNULL(MAX(ChangeVersion), 0) FROM dbo.WorkspaceChangeSignal WHERE Id = 1", conn);
            version = Convert.ToInt64(await verCmd.ExecuteScalarAsync(ct) ?? 0);
        }

        return (brokerEnabled, tableExists, version);
    }

    private static async Task WriteSyncLogAsync(
        SqlConnection conn,
        SqlTransaction tx,
        string actionType,
        string summary,
        string clientInstanceId,
        CancellationToken ct)
    {
        if (await TableExistsAsync(conn, tx, "dbo.AppSyncLogs", ct))
        {
            const string logSql = """
                INSERT INTO dbo.AppSyncLogs (MachineName, UserName, ActionType, Summary)
                VALUES (@MachineName, @UserName, @ActionType, @Summary)
                """;
            await using var cmd = new SqlCommand(logSql, conn, tx);
            AddStr(cmd, "@MachineName", Environment.MachineName);
            AddStr(cmd, "@UserName", Environment.UserName);
            AddStr(cmd, "@ActionType", actionType);
            AddStr(cmd, "@Summary", summary);
            await cmd.ExecuteNonQueryAsync(ct);
        }

        // Bắn tín hiệu tức thì (cùng transaction) để SqlDependency trên các PC khác tự nhận cập nhật ngay lập tức
        if (await TableExistsAsync(conn, tx, "dbo.WorkspaceChangeSignal", ct))
        {
            var shortSummary = summary.Length > 290 ? summary[..290] : summary;
            const string signalSql = """
                UPDATE dbo.WorkspaceChangeSignal
                SET ChangeVersion = ChangeVersion + 1,
                    LastChangedBy = @ClientId,
                    LastChangedMachine = @MachineName,
                    LastChangedSummary = @Summary,
                    LastChangedUtc = SYSUTCDATETIME()
                WHERE Id = 1;
                IF @@ROWCOUNT = 0
                BEGIN
                    INSERT INTO dbo.WorkspaceChangeSignal (Id, ChangeVersion, LastChangedBy, LastChangedMachine, LastChangedSummary, LastChangedUtc)
                    VALUES (1, 1, @ClientId, @MachineName, @Summary, SYSUTCDATETIME());
                END
                """;
            await using var sigCmd = new SqlCommand(signalSql, conn, tx);
            AddStr(sigCmd, "@ClientId", clientInstanceId);
            AddStr(sigCmd, "@MachineName", Environment.MachineName);
            AddStr(sigCmd, "@Summary", shortSummary);
            await sigCmd.ExecuteNonQueryAsync(ct);
        }
    }

    private static async Task<bool> TableExistsAsync(SqlConnection conn, SqlTransaction tx, string tableName, CancellationToken ct)
    {
        await using var cmd = new SqlCommand("SELECT CASE WHEN OBJECT_ID(@name, N'U') IS NULL THEN 0 ELSE 1 END", conn, tx);
        cmd.Parameters.AddWithValue("@name", tableName);
        return Convert.ToInt32(await cmd.ExecuteScalarAsync(ct) ?? 0) == 1;
    }

    private static void AddStr(SqlCommand cmd, string name, string? val)
        => cmd.Parameters.AddWithValue(name, val ?? string.Empty);

    private static void AddNullable(SqlCommand cmd, string name, double? val)
        => cmd.Parameters.AddWithValue(name, val.HasValue ? val.Value : DBNull.Value);

    private static string GetStr(SqlDataReader r, int idx, string fallback = "")
        => r.IsDBNull(idx) ? fallback : r.GetString(idx);

    private static bool GetBool(SqlDataReader r, int idx, bool fallback = false)
        => r.IsDBNull(idx) ? fallback : r.GetBoolean(idx);

    private static int GetInt(SqlDataReader r, int idx, int fallback = 0)
        => r.IsDBNull(idx) ? fallback : r.GetInt32(idx);

    private static double GetDouble(SqlDataReader r, int idx, double fallback = 0)
        => r.IsDBNull(idx) ? fallback : Convert.ToDouble(r.GetValue(idx));

    private static double? GetNullableDouble(SqlDataReader r, int idx)
        => r.IsDBNull(idx) ? null : Convert.ToDouble(r.GetValue(idx));

    private static int? GetNullableInt(SqlDataReader r, int idx)
        => r.IsDBNull(idx) ? null : r.GetInt32(idx);
}
