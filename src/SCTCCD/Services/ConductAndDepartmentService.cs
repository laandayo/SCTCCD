using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using SCTCCD.Models;

namespace SCTCCD.Services;

public sealed record ConductImportResult(
    int ImportedCount,
    int UpdatedCount,
    List<string> YearsDetected,
    int MatchedClassesCount,
    string Message);

public sealed record AutoEstimateConductResult(
    int CreatedCount,
    int UpdatedCount,
    int SkippedNoGpaCount,
    int SkippedExistingCount,
    string AcademicYear,
    string SemesterName,
    string Message);

public sealed record SwapConductYearResult(
    int AffectedCount,
    string FromYear,
    string ToYear,
    bool WasSwapped,
    string Message);

public sealed record ExcelSheetInfo(
    string FilePath,
    string FileName,
    string SheetName,
    int UsedRowCount,
    bool IsSelectedByDefault);

public sealed class ConductImportPreviewRow
{
    public bool IsSelected { get; set; } = true;
    public string StudentCode { get; set; } = string.Empty;
    public string ClassId { get; set; } = string.Empty;
    public string ClassName { get; set; } = string.Empty;
    public string FirstName { get; set; } = string.Empty;
    public string LastName { get; set; } = string.Empty;
    public string BirthDate { get; set; } = string.Empty;
    public string Gender { get; set; } = string.Empty;
    public string AcademicYear { get; set; } = string.Empty;
    public double? Score { get; set; }
    public string Classification { get; set; } = string.Empty;
    public double? OverallScore { get; set; }
    public string OverallClassification { get; set; } = string.Empty;
    public string SourceSheet { get; set; } = string.Empty;
    public string SourceFile { get; set; } = string.Empty;
    public string MatchStatus { get; set; } = string.Empty;

    public string FullName => $"{FirstName} {LastName}".Trim();
}

public static class ConductAndDepartmentService
{
    private static readonly Regex YearRangeRegex = new(@"(20\d{2})\s*[-–—/]\s*(20\d{2})", RegexOptions.Compiled);
    private static readonly Regex FourDigitYearRegex = new(@"(20\d{2})", RegexOptions.Compiled);
    private static readonly Regex ClassLabelRegex = new(@"Lớp\s*:\s*([^\r\n]+?)(?:\s{2,}|Khoa\s*:|Khóa\s*học\s*:|$)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    public static string NormalizeAcademicYear(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var m = YearRangeRegex.Match(raw);
        if (m.Success)
            return $"{m.Groups[1].Value}-{m.Groups[2].Value}";
        return raw.Trim().Replace(" ", string.Empty).Replace('–', '-').Replace('—', '-');
    }

    /// <summary>
    /// Quy đổi Niên khóa lớp + Học kỳ -> Năm học rèn luyện tương ứng.
    /// Ví dụ: niên khóa "2025 - 2027": Kỳ 1, 2 -> "2025-2026"; Kỳ 3, 4 -> "2026-2027"; Kỳ 5, 6 -> "2027-2028".
    /// </summary>
    public static string ResolveConductAcademicYearForSemester(string? classAcademicYears, int semesterNumber)
    {
        int startYear = 0;
        if (!string.IsNullOrWhiteSpace(classAcademicYears))
        {
            var m = FourDigitYearRegex.Match(classAcademicYears);
            if (m.Success && int.TryParse(m.Groups[1].Value, out var y))
                startYear = y;
        }
        if (startYear <= 0)
            startYear = DateTime.Now.Year;

        int yearOffset = semesterNumber <= 0 ? 0 : (semesterNumber - 1) / 2;
        int y1 = startYear + yearOffset;
        return $"{y1}-{y1 + 1}";
    }

    public static int ResolveLatestNonEmptySemester(SchoolClass sc)
    {
        if (sc is null || sc.Subjects.Count == 0) return 1;

        for (int sem = 6; sem >= 1; sem--)
        {
            bool hasGrades = sc.Subjects.Any(sub =>
                SemesterCatalog.GetSemesterNumber(sub.Semester) == sem &&
                sub.Grades.Any(g => g.EffectiveFinalScore.HasValue || g.TestAverage.HasValue || g.Exam1.HasValue));
            if (hasGrades) return sem;
        }

        for (int sem = 6; sem >= 1; sem--)
        {
            bool hasSubjects = sc.Subjects.Any(sub => SemesterCatalog.GetSemesterNumber(sub.Semester) == sem);
            if (hasSubjects) return sem;
        }

        return 1;
    }

    public static string? NormalizeConductBucket(string? rawClassification, double? score)
    {
        var s = rawClassification?.Trim().ToLowerInvariant() ?? string.Empty;
        if (!string.IsNullOrEmpty(s))
        {
            if (s.Contains("xuất sắc") || s == "xs") return "Xuất sắc";
            if (s.Contains("tốt") || s.Contains("giỏi")) return "Tốt";
            if (s.Contains("tb khá") || s.Contains("trung bình khá") || s.Contains("trung bình") || s == "tb") return "TB";
            if (s.Contains("khá")) return "Khá";
            if (s.Contains("yếu") || s.Contains("kém")) return "Yếu";
            if (s.Contains("kxl") || s.Contains("không xếp loại")) return null;
        }

        if (score.HasValue)
        {
            double v = score.Value;
            if (v >= 90) return "Xuất sắc";
            if (v >= 80) return "Tốt";
            if (v >= 65) return "Khá";
            if (v >= 50) return "TB";
            return "Yếu";
        }

        return null;
    }

    public static string ClassifyConductScore(double? score)
    {
        if (!score.HasValue) return string.Empty;
        double v = score.Value;
        if (v >= 90) return "Xuất sắc";
        if (v >= 80) return "Tốt";
        if (v >= 65) return "Khá";
        if (v >= 50) return "Trung bình";
        if (v >= 35) return "Yếu";
        return "Kém";
    }

    public static string? NormalizeAcademicBucket(string? rawRank)
    {
        var s = rawRank?.Trim().ToLowerInvariant() ?? string.Empty;
        if (string.IsNullOrEmpty(s)) return null;
        if (s.Contains("xuất sắc") || s == "xs") return "Xuất sắc";
        if (s.Contains("giỏi")) return "Giỏi";
        if (s.Contains("trung bình khá") || s.Contains("tb khá") || s.Contains("trung bình") || s == "tb") return "TB";
        if (s.Contains("khá")) return "Khá";
        if (s.Contains("yếu") || s.Contains("kém")) return "Yếu";
        return null;
    }

    /// <summary>
    /// Liệt kê toàn bộ worksheet của các file Excel (.xlsx/.xlsm) để người dùng chọn sheet cụ thể trước khi import.
    /// </summary>
    public static List<ExcelSheetInfo> GetExcelSheetsForFiles(IReadOnlyList<string> filePaths)
    {
        var sheets = new List<ExcelSheetInfo>();
        foreach (var path in filePaths)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext is not (".xlsx" or ".xlsm")) continue;

            var fileName = Path.GetFileName(path);
            using var wb = new XLWorkbook(path);
            foreach (var ws in wb.Worksheets)
            {
                int rows = ws.RangeUsed()?.RowCount() ?? 0;
                sheets.Add(new ExcelSheetInfo(path, fileName, ws.Name, rows, rows > 0));
            }
        }
        return sheets;
    }

    /// <summary>
    /// Đọc nhiều file Excel (.xlsx) hoặc Word (.docx) rèn luyện thành danh sách Preview để người dùng kiểm tra &amp; sửa tay trước khi lưu vào Database.
    /// </summary>
    public static List<ConductImportPreviewRow> ParseConductFilesForPreview(
        CohortWorkspace workspace,
        IReadOnlyList<string> filePaths,
        IReadOnlyDictionary<string, HashSet<string>>? selectedSheetsByFile = null,
        SchoolClass? defaultPreferredClass = null)
    {
        var previewRows = new List<ConductImportPreviewRow>();
        foreach (var path in filePaths)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".docx")
            {
                previewRows.AddRange(ParseConductWordDocx(workspace, path, defaultPreferredClass));
            }
            else if (ext is ".xlsx" or ".xlsm")
            {
                HashSet<string>? allowedSheets = null;
                if (selectedSheetsByFile is not null)
                {
                    if (!selectedSheetsByFile.TryGetValue(path, out allowedSheets))
                    {
                        foreach (var kv in selectedSheetsByFile)
                        {
                            if (string.Equals(kv.Key, path, StringComparison.OrdinalIgnoreCase))
                            {
                                allowedSheets = kv.Value;
                                break;
                            }
                        }
                    }
                }
                previewRows.AddRange(ParseConductExcelForPreview(workspace, path, allowedSheets, defaultPreferredClass));
            }
        }
        return previewRows;
    }

    public static ConductImportResult ImportConductExcel(CohortWorkspace workspace, string filePath)
    {
        var rows = ParseConductFilesForPreview(workspace, [filePath]);
        return CommitConductPreviewRows(workspace, rows);
    }

    public static ConductImportResult CommitConductPreviewRows(
        CohortWorkspace workspace,
        IReadOnlyList<ConductImportPreviewRow> selectedRows)
    {
        var recordLookup = new Dictionary<string, ConductRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var rec in workspace.ConductRecords)
        {
            var key = BuildRecordKey(rec.StudentCode, rec.AcademicYear);
            if (!recordLookup.ContainsKey(key))
                recordLookup[key] = rec;
        }

        int imported = 0;
        int updated = 0;
        var yearsFound = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var matchedClassIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var row in selectedRows.Where(r => r.IsSelected))
        {
            var year = NormalizeAcademicYear(row.AcademicYear);
            if (string.IsNullOrWhiteSpace(year)) continue;
            yearsFound.Add(year);
            if (!workspace.ConductAcademicYears.Any(y => y.Equals(year, StringComparison.OrdinalIgnoreCase)))
                workspace.ConductAcademicYears.Add(year);

            var code = row.StudentCode?.Trim() ?? string.Empty;
            var fallbackKey = string.IsNullOrWhiteSpace(code)
                ? $"NAME:{NormalizeCompareText(row.FullName)}|{NormalizeDateForMatch(row.BirthDate)}|{year}"
                : BuildRecordKey(code, year);

            if (!string.IsNullOrWhiteSpace(row.ClassId))
                matchedClassIds.Add(row.ClassId);

            if (recordLookup.TryGetValue(fallbackKey, out var existing))
            {
                if (!string.IsNullOrWhiteSpace(row.ClassId)) existing.ClassId = row.ClassId;
                if (!string.IsNullOrWhiteSpace(row.ClassName)) existing.ClassName = row.ClassName;
                if (!string.IsNullOrWhiteSpace(row.FirstName)) existing.FirstName = row.FirstName.Trim();
                if (!string.IsNullOrWhiteSpace(row.LastName)) existing.LastName = row.LastName.Trim();
                if (!string.IsNullOrWhiteSpace(row.BirthDate)) existing.BirthDate = row.BirthDate.Trim();
                if (!string.IsNullOrWhiteSpace(row.Gender)) existing.Gender = row.Gender.Trim();
                if (row.Score.HasValue) existing.Score = row.Score;
                if (!string.IsNullOrWhiteSpace(row.Classification)) existing.Classification = row.Classification.Trim();
                if (row.OverallScore.HasValue) existing.OverallScore = row.OverallScore;
                if (!string.IsNullOrWhiteSpace(row.OverallClassification)) existing.OverallClassification = row.OverallClassification.Trim();
                updated++;
            }
            else
            {
                var rec = new ConductRecord
                {
                    StudentCode = code,
                    ClassId = row.ClassId,
                    ClassName = row.ClassName,
                    FirstName = row.FirstName.Trim(),
                    LastName = row.LastName.Trim(),
                    BirthDate = row.BirthDate.Trim(),
                    Gender = row.Gender.Trim(),
                    AcademicYear = year,
                    Score = row.Score,
                    Classification = row.Classification.Trim(),
                    OverallScore = row.OverallScore,
                    OverallClassification = row.OverallClassification.Trim()
                };
                workspace.ConductRecords.Add(rec);
                recordLookup[fallbackKey] = rec;
                imported++;
            }
        }

        workspace.ConductAcademicYears.Sort(StringComparer.OrdinalIgnoreCase);
        var yearsList = yearsFound.OrderBy(y => y, StringComparer.OrdinalIgnoreCase).ToList();
        var msg = (imported + updated) == 0
            ? "Không có dòng dữ liệu rèn luyện nào được chọn để import."
            : $"Đã nạp {imported} mới, cập nhật {updated} bản ghi rèn luyện ({string.Join(", ", yearsList)}) • Khớp {matchedClassIds.Count} lớp.";

        return new ConductImportResult(imported, updated, yearsList, matchedClassIds.Count, msg);
    }

    public static bool RecordBelongsToClass(ConductRecord r, SchoolClass sc, HashSet<string>? classStudentCodes = null)
    {
        if (!string.IsNullOrWhiteSpace(r.ClassId) &&
            string.Equals(r.ClassId, sc.Id, StringComparison.OrdinalIgnoreCase))
            return true;
        if (!string.IsNullOrWhiteSpace(r.ClassName) &&
            string.Equals(r.ClassName.Trim(), sc.Name.Trim(), StringComparison.OrdinalIgnoreCase))
            return true;
        if (classStudentCodes is not null &&
            !string.IsNullOrWhiteSpace(r.StudentCode) &&
            classStudentCodes.Contains(r.StudentCode.Trim()))
            return true;
        return false;
    }

    public static SwapConductYearResult SwapOrMoveConductAcademicYear(
        CohortWorkspace workspace,
        SchoolClass sc,
        string rawFromYear,
        string rawToYear)
    {
        var fromYear = NormalizeAcademicYear(rawFromYear);
        var toYear = NormalizeAcademicYear(rawToYear);
        if (string.IsNullOrWhiteSpace(fromYear) || string.IsNullOrWhiteSpace(toYear))
            return new SwapConductYearResult(0, fromYear, toYear, false, "Vui lòng chọn/nhập đủ cả 2 năm học hợp lệ (VD: 2025-2026).");
        if (string.Equals(fromYear, toYear, StringComparison.OrdinalIgnoreCase))
            return new SwapConductYearResult(0, fromYear, toYear, false, "Hai năm học phải khác nhau.");

        if (!workspace.ConductAcademicYears.Any(y => y.Equals(fromYear, StringComparison.OrdinalIgnoreCase)))
            workspace.ConductAcademicYears.Add(fromYear);
        if (!workspace.ConductAcademicYears.Any(y => y.Equals(toYear, StringComparison.OrdinalIgnoreCase)))
            workspace.ConductAcademicYears.Add(toYear);
        workspace.ConductAcademicYears.Sort(StringComparer.OrdinalIgnoreCase);

        var studentCodes = sc.Students
            .Select(s => s.StudentCode.Trim())
            .Where(c => !string.IsNullOrEmpty(c))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var fromRecs = workspace.ConductRecords
            .Where(r => RecordBelongsToClass(r, sc, studentCodes) &&
                        NormalizeAcademicYear(r.AcademicYear).Equals(fromYear, StringComparison.OrdinalIgnoreCase))
            .ToList();
        var toRecs = workspace.ConductRecords
            .Where(r => RecordBelongsToClass(r, sc, studentCodes) &&
                        NormalizeAcademicYear(r.AcademicYear).Equals(toYear, StringComparison.OrdinalIgnoreCase))
            .ToList();

        if (fromRecs.Count == 0 && toRecs.Count == 0)
            return new SwapConductYearResult(0, fromYear, toYear, false, $"Lớp '{sc.Name}' chưa có bản ghi nào ở năm {fromYear} hoặc {toYear}.");

        static bool HasValue(ConductRecord r) => r.Score.HasValue || !string.IsNullOrWhiteSpace(r.Classification);
        bool fromHasData = fromRecs.Any(HasValue);
        bool toHasData = toRecs.Any(HasValue);

        if ((fromHasData && toHasData) || (!fromHasData && !toHasData && fromRecs.Count > 0 && toRecs.Count > 0))
        {
            foreach (var r in fromRecs) r.AcademicYear = toYear;
            foreach (var r in toRecs) r.AcademicYear = fromYear;
            return new SwapConductYearResult(
                fromRecs.Count + toRecs.Count,
                fromYear,
                toYear,
                true,
                $"Đã hoán đổi dữ liệu rèn luyện của lớp '{sc.Name}': {fromRecs.Count} bản ghi {fromYear} ↔ {toRecs.Count} bản ghi {toYear}.");
        }

        if (fromHasData || (!toHasData && fromRecs.Count > 0))
        {
            if (toRecs.Count > 0)
            {
                var removeIds = toRecs.Select(r => r.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);
                workspace.ConductRecords.RemoveAll(r => removeIds.Contains(r.Id));
            }
            foreach (var r in fromRecs) r.AcademicYear = toYear;
            return new SwapConductYearResult(
                fromRecs.Count,
                fromYear,
                toYear,
                false,
                $"Đã chuyển {fromRecs.Count} bản ghi rèn luyện của lớp '{sc.Name}' từ năm {fromYear} → {toYear}.");
        }

        // Trường hợp năm nguồn trống nhưng năm đích có dữ liệu: chuyển ngược về năm nguồn
        if (fromRecs.Count > 0)
        {
            var removeIds = fromRecs.Select(r => r.Id).ToHashSet(StringComparer.OrdinalIgnoreCase);
            workspace.ConductRecords.RemoveAll(r => removeIds.Contains(r.Id));
        }
        foreach (var r in toRecs) r.AcademicYear = fromYear;
        return new SwapConductYearResult(
            toRecs.Count,
            toYear,
            fromYear,
            false,
            $"Đã chuyển {toRecs.Count} bản ghi rèn luyện của lớp '{sc.Name}' từ năm {toYear} → {fromYear}.");
    }

    public static bool RematchPreviewRowToClass(ConductImportPreviewRow row, SchoolClass targetClass)
    {
        var fullNameNorm = NormalizeCompareText(row.FullName);
        var fullNameAccentless = NormalizeAccentInsensitive(row.FullName);

        StudentProfile? hit = null;
        if (!string.IsNullOrWhiteSpace(row.StudentCode))
        {
            hit = targetClass.Students.FirstOrDefault(s =>
                s.StudentCode.Equals(row.StudentCode.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        if (hit is null && !string.IsNullOrEmpty(fullNameNorm) && !string.IsNullOrWhiteSpace(row.BirthDate))
        {
            hit = targetClass.Students.FirstOrDefault(s =>
                NormalizeCompareText(s.FullName) == fullNameNorm &&
                DatesMatch(s.BirthDate, row.BirthDate));
        }

        if (hit is null && !string.IsNullOrEmpty(fullNameAccentless) && !string.IsNullOrWhiteSpace(row.BirthDate))
        {
            hit = targetClass.Students.FirstOrDefault(s =>
                NormalizeAccentInsensitive(s.FullName) == fullNameAccentless &&
                DatesMatch(s.BirthDate, row.BirthDate));
        }

        if (hit is null && !string.IsNullOrEmpty(fullNameNorm))
        {
            var exactNameMatches = targetClass.Students
                .Where(s => NormalizeCompareText(s.FullName) == fullNameNorm)
                .ToList();
            if (exactNameMatches.Count == 1)
                hit = exactNameMatches[0];
        }

        if (hit is null && !string.IsNullOrEmpty(fullNameAccentless))
        {
            var accentMatches = targetClass.Students
                .Where(s => NormalizeAccentInsensitive(s.FullName) == fullNameAccentless)
                .ToList();
            if (accentMatches.Count == 1)
                hit = accentMatches[0];
        }

        if (hit is not null)
        {
            row.StudentCode = hit.StudentCode;
            row.ClassId = targetClass.Id;
            row.ClassName = targetClass.Name;
            if (string.IsNullOrWhiteSpace(row.FirstName)) row.FirstName = hit.FirstName;
            if (string.IsNullOrWhiteSpace(row.LastName)) row.LastName = hit.LastName;
            if (string.IsNullOrWhiteSpace(row.Gender)) row.Gender = hit.Gender;
            if (string.IsNullOrWhiteSpace(row.BirthDate)) row.BirthDate = hit.BirthDate;
            row.MatchStatus = "✅ Khớp HV";
            return true;
        }

        row.ClassId = targetClass.Id;
        row.ClassName = targetClass.Name;
        row.MatchStatus = "⚠️ Chưa khớp Mã SV";
        return false;
    }

    public static int EnsureBlankConductRowsForClassAndYear(CohortWorkspace workspace, SchoolClass sc, string rawYear)
    {
        var year = NormalizeAcademicYear(rawYear);
        if (string.IsNullOrWhiteSpace(year)) return 0;

        if (!workspace.ConductAcademicYears.Any(y => y.Equals(year, StringComparison.OrdinalIgnoreCase)))
        {
            workspace.ConductAcademicYears.Add(year);
            workspace.ConductAcademicYears.Sort(StringComparer.OrdinalIgnoreCase);
        }

        int created = 0;
        foreach (var st in sc.Students.Where(s => !s.IsFlaggedDropped))
        {
            bool exists = workspace.ConductRecords.Any(r =>
                r.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase) &&
                NormalizeAcademicYear(r.AcademicYear).Equals(year, StringComparison.OrdinalIgnoreCase));
            if (exists) continue;

            workspace.ConductRecords.Add(new ConductRecord
            {
                StudentCode = st.StudentCode,
                ClassId = sc.Id,
                ClassName = sc.Name,
                FirstName = st.FirstName,
                LastName = st.LastName,
                BirthDate = st.BirthDate,
                Gender = st.Gender,
                AcademicYear = year
            });
            created++;
        }
        return created;
    }

    /// <summary>
    /// Tính điểm rèn luyện tự động (tính bẩn) cho một lớp và năm học dựa trên điểm tổng kết học tập của học kỳ được chọn.
    /// Quy tắc mặc định: GPA &lt; 7.0 -&gt; 71đ (Khá); GPA &gt;= 7.0 -&gt; 73đ (Khá).
    /// </summary>
    public static AutoEstimateConductResult AutoEstimateConductScoresForClass(
        CohortWorkspace workspace,
        SchoolClass sc,
        string rawAcademicYear,
        int semesterNumber,
        bool overwriteExisting = true,
        double threshold = 7.0,
        double scoreBelowThreshold = 71.0,
        double scoreAtOrAboveThreshold = 73.0)
    {
        var year = NormalizeAcademicYear(rawAcademicYear);
        var semName = SemesterCatalog.All.FirstOrDefault(x => x.Number == semesterNumber)?.CanonicalName
            ?? $"Học kỳ {semesterNumber}";
        if (string.IsNullOrWhiteSpace(year))
        {
            return new AutoEstimateConductResult(
                0, 0, 0, 0, string.Empty, semName,
                "Năm học rèn luyện không hợp lệ (định dạng YYYY-YYYY, ví dụ 2025-2026).");
        }

        if (!workspace.ConductAcademicYears.Any(y => y.Equals(year, StringComparison.OrdinalIgnoreCase)))
        {
            workspace.ConductAcademicYears.Add(year);
            workspace.ConductAcademicYears.Sort(StringComparer.OrdinalIgnoreCase);
        }

        var synthesis = GradeCalculator.BuildSemesterSynthesis(sc, semName);
        var countedSubjectIds = synthesis.Subjects
            .Where(s => !s.ExcludeFromSummary)
            .Select(s => s.Id)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var recordLookup = new Dictionary<string, ConductRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var rec in workspace.ConductRecords)
        {
            var key = BuildRecordKey(rec.StudentCode, rec.AcademicYear);
            if (!recordLookup.ContainsKey(key))
                recordLookup[key] = rec;
        }

        int created = 0;
        int updated = 0;
        int skippedNoGpa = 0;
        int skippedExisting = 0;

        foreach (var row in synthesis.Rows.Where(r => !r.IsFlaggedDroppedInSemester))
        {
            bool hasCountedGrade = row.SubjectGrades.Any(kv =>
                countedSubjectIds.Contains(kv.Key) && kv.Value.EffectiveFinalScore.HasValue);
            if (!row.SemesterGpa.HasValue || !hasCountedGrade)
            {
                skippedNoGpa++;
                continue;
            }

            double score = row.SemesterGpa.Value < threshold
                ? scoreBelowThreshold
                : scoreAtOrAboveThreshold;
            string rank = NormalizeConductBucket(null, score) ?? "Khá";
            var key = BuildRecordKey(row.Student.StudentCode, year);

            if (recordLookup.TryGetValue(key, out var existing))
            {
                if (!overwriteExisting && existing.Score.HasValue)
                {
                    skippedExisting++;
                    continue;
                }

                existing.ClassId = sc.Id;
                existing.ClassName = sc.Name;
                existing.FirstName = row.Student.FirstName;
                existing.LastName = row.Student.LastName;
                existing.BirthDate = row.Student.BirthDate;
                existing.Gender = row.Student.Gender;
                existing.Score = score;
                existing.Classification = rank;
                updated++;
            }
            else
            {
                var rec = new ConductRecord
                {
                    StudentCode = row.Student.StudentCode,
                    ClassId = sc.Id,
                    ClassName = sc.Name,
                    FirstName = row.Student.FirstName,
                    LastName = row.Student.LastName,
                    BirthDate = row.Student.BirthDate,
                    Gender = row.Student.Gender,
                    AcademicYear = year,
                    Score = score,
                    Classification = rank
                };
                workspace.ConductRecords.Add(rec);
                recordLookup[key] = rec;
                created++;
            }
        }

        var parts = new List<string>
        {
            $"Đã tính điểm rèn luyện năm {year} cho lớp '{sc.Name}' theo {semName}: thêm mới {created}, cập nhật {updated}."
        };
        if (skippedNoGpa > 0)
            parts.Add($"Bỏ qua {skippedNoGpa} HV chưa có điểm tổng kết học tập.");
        if (skippedExisting > 0)
            parts.Add($"Giữ nguyên {skippedExisting} HV đã có điểm rèn luyện.");

        return new AutoEstimateConductResult(
            created,
            updated,
            skippedNoGpa,
            skippedExisting,
            year,
            semName,
            string.Join(" ", parts));
    }

    // =========================================================================
    // PARSER EXCEL (.xlsx): linh hoạt theo từ khóa (đa năm, tổng kết năm, mẫu Ảnh 2...)
    // =========================================================================
    private static List<ConductImportPreviewRow> ParseConductExcelForPreview(
        CohortWorkspace workspace,
        string filePath,
        HashSet<string>? allowedSheets = null,
        SchoolClass? defaultPreferredClass = null)
    {
        var results = new List<ConductImportPreviewRow>();
        var fileName = Path.GetFileName(filePath);
        var studentToClass = BuildStudentCodeLookup(workspace);

        using var wb = new XLWorkbook(filePath);
        foreach (var ws in wb.Worksheets)
        {
            if (allowedSheets is not null && !allowedSheets.Contains(ws.Name)) continue;

            var rangeUsed = ws.RangeUsed();
            if (rangeUsed is null) continue;

            int firstRow = rangeUsed.FirstRow().RowNumber();
            int lastRow = rangeUsed.LastRow().RowNumber();
            int lastCol = rangeUsed.LastColumn().ColumnNumber();

            // 1. Thử định dạng tổng hợp nhiều năm học (có cột năm YYYY-YYYY ở header)
            var multiYearRows = TryParseMultiYearExcelSheet(ws, firstRow, lastRow, lastCol, fileName, studentToClass, workspace, defaultPreferredClass);
            if (multiYearRows.Count > 0)
            {
                foreach (var r in multiYearRows) r.SourceSheet = ws.Name;
                results.AddRange(multiYearRows);
                continue;
            }

            // 2. Parser thông minh theo từ khóa (ưu tiên Tổng kết năm / Cả năm / Khoa / GVCN / HK2 / HK1)
            var evalRows = TryParseEvaluationExcelSheet(ws, firstRow, lastRow, lastCol, fileName, workspace, defaultPreferredClass);
            foreach (var r in evalRows) r.SourceSheet = ws.Name;
            results.AddRange(evalRows);
        }

        return results;
    }

    private static List<ConductImportPreviewRow> TryParseMultiYearExcelSheet(
        IXLWorksheet ws,
        int firstRow,
        int lastRow,
        int lastCol,
        string fileName,
        Dictionary<string, (string ClassId, string ClassName)> studentToClass,
        CohortWorkspace workspace,
        SchoolClass? defaultPreferredClass)
    {
        var results = new List<ConductImportPreviewRow>();
        int subHeaderRow = -1;
        int colCode = -1, colFirst = -1, colLast = -1, colFullName = -1, colDob = -1, colGender = -1;
        int colOverallScore = -1, colOverallRank = -1;

        for (int r = firstRow; r <= Math.Min(lastRow, firstRow + 20); r++)
        {
            for (int c = 1; c <= lastCol; c++)
            {
                var txt = NormalizeAccentInsensitive(ws.Cell(r, c).GetString());
                if (IsStudentCodeHeader(txt))
                {
                    subHeaderRow = r;
                    break;
                }
            }
            if (subHeaderRow > 0) break;
        }
        if (subHeaderRow <= 0) return results;

        var yearBlocks = new List<(string Year, int ScoreCol, int RankCol)>();
        int parentHeaderRow = Math.Max(1, subHeaderRow - 1);

        for (int c = 1; c <= lastCol; c++)
        {
            var subTxt = NormalizeAccentInsensitive(ws.Cell(subHeaderRow, c).GetString());
            if (IsStudentCodeHeader(subTxt)) colCode = c;
            else if (subTxt.Contains("ho dem") || subTxt.Contains("ho lot") || subTxt == "ho va ten dem") colFirst = c;
            else if (subTxt == "ten" || subTxt == "ten sv" || subTxt == "ten hs") colLast = c;
            else if (subTxt.Contains("ho va ten") || subTxt == "ho ten") colFullName = c;
            else if (subTxt.Contains("ngay sinh") || subTxt.Contains("nam sinh") || (subTxt.Contains("ngay") && subTxt.Contains("sinh"))) colDob = c;
            else if (subTxt.Contains("gioi tinh") || subTxt == "gt" || subTxt == "nu") colGender = c;
            else if (subTxt == "tbc" || subTxt.Contains("diem tb") || subTxt.Contains("trung binh")) colOverallScore = c;
            else if (subTxt.Contains("xep loai") || subTxt.Contains("loai tk")) colOverallRank = c;
            else if (subTxt.Contains("diem"))
            {
                var parentText = GetMergedAwareCellText(ws, parentHeaderRow, c);
                var yearMatch = YearRangeRegex.Match(parentText);
                if (yearMatch.Success)
                {
                    var normYear = $"{yearMatch.Groups[1].Value}-{yearMatch.Groups[2].Value}";
                    int rankCol = -1;
                    if (c + 1 <= lastCol)
                    {
                        var nextSubNorm = NormalizeAccentInsensitive(ws.Cell(subHeaderRow, c + 1).GetString());
                        var nextParentNorm = NormalizeAccentInsensitive(GetMergedAwareCellText(ws, parentHeaderRow, c + 1));
                        if (IsConductRankHeader(nextParentNorm, nextSubNorm, $"{nextParentNorm} {nextSubNorm}".Trim()))
                            rankCol = c + 1;
                    }
                    yearBlocks.Add((normYear, c, rankCol));
                }
            }
            else
            {
                var parentText = GetMergedAwareCellText(ws, parentHeaderRow, c);
                var parentNorm = NormalizeAccentInsensitive(parentText);
                if (IsConductRankHeader(parentNorm, subTxt, $"{parentNorm} {subTxt}".Trim()))
                {
                    bool alreadyPaired = yearBlocks.Any(b => b.RankCol == c);
                    if (!alreadyPaired)
                    {
                        var yearMatch = YearRangeRegex.Match(parentText);
                        if (!yearMatch.Success)
                            yearMatch = YearRangeRegex.Match(ws.Cell(subHeaderRow, c).GetString());
                        if (yearMatch.Success)
                        {
                            var normYear = $"{yearMatch.Groups[1].Value}-{yearMatch.Groups[2].Value}";
                            yearBlocks.Add((normYear, -1, c));
                        }
                    }
                }
            }
        }

        if (colCode <= 0 || yearBlocks.Count == 0) return results;

        for (int r = subHeaderRow + 1; r <= lastRow; r++)
        {
            var code = ws.Cell(r, colCode).GetString().Trim();
            var firstName = colFirst > 0 ? ws.Cell(r, colFirst).GetString().Trim() : string.Empty;
            var lastName = colLast > 0 ? ws.Cell(r, colLast).GetString().Trim() : string.Empty;
            if (colFullName > 0 && string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(lastName))
                (firstName, lastName) = SplitFullName(ws.Cell(r, colFullName).GetString().Trim());

            if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(lastName))
                continue;
            if (IsLikelyFooterOrHeaderRow($"{firstName} {lastName}"))
                continue;
            if (!string.IsNullOrWhiteSpace(code) && code.Length < 3 && string.IsNullOrWhiteSpace(lastName))
                continue;

            var dob = colDob > 0 ? FormatCellDate(ws.Cell(r, colDob)) : string.Empty;
            var gender = colGender > 0 ? ws.Cell(r, colGender).GetString().Trim() : string.Empty;
            var overallScore = colOverallScore > 0 ? ParseNullableDouble(ws.Cell(r, colOverallScore)) : null;
            var overallRank = colOverallRank > 0 ? ws.Cell(r, colOverallRank).GetString().Trim() : string.Empty;

            (string ClassId, string ClassName) clsInfo = (string.Empty, string.Empty);
            bool matched = !string.IsNullOrWhiteSpace(code) && studentToClass.TryGetValue(code, out clsInfo);
            foreach (var (year, scoreCol, rankCol) in yearBlocks)
            {
                var scVal = scoreCol > 0 ? ParseNullableDouble(ws.Cell(r, scoreCol)) : null;
                var rkVal = rankCol > 0 ? ws.Cell(r, rankCol).GetString().Trim() : string.Empty;
                if (scVal.HasValue && string.IsNullOrWhiteSpace(rkVal))
                    rkVal = ClassifyConductScore(scVal);

                var row = new ConductImportPreviewRow
                {
                    IsSelected = true,
                    StudentCode = code,
                    ClassId = matched ? clsInfo.ClassId : string.Empty,
                    ClassName = matched ? clsInfo.ClassName : InferClassLabelFromSheetOrCode(ws.Name, code),
                    FirstName = firstName,
                    LastName = lastName,
                    BirthDate = dob,
                    Gender = gender,
                    AcademicYear = year,
                    Score = scVal,
                    Classification = rkVal,
                    OverallScore = overallScore,
                    OverallClassification = overallRank,
                    SourceFile = fileName,
                    MatchStatus = matched ? "✅ Khớp HV" : "⚠️ Chưa khớp Mã SV"
                };

                if (!matched)
                    TryAutoMatchPreviewRow(workspace, defaultPreferredClass, null, row);
                results.Add(row);
            }
        }

        return results;
    }

    private static List<ConductImportPreviewRow> TryParseEvaluationExcelSheet(
        IXLWorksheet ws,
        int firstRow,
        int lastRow,
        int lastCol,
        string fileName,
        CohortWorkspace workspace,
        SchoolClass? defaultPreferredClass)
    {
        var results = new List<ConductImportPreviewRow>();
        string detectedYear = string.Empty;
        string detectedClassHint = string.Empty;
        int headerTopRow = -1;

        for (int r = firstRow; r <= Math.Min(lastRow, firstRow + 24); r++)
        {
            var rowTexts = Enumerable.Range(1, lastCol).Select(c => ws.Cell(r, c).GetString().Trim()).Where(t => !string.IsNullOrEmpty(t)).ToList();
            var joined = string.Join(" ", rowTexts);
            var joinedNorm = NormalizeAccentInsensitive(joined);

            if (string.IsNullOrEmpty(detectedYear))
            {
                var ym = YearRangeRegex.Match(joined);
                if (ym.Success)
                    detectedYear = $"{ym.Groups[1].Value}-{ym.Groups[2].Value}";
            }

            if (string.IsNullOrEmpty(detectedClassHint))
            {
                var cm = ClassLabelRegex.Match(joined);
                if (cm.Success)
                    detectedClassHint = cm.Groups[1].Value.Trim();
            }

            if (headerTopRow <= 0)
            {
                bool hasIdentity = joinedNorm.Contains("ho va ten") || joinedNorm.Contains("ho ten") || joinedNorm.Contains("ho dem") || IsStudentCodeRow(joinedNorm);
                bool hasContext = joinedNorm.Contains("ngay") || joinedNorm.Contains("sinh") || joinedNorm.Contains("diem") ||
                                  joinedNorm.Contains("xep loai") || joinedNorm.Contains("loai") || joinedNorm.Contains("ren luyen") ||
                                  joinedNorm.Contains("xlrl") || joinedNorm.Contains("hanh kiem") || joinedNorm.Contains("danh gia") ||
                                  joinedNorm.Contains("ma sv");
                if (hasIdentity && hasContext)
                    headerTopRow = r;
            }
        }

        if (headerTopRow <= 0) return results;

        int headerBottomRow = headerTopRow;
        for (int r = headerTopRow + 1; r <= Math.Min(lastRow, headerTopRow + 3); r++)
        {
            var joinedNorm = NormalizeAccentInsensitive(string.Join(" ", Enumerable.Range(1, lastCol).Select(c => ws.Cell(r, c).GetString().Trim())));
            if (joinedNorm.Contains("diem") || joinedNorm.Contains("xep loai") || joinedNorm.Contains("loai") ||
                joinedNorm.Contains("ho dem") || joinedNorm.Contains("nam sinh") || joinedNorm.Contains("ma sv") ||
                joinedNorm.Contains("tong so"))
            {
                headerBottomRow = r;
            }
            else
            {
                break;
            }
        }

        int colCode = -1, colFirst = -1, colLast = -1, colNameStart = -1, colNameEnd = -1, colDob = -1, colGender = -1;
        var scoreRankPairs = new List<(int Priority, int ScoreCol, int RankCol)>();

        for (int c = 1; c <= lastCol; c++)
        {
            var bandTexts = new List<string>();
            for (int r = headerTopRow; r <= headerBottomRow; r++)
            {
                var t = GetMergedAwareCellText(ws, r, c);
                if (!string.IsNullOrWhiteSpace(t)) bandTexts.Add(t);
            }
            var topText = NormalizeAccentInsensitive(GetMergedAwareCellText(ws, headerTopRow, c));
            var botText = NormalizeAccentInsensitive(GetMergedAwareCellText(ws, headerBottomRow, c));
            var combined = NormalizeAccentInsensitive(string.Join(" ", bandTexts.Distinct(StringComparer.OrdinalIgnoreCase)));

            if (colCode < 0 && (IsStudentCodeHeader(botText) || IsStudentCodeHeader(topText) || IsStudentCodeHeader(combined)))
                colCode = c;
            else if (colFirst < 0 && (botText.Contains("ho dem") || botText.Contains("ho lot") || topText.Contains("ho dem") || topText.Contains("ho lot")))
                colFirst = c;
            else if (colLast < 0 && (botText == "ten" || botText == "ten sv" || botText == "ten hs"))
                colLast = c;

            if (colNameStart < 0 && (topText.Contains("ho va ten") || topText.Contains("ho ten") || botText.Contains("ho va ten") || botText == "ho ten"))
            {
                var cell = ws.Cell(headerTopRow, c);
                colNameStart = c;
                colNameEnd = cell.IsMerged() ? cell.MergedRange().LastColumn().ColumnNumber() : c;
            }

            if (colDob < 0 && ((combined.Contains("ngay") && combined.Contains("sinh")) || combined.Contains("nam sinh") || combined == "ns"))
                colDob = c;

            if (colGender < 0 && (combined.Contains("gioi tinh") || combined == "gt"))
                colGender = c;

            if (IsAcademicOnlyHeader(combined))
                continue;

            bool isScoreCol = botText.Contains("diem") || botText.Contains("drl") || botText.Contains("tbc") ||
                              (headerTopRow == headerBottomRow && (combined.Contains("diem") || combined.Contains("drl") || combined.Contains("tbc")));
            bool isRankCol = !isScoreCol && IsConductRankHeader(topText, botText, combined);

            if (isScoreCol)
            {
                int rankCol = -1;
                if (c + 1 <= lastCol)
                {
                    var nextBot = NormalizeAccentInsensitive(GetMergedAwareCellText(ws, headerBottomRow, c + 1));
                    var nextTop = NormalizeAccentInsensitive(GetMergedAwareCellText(ws, headerTopRow, c + 1));
                    var nextCombined = $"{nextTop} {nextBot}".Trim();
                    if (!IsAcademicOnlyHeader(nextCombined) && IsConductRankHeader(nextTop, nextBot, nextCombined))
                        rankCol = c + 1;
                }
                int priority = DetermineSmartConductColumnPriority(topText, botText, combined);
                scoreRankPairs.Add((priority, c, rankCol));
            }
            else if (isRankCol)
            {
                bool alreadyPaired = scoreRankPairs.Any(p => p.RankCol == c);
                if (!alreadyPaired)
                {
                    int priority = Math.Max(20, DetermineSmartConductColumnPriority(topText, botText, combined) - 5);
                    scoreRankPairs.Add((priority, -1, c));
                }
            }
        }

        if ((colCode < 0 && colNameStart < 0 && colFirst < 0) || scoreRankPairs.Count == 0) return results;

        var orderedPairs = scoreRankPairs
            .OrderByDescending(p => p.Priority)
            .ThenByDescending(p => p.ScoreCol >= 0 ? 1 : 0)
            .ThenByDescending(p => Math.Max(p.ScoreCol, p.RankCol))
            .ToList();

        var detectedClass = MatchClassByHint(workspace.Classes, detectedClassHint);
        var activePreferred = defaultPreferredClass ?? detectedClass;
        if (string.IsNullOrWhiteSpace(detectedYear))
            detectedYear = ResolveConductAcademicYearForSemester(activePreferred?.AcademicYears, 1);

        for (int r = headerBottomRow + 1; r <= lastRow; r++)
        {
            var code = colCode > 0 ? ws.Cell(r, colCode).GetString().Trim() : string.Empty;
            string firstName = string.Empty;
            string lastName = string.Empty;

            if (colFirst > 0 && colLast > 0)
            {
                firstName = ws.Cell(r, colFirst).GetString().Trim();
                lastName = ws.Cell(r, colLast).GetString().Trim();
            }
            else if (colNameStart > 0)
            {
                if (colNameEnd > colNameStart)
                {
                    firstName = ws.Cell(r, colNameStart).GetString().Trim();
                    lastName = ws.Cell(r, colNameStart + 1).GetString().Trim();
                    if (string.IsNullOrWhiteSpace(lastName))
                        (firstName, lastName) = SplitFullName(firstName);
                }
                else
                {
                    (firstName, lastName) = SplitFullName(ws.Cell(r, colNameStart).GetString().Trim());
                }
            }

            var fullName = $"{firstName} {lastName}".Trim();
            if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(fullName)) continue;
            if (IsLikelyFooterOrHeaderRow(fullName)) continue;

            var dob = colDob > 0 ? FormatCellDate(ws.Cell(r, colDob)) : string.Empty;
            var gender = colGender > 0 ? ws.Cell(r, colGender).GetString().Trim() : string.Empty;

            double? chosenScore = null;
            string chosenRank = string.Empty;
            foreach (var (_, scCol, rkCol) in orderedPairs)
            {
                var s = scCol > 0 ? ParseNullableDouble(ws.Cell(r, scCol)) : null;
                var rk = rkCol > 0 ? ws.Cell(r, rkCol).GetString().Trim() : string.Empty;
                if (!s.HasValue && scCol > 0 && rkCol <= 0)
                {
                    var cellText = ws.Cell(r, scCol).GetString().Trim();
                    if (!string.IsNullOrWhiteSpace(cellText) && NormalizeConductBucket(cellText, null) is not null)
                        rk = cellText;
                }
                if (s.HasValue || !string.IsNullOrWhiteSpace(rk))
                {
                    chosenScore = s;
                    chosenRank = rk;
                    break;
                }
            }

            if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(dob) && !chosenScore.HasValue && string.IsNullOrWhiteSpace(chosenRank))
                continue;

            if (chosenScore.HasValue && string.IsNullOrWhiteSpace(chosenRank))
                chosenRank = ClassifyConductScore(chosenScore);

            var preview = new ConductImportPreviewRow
            {
                IsSelected = true,
                StudentCode = code,
                FirstName = firstName,
                LastName = lastName,
                BirthDate = dob,
                Gender = gender,
                AcademicYear = detectedYear,
                Score = chosenScore,
                Classification = chosenRank,
                ClassName = activePreferred?.Name ?? detectedClassHint,
                ClassId = activePreferred?.Id ?? string.Empty,
                SourceFile = fileName,
                MatchStatus = "⚠️ Chưa khớp Mã SV"
            };

            TryAutoMatchPreviewRow(workspace, defaultPreferredClass, detectedClass, preview);
            results.Add(preview);
        }

        return results;
    }

    // =========================================================================
    // PARSER WORD (.docx): linh hoạt theo từ khóa + hỗ trợ gridSpan & vMerge
    // =========================================================================
    private static List<ConductImportPreviewRow> ParseConductWordDocx(
        CohortWorkspace workspace,
        string filePath,
        SchoolClass? defaultPreferredClass)
    {
        var results = new List<ConductImportPreviewRow>();
        var fileName = Path.GetFileName(filePath);

        using var fs = File.OpenRead(filePath);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
        var docEntry = zip.GetEntry("word/document.xml");
        if (docEntry is null) return results;

        XDocument xdoc;
        using (var stream = docEntry.Open())
            xdoc = XDocument.Load(stream);

        var body = xdoc.Root?.Element(W + "body");
        if (body is null) return results;

        var paragraphs = body.Elements(W + "p")
            .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Trim())
            .Where(t => !string.IsNullOrEmpty(t))
            .ToList();

        string detectedYear = string.Empty;
        string detectedClassHint = string.Empty;
        foreach (var p in paragraphs)
        {
            if (string.IsNullOrEmpty(detectedYear))
            {
                var ym = YearRangeRegex.Match(p);
                if (ym.Success) detectedYear = $"{ym.Groups[1].Value}-{ym.Groups[2].Value}";
            }
            if (string.IsNullOrEmpty(detectedClassHint))
            {
                var cm = ClassLabelRegex.Match(p);
                if (cm.Success) detectedClassHint = cm.Groups[1].Value.Trim();
            }
        }

        var detectedClass = MatchClassByHint(workspace.Classes, detectedClassHint);
        var activePreferred = defaultPreferredClass ?? detectedClass;
        if (string.IsNullOrWhiteSpace(detectedYear))
            detectedYear = ResolveConductAcademicYearForSemester(activePreferred?.AcademicYears, 1);

        foreach (var tbl in body.Elements(W + "tbl"))
        {
            var gridRows = ExpandDocxTableGrid(tbl);
            if (gridRows.Count < 2) continue;

            int headerTopIdx = -1;
            for (int r = 0; r < Math.Min(6, gridRows.Count); r++)
            {
                var joinedNorm = NormalizeAccentInsensitive(string.Join(" ", gridRows[r]));
                bool hasIdentity = joinedNorm.Contains("ho va ten") || joinedNorm.Contains("ho ten") || joinedNorm.Contains("ho dem") || IsStudentCodeRow(joinedNorm);
                bool hasContext = joinedNorm.Contains("ngay") || joinedNorm.Contains("sinh") || joinedNorm.Contains("diem") ||
                                  joinedNorm.Contains("xep loai") || joinedNorm.Contains("loai") || joinedNorm.Contains("ren luyen") ||
                                  joinedNorm.Contains("xlrl") || joinedNorm.Contains("hanh kiem") || joinedNorm.Contains("danh gia") ||
                                  joinedNorm.Contains("ma sv");
                if (hasIdentity && hasContext)
                {
                    headerTopIdx = r;
                    break;
                }
            }
            if (headerTopIdx < 0) continue;

            int headerBotIdx = headerTopIdx;
            for (int r = headerTopIdx + 1; r < Math.Min(gridRows.Count, headerTopIdx + 3); r++)
            {
                var nextJoined = NormalizeAccentInsensitive(string.Join(" ", gridRows[r]));
                if (nextJoined.Contains("diem") || nextJoined.Contains("xep loai") || nextJoined.Contains("loai") ||
                    nextJoined.Contains("tong so") || nextJoined.Contains("ho dem"))
                    headerBotIdx = r;
                else
                    break;
            }

            var topRow = gridRows[headerTopIdx];
            var botRow = gridRows[headerBotIdx];

            int colCode = -1, colFirst = -1, colLast = -1, colName = -1, colDob = -1, colGender = -1;
            var scoreRankPairs = new List<(int Priority, int ScoreCol, int RankCol)>();

            int maxCols = gridRows.Skip(headerTopIdx).Take(headerBotIdx - headerTopIdx + 1).Max(r => r.Count);
            for (int c = 0; c < maxCols; c++)
            {
                var bandTexts = new List<string>();
                for (int r = headerTopIdx; r <= headerBotIdx; r++)
                {
                    var cellText = c < gridRows[r].Count ? gridRows[r][c] : string.Empty;
                    if (!string.IsNullOrWhiteSpace(cellText)) bandTexts.Add(cellText);
                }

                var topText = NormalizeAccentInsensitive(c < topRow.Count ? topRow[c] : string.Empty);
                var botText = NormalizeAccentInsensitive(c < botRow.Count ? botRow[c] : string.Empty);
                var combined = NormalizeAccentInsensitive(string.Join(" ", bandTexts.Distinct(StringComparer.OrdinalIgnoreCase)));
                var compactBot = botText.Replace(" ", string.Empty);

                if (colCode < 0 && (IsStudentCodeHeader(botText) || IsStudentCodeHeader(topText) || IsStudentCodeHeader(combined))) colCode = c;
                else if (colFirst < 0 && (botText.Contains("ho dem") || botText.Contains("ho lot") || topText.Contains("ho dem"))) colFirst = c;
                else if (colLast < 0 && (botText == "ten" || botText == "ten sv" || botText == "ten hs")) colLast = c;

                if (colName < 0 && (topText.Contains("ho va ten") || topText.Contains("ho ten") || botText.Contains("ho va ten") || botText == "ho ten")) colName = c;
                if (colDob < 0 && ((combined.Contains("ngay") && combined.Contains("sinh")) || combined.Contains("nam sinh") || combined == "ns")) colDob = c;
                if (colGender < 0 && (combined.Contains("gioi tinh") || combined == "gt")) colGender = c;

                if (IsAcademicOnlyHeader(combined))
                    continue;

                bool isScoreCol = compactBot.Contains("diem") || compactBot.Contains("tongsođiem") || compactBot.Contains("tongsodiem") || compactBot.Contains("drl") ||
                                  (headerTopIdx == headerBotIdx && (combined.Contains("diem") || combined.Contains("drl") || combined.Contains("tbc")));
                bool isRankCol = !isScoreCol && IsConductRankHeader(topText, botText, combined);

                if (isScoreCol)
                {
                    int rankCol = -1;
                    if (c + 1 < maxCols)
                    {
                        var nextBot = NormalizeAccentInsensitive(c + 1 < botRow.Count ? botRow[c + 1] : string.Empty);
                        var nextTop = NormalizeAccentInsensitive(c + 1 < topRow.Count ? topRow[c + 1] : string.Empty);
                        var nextCombined = $"{nextTop} {nextBot}".Trim();
                        if (!IsAcademicOnlyHeader(nextCombined) && IsConductRankHeader(nextTop, nextBot, nextCombined))
                            rankCol = c + 1;
                    }
                    int priority = DetermineSmartConductColumnPriority(topText, botText, combined);
                    scoreRankPairs.Add((priority, c, rankCol));
                }
                else if (isRankCol)
                {
                    bool alreadyPaired = scoreRankPairs.Any(p => p.RankCol == c);
                    if (!alreadyPaired)
                    {
                        int priority = Math.Max(20, DetermineSmartConductColumnPriority(topText, botText, combined) - 5);
                        scoreRankPairs.Add((priority, -1, c));
                    }
                }
            }

            if ((colCode < 0 && colName < 0 && colFirst < 0) || scoreRankPairs.Count == 0) continue;
            var orderedPairs = scoreRankPairs
                .OrderByDescending(p => p.Priority)
                .ThenByDescending(p => p.ScoreCol >= 0 ? 1 : 0)
                .ThenByDescending(p => Math.Max(p.ScoreCol, p.RankCol))
                .ToList();

            for (int r = headerBotIdx + 1; r < gridRows.Count; r++)
            {
                var cells = gridRows[r];
                var code = (colCode >= 0 && colCode < cells.Count) ? cells[colCode].Trim() : string.Empty;
                string firstName = string.Empty;
                string lastName = string.Empty;

                if (colFirst >= 0 && colLast >= 0 && colFirst < cells.Count && colLast < cells.Count)
                {
                    firstName = cells[colFirst].Trim();
                    lastName = cells[colLast].Trim();
                }
                else if (colName >= 0 && colName < cells.Count)
                {
                    (firstName, lastName) = SplitFullName(cells[colName].Trim());
                }

                var fullName = $"{firstName} {lastName}".Trim();
                if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(fullName)) continue;
                if (IsLikelyFooterOrHeaderRow(fullName)) continue;

                var dob = (colDob >= 0 && colDob < cells.Count) ? cells[colDob].Trim() : string.Empty;
                var gender = (colGender >= 0 && colGender < cells.Count) ? cells[colGender].Trim() : string.Empty;

                double? chosenScore = null;
                string chosenRank = string.Empty;
                foreach (var (_, scCol, rkCol) in orderedPairs)
                {
                    double? s = null;
                    if (scCol >= 0 && scCol < cells.Count)
                    {
                        var raw = cells[scCol].Trim().Replace(',', '.');
                        if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                            s = Math.Round(d, 2);
                    }
                    var rk = (rkCol >= 0 && rkCol < cells.Count) ? cells[rkCol].Trim() : string.Empty;
                    if (!s.HasValue && scCol >= 0 && rkCol < 0 && scCol < cells.Count)
                    {
                        var cellText = cells[scCol].Trim();
                        if (!string.IsNullOrWhiteSpace(cellText) && NormalizeConductBucket(cellText, null) is not null)
                            rk = cellText;
                    }
                    if (s.HasValue || !string.IsNullOrWhiteSpace(rk))
                    {
                        chosenScore = s;
                        chosenRank = rk;
                        break;
                    }
                }

                if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(dob) && !chosenScore.HasValue && string.IsNullOrWhiteSpace(chosenRank))
                    continue;

                if (chosenScore.HasValue && string.IsNullOrWhiteSpace(chosenRank))
                    chosenRank = ClassifyConductScore(chosenScore);

                var preview = new ConductImportPreviewRow
                {
                    IsSelected = true,
                    StudentCode = code,
                    FirstName = firstName,
                    LastName = lastName,
                    BirthDate = dob,
                    Gender = gender,
                    AcademicYear = detectedYear,
                    Score = chosenScore,
                    Classification = chosenRank,
                    ClassId = activePreferred?.Id ?? string.Empty,
                    ClassName = activePreferred?.Name ?? detectedClassHint,
                    SourceSheet = "Word",
                    SourceFile = fileName,
                    MatchStatus = "⚠️ Chưa khớp Mã SV"
                };

                TryAutoMatchPreviewRow(workspace, defaultPreferredClass, detectedClass, preview);
                results.Add(preview);
            }
        }

        return results;
    }

    private static List<List<string>> ExpandDocxTableGrid(XElement tbl)
    {
        var grid = new List<List<string>>();
        foreach (var tr in tbl.Elements(W + "tr"))
        {
            var row = new List<string>();
            int prevRowIdx = grid.Count - 1;
            int colIdx = 0;

            foreach (var tc in tr.Elements(W + "tc"))
            {
                var text = string.Join(" ", tc.Elements(W + "p")
                    .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Trim())
                    .Where(t => !string.IsNullOrEmpty(t))).Trim();

                var tcPr = tc.Element(W + "tcPr");
                int span = 1;
                var gridSpan = tcPr?.Element(W + "gridSpan")?.Attribute(W + "val");
                if (gridSpan is not null && int.TryParse(gridSpan.Value, out var s) && s > 1)
                    span = s;

                var vMerge = tcPr?.Element(W + "vMerge");
                bool isVMergeContinuation = vMerge is not null &&
                    !string.Equals(vMerge.Attribute(W + "val")?.Value, "restart", StringComparison.OrdinalIgnoreCase);

                for (int i = 0; i < span; i++)
                {
                    if (isVMergeContinuation && string.IsNullOrEmpty(text) && prevRowIdx >= 0 && colIdx < grid[prevRowIdx].Count)
                        row.Add(grid[prevRowIdx][colIdx]);
                    else
                        row.Add(text);
                    colIdx++;
                }
            }
            grid.Add(row);
        }
        return grid;
    }

    private static bool IsAcademicOnlyHeader(string combinedNorm)
    {
        if (string.IsNullOrWhiteSpace(combinedNorm)) return false;
        bool isAcademic = combinedNorm.Contains("hoc tap") || combinedNorm.Contains("xlht") ||
                          combinedNorm.Contains("hoc luc") || combinedNorm.Contains("tbht") ||
                          combinedNorm.Contains("tbc hoc tap") || combinedNorm.Contains("gpa");
        if (!isAcademic) return false;
        bool mentionsConduct = combinedNorm.Contains("ren luyen") || combinedNorm.Contains("xlrl") ||
                               combinedNorm.Contains("drl") || combinedNorm.Contains("hanh kiem");
        return !mentionsConduct;
    }

    private static bool IsConductRankHeader(string topNorm, string botNorm, string combinedNorm)
    {
        if (string.IsNullOrWhiteSpace(combinedNorm)) return false;
        if (IsAcademicOnlyHeader(combinedNorm)) return false;
        if (IsStudentCodeHeader(botNorm) || IsStudentCodeHeader(topNorm) || IsStudentCodeHeader(combinedNorm))
            return false;

        string[] excludedTokens =
        [
            "ho va ten", "ho ten", "ho dem", "ho lot", "ngay sinh", "nam sinh",
            "gioi tinh", "ghi chu", "dan toc", "dien thoai", "so dien thoai",
            "dia chi", "stt", "sbd", "loai hinh", "loai dao tao"
        ];
        if (excludedTokens.Any(t => botNorm.Contains(t) || (string.IsNullOrWhiteSpace(botNorm) && combinedNorm.Contains(t))))
            return false;
        if (botNorm == "tt") return false;

        return botNorm.Contains("xep loai") ||
               botNorm.Contains("loai ren luyen") ||
               botNorm.Contains("loai rl") ||
               botNorm.Contains("xlrl") ||
               botNorm.Contains("xl rl") ||
               botNorm.Contains("hanh kiem") ||
               botNorm.Contains("loai") ||
               botNorm is "xl" or "rl" or "ren luyen" or "ket qua" ||
               combinedNorm.Contains("loai ren luyen") ||
               combinedNorm.Contains("loai rl") ||
               combinedNorm.Contains("xep loai") ||
               combinedNorm.Contains("xlrl") ||
               combinedNorm.Contains("xl rl") ||
               combinedNorm.Contains("hanh kiem") ||
               combinedNorm.Contains("danh gia ren luyen") ||
               combinedNorm.Contains("ket qua");
    }

    private static int DetermineSmartConductColumnPriority(string topAccentless, string botAccentless, string combinedAccentless)
    {
        bool explicitConduct = combinedAccentless.Contains("ren luyen") ||
                               combinedAccentless.Contains("xlrl") ||
                               combinedAccentless.Contains("drl") ||
                               combinedAccentless.Contains("hanh kiem") ||
                               combinedAccentless.Contains("loai rl") ||
                               combinedAccentless.Contains("xl rl");
        int conductBonus = explicitConduct ? 15 : 0;

        bool hasSemMarker = combinedAccentless.Contains("hk 1") || combinedAccentless.Contains("hk1") ||
                            combinedAccentless.Contains("hk 2") || combinedAccentless.Contains("hk2") ||
                            combinedAccentless.Contains("hoc ky") || combinedAccentless.Contains("hoc ki") ||
                            combinedAccentless.Contains("ky 1") || combinedAccentless.Contains("ky 2") ||
                            combinedAccentless.Contains("ky 3") || combinedAccentless.Contains("ky 4") ||
                            combinedAccentless.Contains("ky i") || combinedAccentless.Contains("ky ii") ||
                            combinedAccentless.Contains("hk iii") || combinedAccentless.Contains("hk iv");

        if (combinedAccentless.Contains("tong ket nam") ||
            combinedAccentless.Contains("ket qua ren luyen nam") ||
            combinedAccentless.Contains("ren luyen nam hoc") ||
            combinedAccentless.Contains("ren luyen ca nam") ||
            combinedAccentless.Contains("ca nam") ||
            combinedAccentless.Contains("danh gia nam hoc") ||
            (combinedAccentless.Contains("nam hoc") && !hasSemMarker) ||
            combinedAccentless.Contains("tong ket") ||
            botAccentless == "tbc" ||
            combinedAccentless.Contains("trung binh chung") ||
            combinedAccentless.Contains("diem tb"))
            return 120 + conductBonus;

        if (combinedAccentless.Contains("phong cong tac") || combinedAccentless.Contains("phong ct") ||
            combinedAccentless.Contains("hoi dong") || combinedAccentless.Contains("truong danh gia") ||
            combinedAccentless.Contains("nha truong"))
            return 95 + conductBonus;

        if (topAccentless.Contains("khoa") || combinedAccentless.Contains("khoa danh gia") || combinedAccentless.Contains("khoa xet"))
            return 85 + conductBonus;

        if (combinedAccentless.Contains("gvcn") || combinedAccentless.Contains("giao vien chu nhiem") || combinedAccentless.Contains("co van"))
            return 75 + conductBonus;

        if (combinedAccentless.Contains("hk 2") || combinedAccentless.Contains("hk2") || combinedAccentless.Contains("hoc ky 2") ||
            combinedAccentless.Contains("hoc ki 2") || combinedAccentless.Contains("hoc ky ii") || combinedAccentless.Contains("ky 2") ||
            combinedAccentless.Contains("ky ii") || combinedAccentless.Contains("hk iv") || combinedAccentless.Contains("ky 4"))
            return 65 + conductBonus;

        if (combinedAccentless.Contains("hk 1") || combinedAccentless.Contains("hk1") || combinedAccentless.Contains("hoc ky 1") ||
            combinedAccentless.Contains("hoc ki 1") || combinedAccentless.Contains("hoc ky i") || combinedAccentless.Contains("ky 1") ||
            combinedAccentless.Contains("ky i") || combinedAccentless.Contains("hk iii") || combinedAccentless.Contains("ky 3"))
            return 55 + conductBonus;

        if (combinedAccentless.Contains("tu danh gia") || combinedAccentless.Contains("hoc sinh tu") ||
            combinedAccentless.Contains("sinh vien tu") || combinedAccentless.Contains("lop danh gia") ||
            combinedAccentless.Contains("tap the"))
            return 45 + conductBonus;

        return 30 + conductBonus;
    }

    private static bool IsStudentCodeHeader(string norm)
        => norm is "ma sv" or "ma hs" or "ma hv" or "ma sinh vien" or "ma hoc sinh" or "ma so hs, sv" or "ma so hs,sv" or "ma so sv" or "ma so" ||
           norm.Contains("ma sv") || norm.Contains("ma hs") || norm.Contains("ma hv") || norm.Contains("ma sinh vien");

    private static bool IsStudentCodeRow(string joinedNorm)
        => joinedNorm.Contains("ma sv") || joinedNorm.Contains("ma hs") || joinedNorm.Contains("ma hv") || joinedNorm.Contains("ma sinh vien");

    private static bool IsLikelyFooterOrHeaderRow(string fullName)
    {
        var n = NormalizeAccentInsensitive(fullName);
        if (string.IsNullOrEmpty(n)) return false;
        string[] banned =
        [
            "tong cong", "tong so", "cong", "nguoi lap", "lap bieu", "truong khoa",
            "hieu truong", "giao vien", "gvcn", "ghi chu", "ty le", "so luong",
            "xep loai", "ho va ten", "ho dem", "ngay ", "chu ky", "xac nhan"
        ];
        return banned.Any(b => n == b.Trim() || n.StartsWith(b, StringComparison.OrdinalIgnoreCase));
    }

    private static void TryAutoMatchPreviewRow(
        CohortWorkspace workspace,
        SchoolClass? defaultPreferredClass,
        SchoolClass? detectedClass,
        ConductImportPreviewRow preview)
    {
        if (defaultPreferredClass is not null && RematchPreviewRowToClass(preview, defaultPreferredClass))
            return;

        if (detectedClass is not null &&
            (defaultPreferredClass is null || !string.Equals(detectedClass.Id, defaultPreferredClass.Id, StringComparison.OrdinalIgnoreCase)) &&
            RematchPreviewRowToClass(preview, detectedClass))
            return;

        var code = preview.StudentCode?.Trim() ?? string.Empty;
        var nameNorm = NormalizeCompareText(preview.FullName);
        var nameAccentless = NormalizeAccentInsensitive(preview.FullName);
        var savedClassId = preview.ClassId;
        var savedClassName = preview.ClassName;

        // 1. Khớp theo Mã SV toàn trường
        if (!string.IsNullOrWhiteSpace(code))
        {
            foreach (var cls in workspace.Classes)
            {
                var hit = cls.Students.FirstOrDefault(s => s.StudentCode.Equals(code, StringComparison.OrdinalIgnoreCase));
                if (hit is not null)
                {
                    ApplyStudentMatch(preview, cls, hit);
                    return;
                }
            }
        }

        // 2. Khớp theo Họ tên + Ngày sinh (hỗ trợ không dấu & đảo ngày/tháng)
        if (!string.IsNullOrEmpty(nameNorm) && !string.IsNullOrWhiteSpace(preview.BirthDate))
        {
            foreach (var cls in workspace.Classes)
            {
                var hit = cls.Students.FirstOrDefault(s =>
                    (NormalizeCompareText(s.FullName) == nameNorm || NormalizeAccentInsensitive(s.FullName) == nameAccentless) &&
                    DatesMatch(s.BirthDate, preview.BirthDate));
                if (hit is not null)
                {
                    ApplyStudentMatch(preview, cls, hit);
                    return;
                }
            }
        }

        // 3. Khớp duy nhất theo Họ tên toàn trường nếu chỉ có 1 học viên trùng tên
        if (!string.IsNullOrEmpty(nameAccentless))
        {
            var globalMatches = new List<(SchoolClass Cls, StudentProfile Student)>();
            foreach (var cls in workspace.Classes)
            {
                foreach (var s in cls.Students)
                {
                    if (NormalizeAccentInsensitive(s.FullName) == nameAccentless)
                        globalMatches.Add((cls, s));
                }
            }
            if (globalMatches.Count == 1)
            {
                ApplyStudentMatch(preview, globalMatches[0].Cls, globalMatches[0].Student);
                return;
            }
        }

        // Nếu vẫn chưa khớp, mặc định giữ lớp đang chọn ở thanh trên cùng (nếu có)
        if (defaultPreferredClass is not null)
        {
            preview.ClassId = defaultPreferredClass.Id;
            preview.ClassName = defaultPreferredClass.Name;
        }
        else
        {
            preview.ClassId = savedClassId;
            preview.ClassName = savedClassName;
        }
    }

    private static void ApplyStudentMatch(ConductImportPreviewRow preview, SchoolClass cls, StudentProfile hit)
    {
        preview.StudentCode = hit.StudentCode;
        preview.ClassId = cls.Id;
        preview.ClassName = cls.Name;
        if (string.IsNullOrWhiteSpace(preview.FirstName)) preview.FirstName = hit.FirstName;
        if (string.IsNullOrWhiteSpace(preview.LastName)) preview.LastName = hit.LastName;
        if (string.IsNullOrWhiteSpace(preview.Gender)) preview.Gender = hit.Gender;
        if (string.IsNullOrWhiteSpace(preview.BirthDate)) preview.BirthDate = hit.BirthDate;
        preview.MatchStatus = "✅ Khớp HV";
    }

    private static SchoolClass? MatchClassByHint(IReadOnlyList<SchoolClass> classes, string hint)
    {
        if (string.IsNullOrWhiteSpace(hint)) return null;
        var normHint = NormalizeCompareText(hint);
        var tokens = normHint.Split(' ', StringSplitOptions.RemoveEmptyEntries);

        var exact = classes.FirstOrDefault(c =>
            NormalizeCompareText(c.Name) == normHint ||
            NormalizeCompareText(c.ClassCode) == normHint);
        if (exact is not null) return exact;

        return classes
            .Select(c =>
            {
                var cn = NormalizeCompareText(c.Name + " " + c.ClassCode);
                int score = tokens.Count(t => t.Length > 0 && cn.Contains(t));
                return (Class: c, Score: score);
            })
            .Where(x => x.Score >= Math.Max(2, tokens.Length - 1))
            .OrderByDescending(x => x.Score)
            .FirstOrDefault().Class;
    }

    // =========================================================================
    // HELPER PHÂN CÔNG NGÀNH / KHOA & GIÁO VIÊN CHỦ NHIỆM
    // =========================================================================
    public static DepartmentGroup? FindDepartmentForClass(IReadOnlyList<DepartmentGroup> departments, string classId)
        => departments.FirstOrDefault(d => d.ClassIds.Contains(classId, StringComparer.OrdinalIgnoreCase));

    public static void AssignClassesToDepartment(
        IReadOnlyList<DepartmentGroup> departments,
        string? targetDepartmentId,
        IEnumerable<string> classIds)
    {
        var ids = classIds.Where(id => !string.IsNullOrWhiteSpace(id)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (ids.Count == 0) return;

        foreach (var dep in departments)
            dep.ClassIds.RemoveAll(id => ids.Contains(id, StringComparer.OrdinalIgnoreCase));

        if (!string.IsNullOrWhiteSpace(targetDepartmentId))
        {
            var target = departments.FirstOrDefault(d => d.Id.Equals(targetDepartmentId, StringComparison.OrdinalIgnoreCase));
            if (target is not null)
            {
                foreach (var id in ids)
                {
                    if (!target.ClassIds.Contains(id, StringComparer.OrdinalIgnoreCase))
                        target.ClassIds.Add(id);
                }
            }
        }
    }

    public static TeacherProfile? FindHomeroomTeacherForClass(IReadOnlyList<TeacherProfile> teachers, SchoolClass sc)
    {
        var byId = teachers.FirstOrDefault(t => t.HomeroomClassIds.Contains(sc.Id, StringComparer.OrdinalIgnoreCase));
        if (byId is not null) return byId;

        if (!string.IsNullOrWhiteSpace(sc.HomeroomTeacher))
        {
            var normName = NormalizeCompareText(sc.HomeroomTeacher);
            return teachers.FirstOrDefault(t => NormalizeCompareText(t.FullName) == normName);
        }

        return null;
    }

    public static void AssignHomeroomClassesToTeacher(
        CohortWorkspace workspace,
        string? targetTeacherId,
        IEnumerable<string> classIds)
    {
        var ids = classIds.Where(id => !string.IsNullOrWhiteSpace(id)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (ids.Count == 0) return;

        foreach (var teacher in workspace.Teachers)
            teacher.HomeroomClassIds.RemoveAll(id => ids.Contains(id, StringComparer.OrdinalIgnoreCase));

        var targetTeacher = !string.IsNullOrWhiteSpace(targetTeacherId)
            ? workspace.Teachers.FirstOrDefault(t => t.Id.Equals(targetTeacherId, StringComparison.OrdinalIgnoreCase))
            : null;

        foreach (var id in ids)
        {
            var cls = workspace.Classes.FirstOrDefault(c => c.Id.Equals(id, StringComparison.OrdinalIgnoreCase));
            if (targetTeacher is not null)
            {
                if (!targetTeacher.HomeroomClassIds.Contains(id, StringComparer.OrdinalIgnoreCase))
                    targetTeacher.HomeroomClassIds.Add(id);
                if (cls is not null)
                {
                    cls.HomeroomTeacher = targetTeacher.FullName;
                    cls.IsDirtyForSql = true;
                }
            }
            else if (cls is not null)
            {
                cls.HomeroomTeacher = string.Empty;
                cls.IsDirtyForSql = true;
            }
        }
    }

    private static Dictionary<string, (string ClassId, string ClassName)> BuildStudentCodeLookup(CohortWorkspace workspace)
    {
        var map = new Dictionary<string, (string ClassId, string ClassName)>(StringComparer.OrdinalIgnoreCase);
        foreach (var cls in workspace.Classes)
        {
            foreach (var st in cls.Students)
            {
                if (!string.IsNullOrWhiteSpace(st.StudentCode) && !map.ContainsKey(st.StudentCode.Trim()))
                    map[st.StudentCode.Trim()] = (cls.Id, cls.Name);
            }
        }
        return map;
    }

    private static (string FirstName, string LastName) SplitFullName(string fullName)
    {
        var parts = fullName.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length == 0) return (string.Empty, string.Empty);
        if (parts.Length == 1) return (string.Empty, parts[0]);
        return (string.Join(" ", parts[..^1]), parts[^1]);
    }

    private static string NormalizeCompareText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        return Regex.Replace(raw.Trim().ToLowerInvariant(), @"\s+", " ");
    }

    private static string NormalizeAccentInsensitive(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var formD = raw.Trim().ToLowerInvariant().Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(formD.Length);
        foreach (var ch in formD)
        {
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark) continue;
            sb.Append(ch == 'đ' ? 'd' : ch);
        }
        return Regex.Replace(sb.ToString().Normalize(NormalizationForm.FormC), @"\s+", " ").Trim();
    }

    private static string NormalizeDateForMatch(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var s = raw.Trim();
        string[] formats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "dd.MM.yyyy", "d.M.yyyy", "MM/dd/yyyy", "M/d/yyyy", "yyyy-MM-dd"];
        if (DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
            return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt2))
            return dt2.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return s;
    }

    private static bool DatesMatch(string? rawA, string? rawB)
    {
        if (string.IsNullOrWhiteSpace(rawA) || string.IsNullOrWhiteSpace(rawB)) return false;
        var a = NormalizeDateForMatch(rawA);
        var b = NormalizeDateForMatch(rawB);
        if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase)) return true;

        string[] vnFormats = ["dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy", "dd.MM.yyyy", "d.M.yyyy", "yyyy-MM-dd"];
        string[] usFormats = ["MM/dd/yyyy", "M/d/yyyy", "MM-dd-yyyy", "M-d-yyyy"];
        if (DateTime.TryParseExact(rawA.Trim(), vnFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtA) &&
            DateTime.TryParseExact(rawB.Trim(), usFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtB) &&
            dtA.Date == dtB.Date)
            return true;
        if (DateTime.TryParseExact(rawB.Trim(), vnFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtB2) &&
            DateTime.TryParseExact(rawA.Trim(), usFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtA2) &&
            dtA2.Date == dtB2.Date)
            return true;

        return false;
    }

    private static string BuildRecordKey(string code, string year)
        => $"{code.Trim()}|{NormalizeAcademicYear(year)}";

    private static string GetMergedAwareCellText(IXLWorksheet ws, int row, int col)
    {
        var cell = ws.Cell(row, col);
        if (cell.IsMerged())
            return cell.MergedRange().FirstCell().GetString().Trim();
        return cell.GetString().Trim();
    }

    private static string FormatCellDate(IXLCell cell)
    {
        if (cell.DataType == XLDataType.DateTime)
            return cell.GetDateTime().ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        return cell.GetString().Trim();
    }

    private static double? ParseNullableDouble(IXLCell cell)
    {
        if (cell.IsEmpty()) return null;
        if (cell.DataType == XLDataType.Number)
            return Math.Round(cell.GetDouble(), 2);
        var txt = cell.GetString().Trim().Replace(',', '.');
        if (double.TryParse(txt, NumberStyles.Any, CultureInfo.InvariantCulture, out var val))
            return Math.Round(val, 2);
        return null;
    }

    private static string InferClassLabelFromSheetOrCode(string sheetName, string code)
    {
        if (!string.IsNullOrWhiteSpace(sheetName) && !sheetName.StartsWith("Sheet", StringComparison.OrdinalIgnoreCase))
            return sheetName.Trim();
        return code.Length >= 8 ? code[..8] : string.Empty;
    }
}
