using System.Globalization;
using System.IO;
using System.IO.Compression;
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
        IReadOnlyDictionary<string, HashSet<string>>? selectedSheetsByFile = null)
    {
        var previewRows = new List<ConductImportPreviewRow>();
        foreach (var path in filePaths)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".docx")
            {
                previewRows.AddRange(ParseConductWordDocx(workspace, path));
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
                previewRows.AddRange(ParseConductExcelForPreview(workspace, path, allowedSheets));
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

    public static bool RematchPreviewRowToClass(ConductImportPreviewRow row, SchoolClass targetClass)
    {
        var fullNameNorm = NormalizeCompareText(row.FullName);
        var dobNorm = NormalizeDateForMatch(row.BirthDate);

        StudentProfile? hit = null;
        if (!string.IsNullOrWhiteSpace(row.StudentCode))
        {
            hit = targetClass.Students.FirstOrDefault(s =>
                s.StudentCode.Equals(row.StudentCode.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        hit ??= targetClass.Students.FirstOrDefault(s =>
            NormalizeCompareText(s.FullName) == fullNameNorm &&
            (!string.IsNullOrEmpty(dobNorm) && NormalizeDateForMatch(s.BirthDate) == dobNorm));

        hit ??= targetClass.Students.FirstOrDefault(s =>
            NormalizeCompareText(s.FullName) == fullNameNorm);

        if (hit is not null)
        {
            row.StudentCode = hit.StudentCode;
            row.ClassId = targetClass.Id;
            row.ClassName = targetClass.Name;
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
    // PARSER EXCEL (.xlsx): hỗ trợ cả bảng tổng hợp nhiều năm VÀ mẫu Ảnh 2
    // =========================================================================
    private static List<ConductImportPreviewRow> ParseConductExcelForPreview(
        CohortWorkspace workspace,
        string filePath,
        HashSet<string>? allowedSheets = null)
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

            // 1. Thử định dạng tổng hợp nhiều năm học (có cột "Mã SV")
            var multiYearRows = TryParseMultiYearExcelSheet(ws, firstRow, lastRow, lastCol, fileName, studentToClass);
            if (multiYearRows.Count > 0)
            {
                foreach (var r in multiYearRows) r.SourceSheet = ws.Name;
                results.AddRange(multiYearRows);
                continue;
            }

            // 2. Thử định dạng "BẢNG ĐÁNH GIÁ XẾP LOẠI RÈN LUYỆN NĂM HỌC" (Ảnh 2)
            var evalRows = TryParseEvaluationExcelSheet(ws, firstRow, lastRow, lastCol, fileName, workspace);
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
        Dictionary<string, (string ClassId, string ClassName)> studentToClass)
    {
        var results = new List<ConductImportPreviewRow>();
        int subHeaderRow = -1;
        int colCode = -1, colFirst = -1, colLast = -1, colDob = -1, colGender = -1;
        int colOverallScore = -1, colOverallRank = -1;

        for (int r = firstRow; r <= Math.Min(lastRow, firstRow + 12); r++)
        {
            for (int c = 1; c <= lastCol; c++)
            {
                var txt = ws.Cell(r, c).GetString().Trim().ToLowerInvariant();
                if (txt is "mã sv" or "mã hs" or "mã sinh viên" or "mã số hs, sv" or "mã số hs,sv" or "mã hv")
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
            var subTxt = ws.Cell(subHeaderRow, c).GetString().Trim().ToLowerInvariant();
            if (subTxt is "mã sv" or "mã hs" or "mã sinh viên" or "mã số hs, sv" or "mã số hs,sv" or "mã hv") colCode = c;
            else if (subTxt.Contains("họ đệm") || subTxt == "họ và tên đệm") colFirst = c;
            else if (subTxt == "tên") colLast = c;
            else if (subTxt.Contains("ngày sinh") || subTxt.Contains("năm sinh")) colDob = c;
            else if (subTxt.Contains("giới tính")) colGender = c;
            else if (subTxt == "tbc" || subTxt.Contains("điểm tb")) colOverallScore = c;
            else if (subTxt.Contains("xếp loại")) colOverallRank = c;
            else if (subTxt.Contains("điểm"))
            {
                var parentText = GetMergedAwareCellText(ws, parentHeaderRow, c);
                var yearMatch = YearRangeRegex.Match(parentText);
                if (yearMatch.Success)
                {
                    var normYear = $"{yearMatch.Groups[1].Value}-{yearMatch.Groups[2].Value}";
                    int rankCol = -1;
                    if (c + 1 <= lastCol && ws.Cell(subHeaderRow, c + 1).GetString().Trim().ToLowerInvariant().Contains("loại"))
                        rankCol = c + 1;
                    yearBlocks.Add((normYear, c, rankCol));
                }
            }
        }

        if (colCode <= 0 || yearBlocks.Count == 0) return results;

        for (int r = subHeaderRow + 1; r <= lastRow; r++)
        {
            var code = ws.Cell(r, colCode).GetString().Trim();
            if (string.IsNullOrWhiteSpace(code) || code.Length < 3) continue;

            var firstName = colFirst > 0 ? ws.Cell(r, colFirst).GetString().Trim() : string.Empty;
            var lastName = colLast > 0 ? ws.Cell(r, colLast).GetString().Trim() : string.Empty;
            var dob = colDob > 0 ? FormatCellDate(ws.Cell(r, colDob)) : string.Empty;
            var gender = colGender > 0 ? ws.Cell(r, colGender).GetString().Trim() : string.Empty;
            var overallScore = colOverallScore > 0 ? ParseNullableDouble(ws.Cell(r, colOverallScore)) : null;
            var overallRank = colOverallRank > 0 ? ws.Cell(r, colOverallRank).GetString().Trim() : string.Empty;

            bool matched = studentToClass.TryGetValue(code, out var clsInfo);
            foreach (var (year, scoreCol, rankCol) in yearBlocks)
            {
                results.Add(new ConductImportPreviewRow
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
                    Score = ParseNullableDouble(ws.Cell(r, scoreCol)),
                    Classification = rankCol > 0 ? ws.Cell(r, rankCol).GetString().Trim() : string.Empty,
                    OverallScore = overallScore,
                    OverallClassification = overallRank,
                    SourceFile = fileName,
                    MatchStatus = matched ? "✅ Khớp HV" : "⚠️ Chưa khớp Mã SV"
                });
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
        CohortWorkspace workspace)
    {
        var results = new List<ConductImportPreviewRow>();
        string detectedYear = string.Empty;
        string detectedClassHint = string.Empty;
        int headerTopRow = -1;

        for (int r = firstRow; r <= Math.Min(lastRow, firstRow + 12); r++)
        {
            var rowTexts = Enumerable.Range(1, lastCol).Select(c => ws.Cell(r, c).GetString().Trim()).Where(t => !string.IsNullOrEmpty(t)).ToList();
            var joined = string.Join(" ", rowTexts);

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

            if (headerTopRow <= 0 &&
                joined.Contains("Họ và tên", StringComparison.OrdinalIgnoreCase) &&
                (joined.Contains("ngày", StringComparison.OrdinalIgnoreCase) || joined.Contains("rèn luyện", StringComparison.OrdinalIgnoreCase) || joined.Contains("đánh giá", StringComparison.OrdinalIgnoreCase)))
            {
                headerTopRow = r;
            }
        }

        if (headerTopRow <= 0) return results;

        int headerBottomRow = headerTopRow;
        for (int r = headerTopRow + 1; r <= Math.Min(lastRow, headerTopRow + 3); r++)
        {
            var joined = string.Join(" ", Enumerable.Range(1, lastCol).Select(c => ws.Cell(r, c).GetString().Trim()));
            if (joined.Contains("tổng số điểm", StringComparison.OrdinalIgnoreCase) ||
                joined.Contains("xếp loại", StringComparison.OrdinalIgnoreCase) ||
                joined.Contains("điểm", StringComparison.OrdinalIgnoreCase))
            {
                headerBottomRow = r;
            }
        }

        int colNameStart = -1, colNameEnd = -1, colDob = -1;
        var scoreRankPairs = new List<(int Priority, int ScoreCol, int RankCol)>();

        for (int c = 1; c <= lastCol; c++)
        {
            var topText = GetMergedAwareCellText(ws, headerTopRow, c).ToLowerInvariant();
            var botText = GetMergedAwareCellText(ws, headerBottomRow, c).ToLowerInvariant();

            if (colNameStart < 0 && topText.Contains("họ và tên"))
            {
                var cell = ws.Cell(headerTopRow, c);
                colNameStart = c;
                colNameEnd = cell.IsMerged() ? cell.MergedRange().LastColumn().ColumnNumber() : c;
            }
            else if (colDob < 0 && (topText.Contains("ngày") && topText.Contains("sinh") || botText.Contains("ngày") && botText.Contains("sinh")))
            {
                colDob = c;
            }

            if (botText.Contains("điểm") || topText.Contains("tổng số điểm"))
            {
                int rankCol = (c + 1 <= lastCol) ? c + 1 : -1;
                int priority = DetermineEvaluationColumnPriority(topText);
                if (priority > 0)
                    scoreRankPairs.Add((priority, c, rankCol));
            }
        }

        if (colNameStart <= 0 || scoreRankPairs.Count == 0) return results;

        // Sắp xếp ưu tiên giảm dần: Kết quả năm học / Khoa đánh giá -> HK2 / GVCN -> HK1 / HS tự đánh giá
        var orderedPairs = scoreRankPairs
            .OrderByDescending(p => p.Priority)
            .ToList();

        var preferredClass = MatchClassByHint(workspace.Classes, detectedClassHint);
        if (string.IsNullOrWhiteSpace(detectedYear))
            detectedYear = ResolveConductAcademicYearForSemester(preferredClass?.AcademicYears, 1);

        for (int r = headerBottomRow + 1; r <= lastRow; r++)
        {
            // Kiểm tra có phải dòng STT số học sinh hay không
            var ttRaw = ws.Cell(r, 1).GetString().Trim();
            if (!int.TryParse(ttRaw, out _)) continue;

            string firstName = string.Empty;
            string lastName = string.Empty;
            if (colNameEnd > colNameStart)
            {
                firstName = ws.Cell(r, colNameStart).GetString().Trim();
                lastName = ws.Cell(r, colNameStart + 1).GetString().Trim();
                if (string.IsNullOrWhiteSpace(lastName))
                    (firstName, lastName) = SplitFullName(firstName);
            }
            else
            {
                var combined = ws.Cell(r, colNameStart).GetString().Trim();
                (firstName, lastName) = SplitFullName(combined);
            }

            if (string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(lastName)) continue;
            var dob = colDob > 0 ? FormatCellDate(ws.Cell(r, colDob)) : string.Empty;

            double? chosenScore = null;
            string chosenRank = string.Empty;
            foreach (var (_, scCol, rkCol) in orderedPairs)
            {
                var s = ParseNullableDouble(ws.Cell(r, scCol));
                var rk = rkCol > 0 ? ws.Cell(r, rkCol).GetString().Trim() : string.Empty;
                if (s.HasValue || !string.IsNullOrWhiteSpace(rk))
                {
                    chosenScore = s;
                    chosenRank = rk;
                    break;
                }
            }

            var preview = new ConductImportPreviewRow
            {
                IsSelected = true,
                FirstName = firstName,
                LastName = lastName,
                BirthDate = dob,
                AcademicYear = detectedYear,
                Score = chosenScore,
                Classification = chosenRank,
                ClassName = preferredClass?.Name ?? detectedClassHint,
                ClassId = preferredClass?.Id ?? string.Empty,
                SourceFile = fileName,
                MatchStatus = "⚠️ Chưa khớp Mã SV"
            };

            TryAutoMatchPreviewRow(workspace, preferredClass, preview);
            results.Add(preview);
        }

        return results;
    }

    // =========================================================================
    // PARSER WORD (.docx): Ảnh 1 "BẢNG ĐÁNH GIÁ XẾP LOẠI RÈN LUYỆN HỌC KỲ"
    // =========================================================================
    private static List<ConductImportPreviewRow> ParseConductWordDocx(CohortWorkspace workspace, string filePath)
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

        // Gom toàn bộ text paragraph để tách Năm học & Tên lớp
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

        var preferredClass = MatchClassByHint(workspace.Classes, detectedClassHint);
        if (string.IsNullOrWhiteSpace(detectedYear))
            detectedYear = ResolveConductAcademicYearForSemester(preferredClass?.AcademicYears, 1);

        foreach (var tbl in body.Elements(W + "tbl"))
        {
            var gridRows = tbl.Elements(W + "tr").Select(ExpandDocxRowCells).ToList();
            if (gridRows.Count < 3) continue;

            // Tìm dòng header đầu tiên chứa "Họ và tên"
            int headerTopIdx = -1;
            for (int r = 0; r < Math.Min(4, gridRows.Count); r++)
            {
                if (gridRows[r].Any(c => c.Contains("Họ và tên", StringComparison.OrdinalIgnoreCase)))
                {
                    headerTopIdx = r;
                    break;
                }
            }
            if (headerTopIdx < 0) continue;

            int headerBotIdx = headerTopIdx;
            if (headerTopIdx + 1 < gridRows.Count)
            {
                var nextJoined = string.Join(" ", gridRows[headerTopIdx + 1]).ToLowerInvariant();
                if (nextJoined.Contains("điểm") || nextJoined.Contains("xếp loại") || nextJoined.Contains("loại"))
                    headerBotIdx = headerTopIdx + 1;
            }

            var topRow = gridRows[headerTopIdx];
            var botRow = gridRows[headerBotIdx];

            int colName = -1, colDob = -1;
            var scoreRankPairs = new List<(int Priority, int ScoreCol, int RankCol)>();

            int maxCols = Math.Max(topRow.Count, botRow.Count);
            for (int c = 0; c < maxCols; c++)
            {
                var topText = (c < topRow.Count ? topRow[c] : string.Empty).ToLowerInvariant();
                var botText = (c < botRow.Count ? botRow[c] : string.Empty).ToLowerInvariant();

                if (colName < 0 && topText.Contains("họ và tên")) colName = c;
                if (colDob < 0 && (topText.Contains("ngày") || botText.Contains("ngày"))) colDob = c;

                var compactBot = botText.Replace(" ", string.Empty);
                if (compactBot.Contains("điểm") || compactBot.Contains("tổngsốđiểm"))
                {
                    int rankCol = (c + 1 < maxCols) ? c + 1 : -1;
                    int priority = DetermineEvaluationColumnPriority(topText);
                    if (priority == 0) priority = 10 + c; // fallback ưu tiên cột bên phải hơn (Khoa > GVCN > HS)
                    scoreRankPairs.Add((priority, c, rankCol));
                }
            }

            if (colName < 0 || scoreRankPairs.Count == 0) continue;
            var orderedPairs = scoreRankPairs.OrderByDescending(p => p.Priority).ToList();

            for (int r = headerBotIdx + 1; r < gridRows.Count; r++)
            {
                var cells = gridRows[r];
                if (cells.Count <= colName) continue;
                var tt = cells[0].Trim();
                if (!int.TryParse(tt, out _)) continue;

                var fullName = cells[colName].Trim();
                if (string.IsNullOrWhiteSpace(fullName)) continue;
                var (firstName, lastName) = SplitFullName(fullName);
                var dob = (colDob >= 0 && colDob < cells.Count) ? cells[colDob].Trim() : string.Empty;

                double? chosenScore = null;
                string chosenRank = string.Empty;
                foreach (var (_, scCol, rkCol) in orderedPairs)
                {
                    double? s = null;
                    if (scCol < cells.Count)
                    {
                        var raw = cells[scCol].Trim().Replace(',', '.');
                        if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                            s = Math.Round(d, 2);
                    }
                    var rk = (rkCol >= 0 && rkCol < cells.Count) ? cells[rkCol].Trim() : string.Empty;
                    if (s.HasValue || !string.IsNullOrWhiteSpace(rk))
                    {
                        chosenScore = s;
                        chosenRank = rk;
                        break;
                    }
                }

                var preview = new ConductImportPreviewRow
                {
                    IsSelected = true,
                    FirstName = firstName,
                    LastName = lastName,
                    BirthDate = dob,
                    AcademicYear = detectedYear,
                    Score = chosenScore,
                    Classification = chosenRank,
                    ClassId = preferredClass?.Id ?? string.Empty,
                    ClassName = preferredClass?.Name ?? detectedClassHint,
                    SourceSheet = "Word",
                    SourceFile = fileName,
                    MatchStatus = "⚠️ Chưa khớp Mã SV"
                };

                TryAutoMatchPreviewRow(workspace, preferredClass, preview);
                results.Add(preview);
            }
        }

        return results;
    }

    private static List<string> ExpandDocxRowCells(XElement tr)
    {
        var result = new List<string>();
        foreach (var tc in tr.Elements(W + "tc"))
        {
            var text = string.Join(" ", tc.Elements(W + "p")
                .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value)).Trim())
                .Where(t => !string.IsNullOrEmpty(t))).Trim();

            int span = 1;
            var gridSpan = tc.Element(W + "tcPr")?.Element(W + "gridSpan")?.Attribute(W + "val");
            if (gridSpan is not null && int.TryParse(gridSpan.Value, out var s) && s > 1)
                span = s;

            for (int i = 0; i < span; i++)
                result.Add(text);
        }
        return result;
    }

    private static int DetermineEvaluationColumnPriority(string topHeaderLower)
    {
        if (topHeaderLower.Contains("năm học")) return 100;
        if (topHeaderLower.Contains("khoa đánh giá") || topHeaderLower.Contains("khoa")) return 90;
        if (topHeaderLower.Contains("hk 2") || topHeaderLower.Contains("hk2") || topHeaderLower.Contains("học kỳ 2") || topHeaderLower.Contains("gvcn")) return 80;
        if (topHeaderLower.Contains("hk 1") || topHeaderLower.Contains("hk1") || topHeaderLower.Contains("học kỳ 1") || topHeaderLower.Contains("tự đánh giá")) return 70;
        return 0;
    }

    private static void TryAutoMatchPreviewRow(CohortWorkspace workspace, SchoolClass? preferredClass, ConductImportPreviewRow preview)
    {
        if (preferredClass is not null && RematchPreviewRowToClass(preview, preferredClass))
            return;

        var nameNorm = NormalizeCompareText(preview.FullName);
        var dobNorm = NormalizeDateForMatch(preview.BirthDate);

        foreach (var cls in workspace.Classes)
        {
            var hit = cls.Students.FirstOrDefault(s =>
                NormalizeCompareText(s.FullName) == nameNorm &&
                (!string.IsNullOrEmpty(dobNorm) && NormalizeDateForMatch(s.BirthDate) == dobNorm));
            if (hit is not null)
            {
                preview.StudentCode = hit.StudentCode;
                preview.ClassId = cls.Id;
                preview.ClassName = cls.Name;
                if (string.IsNullOrWhiteSpace(preview.Gender)) preview.Gender = hit.Gender;
                preview.MatchStatus = "✅ Khớp HV";
                return;
            }
        }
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

    private static string NormalizeDateForMatch(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
        var s = raw.Trim();
        string[] formats = ["dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy", "yyyy-MM-dd"];
        if (DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
            return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt2))
            return dt2.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return s;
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
