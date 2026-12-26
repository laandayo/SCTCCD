using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using SCTCCD.Models;

namespace SCTCCD.Services;

public sealed record ConductImportResult(
    int ImportedCount,
    int UpdatedCount,
    List<string> YearsDetected,
    int MatchedClassesCount,
    string Message);

public static class ConductAndDepartmentService
{
    private static readonly Regex YearRangeRegex = new(@"(20\d{2})\s*[-–—/]\s*(20\d{2})", RegexOptions.Compiled);
    private static readonly Regex FourDigitYearRegex = new(@"(20\d{2})", RegexOptions.Compiled);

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

    /// <summary>
    /// Chọn học kỳ gần đây nhất có dữ liệu môn học / điểm của lớp (nếu kỳ sau trống môn thì lùi về kỳ trước).
    /// </summary>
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

    /// <summary>
    /// Ánh xạ kết quả rèn luyện về 5 nhóm chuẩn báo cáo: "Xuất sắc", "Tốt", "Khá", "TB", "Yếu" (hoặc null nếu KXL).
    /// </summary>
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

    /// <summary>
    /// Ánh xạ xếp loại học tập từ GradeCalculator về 5 nhóm chuẩn báo cáo: "Xuất sắc", "Giỏi", "Khá", "TB", "Yếu".
    /// </summary>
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

    public static ConductImportResult ImportConductExcel(CohortWorkspace workspace, string filePath)
    {
        if (!File.Exists(filePath))
            throw new FileNotFoundException("Không tìm thấy file Excel rèn luyện.", filePath);

        // Lập bảng tra cứu nhanh StudentCode -> (ClassId, ClassName)
        var studentToClass = new Dictionary<string, (string ClassId, string ClassName)>(StringComparer.OrdinalIgnoreCase);
        foreach (var cls in workspace.Classes)
        {
            foreach (var st in cls.Students)
            {
                if (!string.IsNullOrWhiteSpace(st.StudentCode) && !studentToClass.ContainsKey(st.StudentCode.Trim()))
                    studentToClass[st.StudentCode.Trim()] = (cls.Id, cls.Name);
            }
        }

        // Lập index record hiện có theo (StudentCode|AcademicYear)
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

        using var wb = new XLWorkbook(filePath);
        foreach (var ws in wb.Worksheets)
        {
            var rangeUsed = ws.RangeUsed();
            if (rangeUsed is null) continue;

            int firstRow = rangeUsed.FirstRow().RowNumber();
            int lastRow = rangeUsed.LastRow().RowNumber();
            int lastCol = rangeUsed.LastColumn().ColumnNumber();

            // Dò dòng header chứa "Mã SV" / "Mã HS"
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
            if (subHeaderRow <= 0) continue;

            // Quét các cột thông tin sinh viên và các cột Điểm/Loại/TBC/Xếp loại ở dòng subHeaderRow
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
                    // Đọc năm học từ ô cha (kể cả khi ô cha bị merge)
                    var parentText = GetMergedAwareCellText(ws, parentHeaderRow, c);
                    var yearMatch = YearRangeRegex.Match(parentText);
                    if (yearMatch.Success)
                    {
                        var normYear = $"{yearMatch.Groups[1].Value}-{yearMatch.Groups[2].Value}";
                        int rankCol = -1;
                        if (c + 1 <= lastCol)
                        {
                            var nextSub = ws.Cell(subHeaderRow, c + 1).GetString().Trim().ToLowerInvariant();
                            if (nextSub.Contains("loại")) rankCol = c + 1;
                        }
                        yearBlocks.Add((normYear, c, rankCol));
                    }
                }
            }

            if (colCode <= 0 || yearBlocks.Count == 0) continue;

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

                string classId = string.Empty;
                string className = string.Empty;
                if (studentToClass.TryGetValue(code, out var clsInfo))
                {
                    classId = clsInfo.ClassId;
                    className = clsInfo.ClassName;
                    matchedClassIds.Add(classId);
                }
                else
                {
                    className = InferClassLabelFromSheetOrCode(ws.Name, code);
                }

                foreach (var (year, scoreCol, rankCol) in yearBlocks)
                {
                    var score = ParseNullableDouble(ws.Cell(r, scoreCol));
                    var rank = rankCol > 0 ? ws.Cell(r, rankCol).GetString().Trim() : string.Empty;

                    // Vẫn ghi bản ghi nếu có ít nhất 1 trong 2 hoặc nếu học viên chưa có dòng nào cho năm học đó
                    var key = BuildRecordKey(code, year);
                    yearsFound.Add(year);

                    if (recordLookup.TryGetValue(key, out var existing))
                    {
                        existing.ClassId = string.IsNullOrWhiteSpace(classId) ? existing.ClassId : classId;
                        existing.ClassName = string.IsNullOrWhiteSpace(className) ? existing.ClassName : className;
                        if (!string.IsNullOrWhiteSpace(firstName)) existing.FirstName = firstName;
                        if (!string.IsNullOrWhiteSpace(lastName)) existing.LastName = lastName;
                        if (!string.IsNullOrWhiteSpace(dob)) existing.BirthDate = dob;
                        if (!string.IsNullOrWhiteSpace(gender)) existing.Gender = gender;
                        if (score.HasValue) existing.Score = score;
                        if (!string.IsNullOrWhiteSpace(rank)) existing.Classification = rank;
                        if (overallScore.HasValue) existing.OverallScore = overallScore;
                        if (!string.IsNullOrWhiteSpace(overallRank)) existing.OverallClassification = overallRank;
                        updated++;
                    }
                    else
                    {
                        var rec = new ConductRecord
                        {
                            StudentCode = code,
                            ClassId = classId,
                            ClassName = className,
                            FirstName = firstName,
                            LastName = lastName,
                            BirthDate = dob,
                            Gender = gender,
                            AcademicYear = year,
                            Score = score,
                            Classification = rank,
                            OverallScore = overallScore,
                            OverallClassification = overallRank
                        };
                        workspace.ConductRecords.Add(rec);
                        recordLookup[key] = rec;
                        imported++;
                    }
                }
            }
        }

        var yearsList = yearsFound.OrderBy(y => y, StringComparer.OrdinalIgnoreCase).ToList();
        var msg = (imported + updated) == 0
            ? "Không tìm thấy dòng dữ liệu rèn luyện hợp lệ (cần cột Mã SV và tiêu đề năm học dạng 2025-2026 kèm Điểm/Loại)."
            : $"Đã nạp {imported} mới, cập nhật {updated} bản ghi rèn luyện ({string.Join(", ", yearsList)}) • Khớp {matchedClassIds.Count} lớp.";

        return new ConductImportResult(imported, updated, yearsList, matchedClassIds.Count, msg);
    }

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
