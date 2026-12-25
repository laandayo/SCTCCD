using System.Data;
using System.Globalization;
using System.IO;
using System.Text;
using ClosedXML.Excel;
using ExcelDataReader;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed class ImportSummaryResult
{
    public int ImportedStudents { get; set; }
    public int UpdatedStudents { get; set; }
    public int ImportedSubjects { get; set; }
    public int ImportedGradeRecords { get; set; }
    public List<string> Messages { get; } = [];
}

public sealed record SubjectImportOverride(
    string? SubjectName,
    string? SubjectCode = null,
    double? Credits = null,
    bool? ExcludeFromSummary = null);

public sealed record FlatSemesterSubjectPreview(
    string SubjectCode,
    string SubjectName,
    double? Credits,
    int GradeRowCount,
    string SemesterRaw);

public sealed class ExcelImportService
{
    static ExcelImportService()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    private static readonly HashSet<string> SupportedExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".xlsx", ".xls", ".csv"
    };

    public static List<string> ExpandPathsToExcelFiles(IEnumerable<string> filesOrDirectories, bool includeSubdirectories = true)
    {
        var discovered = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var item in filesOrDirectories)
        {
            if (string.IsNullOrWhiteSpace(item)) continue;

            if (Directory.Exists(item))
            {
                var opt = includeSubdirectories ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
                foreach (var f in Directory.EnumerateFiles(item, "*.*", opt))
                {
                    var name = Path.GetFileName(f);
                    if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
                    if (SupportedExtensions.Contains(Path.GetExtension(f)) && seen.Add(Path.GetFullPath(f)))
                    {
                        discovered.Add(f);
                    }
                }
            }
            else if (File.Exists(item))
            {
                var name = Path.GetFileName(item);
                if (!name.StartsWith("~$", StringComparison.Ordinal) &&
                    SupportedExtensions.Contains(Path.GetExtension(item)) &&
                    seen.Add(Path.GetFullPath(item)))
                {
                    discovered.Add(item);
                }
            }
        }

        return discovered;
    }

    public static string PeekSuggestedSubjectName(string filePath)
        => PeekSuggestedSubjectInfo(filePath).Name;

    public static (string Name, string Code, bool IsMultiSheet) PeekSuggestedSubjectInfo(string filePath)
    {
        var fallbackFile = Path.GetFileNameWithoutExtension(filePath);
        try
        {
            var sheets = ReadAllSheetsAsGrid(filePath);
            if (sheets.Count == 0) return (fallbackFile, string.Empty, false);
            if (sheets.Count > 1)
            {
                var nonGeneric = sheets.Select(s => s.SheetName).Where(n => !IsGenericSheetName(n)).ToList();
                if (nonGeneric.Count > 1)
                    return ($"({sheets.Count} sheet: {string.Join(", ", nonGeneric.Take(3))}{(nonGeneric.Count > 3 ? "..." : "")})", string.Empty, true);
            }

            var (sheetName, rows) = sheets[0];
            int flatHeaderIdx = FindFlatSemesterMultiSubjectHeader(rows);
            if (flatHeaderIdx >= 0)
            {
                var colMap = BuildColumnIndexMap(rows[flatHeaderIdx]);
                var distinctSubjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int r = flatHeaderIdx + 1; r < rows.Count; r++)
                {
                    var row = rows[r];
                    var stCode = GetCellAny(row, colMap, "Mã SV", "Mã số HS", "Mã số HS, SV", "MaSV");
                    if (string.IsNullOrWhiteSpace(stCode)) continue;
                    var sCode = GetCellAny(row, colMap, "Mã môn", "Mã MH", "Mã học phần", "MaMon");
                    var sName = GetCellAny(row, colMap, "Tên môn", "Tên MH", "Tên môn học", "Tên học phần", "TenMon");
                    var key = !string.IsNullOrWhiteSpace(sCode) ? sCode : sName;
                    if (!string.IsNullOrWhiteSpace(key))
                        distinctSubjects.Add(key);
                }
                return ($"(Bảng điểm kỳ: {distinctSubjects.Count} môn — dùng Số ĐVHT của file)", string.Empty, true);
            }

            var maxScan = Math.Min(15, rows.Count - 1);
            var banner = FindBannerLine(rows, maxScan, "BẢNG ĐIỂM MÔN");
            if (!string.IsNullOrWhiteSpace(banner))
            {
                var (subCode, subName, _, _, _) = ParseGradeBannerLine(banner, sheetName, fallbackFile, sheets.Count);
                return (subName, subCode, false);
            }

            var prefixed = ExtractAnySubjectPrefix(rows, maxScan);
            if (!string.IsNullOrWhiteSpace(prefixed))
                return (prefixed, string.Empty, false);

            return (ResolveFallbackSubjectName(fallbackFile, sheetName, sheets.Count), string.Empty, false);
        }
        catch
        {
            return (fallbackFile, string.Empty, false);
        }
    }

    public static List<FlatSemesterSubjectPreview> PeekFlatSemesterSubjects(string filePath)
    {
        var list = new List<FlatSemesterSubjectPreview>();
        try
        {
            var sheets = ReadAllSheetsAsGrid(filePath);
            if (sheets.Count == 0) return list;

            var byKey = new Dictionary<string, (string Code, string Name, double? Credits, int Count, string Sem)>(StringComparer.OrdinalIgnoreCase);
            var order = new List<string>();

            foreach (var (_, rows) in sheets)
            {
                int headerIdx = FindFlatSemesterMultiSubjectHeader(rows);
                if (headerIdx < 0) continue;

                var colMap = BuildColumnIndexMap(rows[headerIdx]);
                for (int r = headerIdx + 1; r < rows.Count; r++)
                {
                    var row = rows[r];
                    var stCode = GetCellAny(row, colMap, "Mã SV", "Mã số HS", "Mã số HS, SV", "MaSV");
                    if (string.IsNullOrWhiteSpace(stCode)) continue;

                    var sCode = GetCellAny(row, colMap, "Mã môn", "Mã MH", "Mã học phần", "MaMon");
                    var sName = GetCellAny(row, colMap, "Tên môn", "Tên MH", "Tên môn học", "Tên học phần", "TenMon");
                    if (string.IsNullOrWhiteSpace(sCode) && string.IsNullOrWhiteSpace(sName)) continue;

                    var key = !string.IsNullOrWhiteSpace(sCode) ? sCode : sName;
                    var credits = ParseNullableDouble(GetCellAny(row, colMap, "Số ĐVHT", "ĐVHT", "Số tín chỉ", "Tín chỉ", "Số TC", "DVHT"));
                    var semRaw = GetCellAny(row, colMap, "Học kì", "Học kỳ", "HK", "HocKi", "HocKy");

                    if (byKey.TryGetValue(key, out var existing))
                    {
                        var nextName = string.IsNullOrWhiteSpace(existing.Name) ? sName : existing.Name;
                        var nextCr = existing.Credits is > 0 ? existing.Credits : (credits is > 0 ? credits : null);
                        var nextSem = string.IsNullOrWhiteSpace(existing.Sem) ? semRaw : existing.Sem;
                        byKey[key] = (existing.Code, nextName, nextCr, existing.Count + 1, nextSem);
                    }
                    else
                    {
                        byKey[key] = (sCode, !string.IsNullOrWhiteSpace(sName) ? sName : sCode, credits is > 0 ? credits : null, 1, semRaw);
                        order.Add(key);
                    }
                }
            }

            foreach (var key in order)
            {
                var e = byKey[key];
                list.Add(new FlatSemesterSubjectPreview(e.Code, e.Name, e.Credits, e.Count, e.Sem));
            }
        }
        catch
        {
            // Bỏ qua lỗi đọc file khi xem trước
        }

        return list;
    }

    public ImportSummaryResult ImportFiles(
        CohortWorkspace workspace,
        IEnumerable<string> filePaths,
        string? targetSemester = null,
        Action<int, int, string, ImportSummaryResult>? perFileProgress = null,
        bool forceTargetSemester = false,
        IReadOnlyDictionary<string, string>? subjectNameOverrides = null,
        IReadOnlyDictionary<string, SubjectImportOverride>? subjectMetadataOverrides = null,
        string? overrideCohortLabel = null,
        string? overrideAcademicYears = null,
        IDictionary<string, string>? cohortYearMap = null,
        IReadOnlyDictionary<string, SubjectImportOverride>? flatSubjectOverrides = null)
    {
        var expanded = ExpandPathsToExcelFiles(filePaths);
        var totalResult = new ImportSummaryResult();

        for (int i = 0; i < expanded.Count; i++)
        {
            var path = expanded[i];
            var fullPath = Path.GetFullPath(path);
            var singleResult = new ImportSummaryResult();
            SubjectImportOverride? metaOverride = null;

            if (subjectMetadataOverrides is not null &&
                subjectMetadataOverrides.TryGetValue(fullPath, out var meta))
            {
                metaOverride = meta;
            }
            else if (subjectNameOverrides is not null &&
                     subjectNameOverrides.TryGetValue(fullPath, out var ov) &&
                     !string.IsNullOrWhiteSpace(ov) &&
                     !ov.StartsWith("("))
            {
                metaOverride = new SubjectImportOverride(ov.Trim());
            }

            try
            {
                var sheets = ReadAllSheetsAsGrid(path);
                foreach (var (sheetName, rows) in sheets)
                {
                    var perSheetOverride = sheets.Count == 1 ? metaOverride : null;
                    ImportGrid(
                        workspace,
                        rows,
                        Path.GetFileNameWithoutExtension(path),
                        sheetName,
                        sheets.Count,
                        singleResult,
                        targetSemester,
                        forceTargetSemester,
                        perSheetOverride,
                        overrideCohortLabel,
                        overrideAcademicYears,
                        cohortYearMap,
                        fullPath,
                        flatSubjectOverrides);
                }

                if (singleResult.ImportedStudents == 0 && singleResult.UpdatedStudents == 0 && singleResult.ImportedGradeRecords == 0)
                {
                    singleResult.Messages.Add($"Không nhận diện được bảng điểm/danh sách học viên chuẩn trong '{Path.GetFileName(path)}'.");
                }
            }
            catch (Exception ex)
            {
                singleResult.Messages.Add($"Lỗi đọc '{Path.GetFileName(path)}': {ex.Message}");
            }

            totalResult.ImportedStudents += singleResult.ImportedStudents;
            totalResult.UpdatedStudents += singleResult.UpdatedStudents;
            totalResult.ImportedSubjects += singleResult.ImportedSubjects;
            totalResult.ImportedGradeRecords += singleResult.ImportedGradeRecords;
            totalResult.Messages.AddRange(singleResult.Messages);

            perFileProgress?.Invoke(i + 1, expanded.Count, path, singleResult);
        }

        return totalResult;
    }

    public ImportSummaryResult ImportCsvText(
        CohortWorkspace workspace,
        string csvContent,
        string sourceLabel = "CSV",
        string? targetSemester = null,
        bool forceTargetSemester = false)
    {
        var result = new ImportSummaryResult();
        var rows = ParseCsvLines(csvContent);
        ImportGrid(workspace, rows, sourceLabel, sourceLabel, 1, result, targetSemester, forceTargetSemester, null);
        return result;
    }

    public static List<(string SheetName, List<List<string>> Rows)> ReadAllSheetsAsGrid(string filePath)
    {
        var ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext is ".csv" or ".txt")
        {
            var text = File.ReadAllText(filePath, Encoding.UTF8);
            return [(Path.GetFileNameWithoutExtension(filePath), ParseCsvLines(text))];
        }

        var output = new List<(string, List<List<string>>)>();
        using var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var dataSet = reader.AsDataSet();

        foreach (DataTable table in dataSet.Tables)
        {
            var rows = new List<List<string>>();
            foreach (DataRow dr in table.Rows)
            {
                var row = new List<string>(table.Columns.Count);
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    var val = dr[c];
                    if (val is DateTime dt)
                        row.Add(dt.ToString("dd/MM/yyyy"));
                    else
                        row.Add(GradeCalculator.CleanLegacyVietnamese(val?.ToString()?.Trim() ?? string.Empty));
                }
                rows.Add(row);
            }
            output.Add((table.TableName, rows));
        }

        return output;
    }

    public static List<List<string>> ParseCsvLines(string content)
    {
        var rows = new List<List<string>>();
        if (string.IsNullOrEmpty(content)) return rows;

        var currentRow = new List<string>();
        var currentCell = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < content.Length; i++)
        {
            char ch = content[i];
            if (inQuotes)
            {
                if (ch == '"')
                {
                    if (i + 1 < content.Length && content[i + 1] == '"')
                    {
                        currentCell.Append('"');
                        i++;
                    }
                    else
                    {
                        inQuotes = false;
                    }
                }
                else
                {
                    currentCell.Append(ch);
                }
            }
            else
            {
                if (ch == '"')
                {
                    inQuotes = true;
                }
                else if (ch == ',')
                {
                    currentRow.Add(GradeCalculator.CleanLegacyVietnamese(currentCell.ToString().Trim()));
                    currentCell.Clear();
                }
                else if (ch == '\r')
                {
                    // skip
                }
                else if (ch == '\n')
                {
                    currentRow.Add(GradeCalculator.CleanLegacyVietnamese(currentCell.ToString().Trim()));
                    currentCell.Clear();
                    rows.Add(currentRow);
                    currentRow = [];
                }
                else
                {
                    currentCell.Append(ch);
                }
            }
        }

        if (currentCell.Length > 0 || currentRow.Count > 0)
        {
            currentRow.Add(GradeCalculator.CleanLegacyVietnamese(currentCell.ToString().Trim()));
            rows.Add(currentRow);
        }

        return rows;
    }

    private static void ImportGrid(
        CohortWorkspace workspace,
        List<List<string>> rows,
        string fileName,
        string sheetName,
        int totalSheetsInFile,
        ImportSummaryResult summary,
        string? targetSemester,
        bool forceTargetSemester,
        SubjectImportOverride? subjectMetaOverride,
        string? overrideCohortLabel = null,
        string? overrideAcademicYears = null,
        IDictionary<string, string>? cohortYearMap = null,
        string? sourceFullPath = null,
        IReadOnlyDictionary<string, SubjectImportOverride>? flatSubjectOverrides = null)
    {
        if (rows.Count < 2) return;

        // 0. Kiểm tra mẫu Bảng điểm 1 kỳ gồm nhiều môn dạng phẳng (Ảnh 1: Mã SV | ... | Lớp học | Mã môn | Tên môn | Số ĐVHT | Niên học | Học kì | TBKT | Thi lần 1 | Thi lần 2 | TKM1 | TKM2 | TKM)
        int flatSemHeaderIdx = FindFlatSemesterMultiSubjectHeader(rows);
        if (flatSemHeaderIdx >= 0)
        {
            ImportFlatSemesterMultiSubjectSheet(
                workspace,
                rows,
                flatSemHeaderIdx,
                fileName,
                sheetName,
                summary,
                targetSemester,
                forceTargetSemester,
                cohortYearMap,
                sourceFullPath,
                flatSubjectOverrides);
            return;
        }

        // 1. Kiểm tra Mẫu 2 (Danh sách điểm 1 môn chuẩn mới 30 cột: BẢNG ĐIỂM MÔN ... | Mã SV, Họ đệm, Tên, Ngày sinh, HS 11..HS 14, HS 21..HS 26, TBKT, Thi 1...)
        int newGradeHeaderIdx = FindRowIndex(rows, r =>
            r.Any(c => c.Equals("Mã SV", StringComparison.OrdinalIgnoreCase) || c.Contains("Mã số HS", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("HS 11", StringComparison.OrdinalIgnoreCase) || c.Equals("HS11", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("TBKT", StringComparison.OrdinalIgnoreCase)));
        if (newGradeHeaderIdx >= 0)
        {
            Import30ColSubjectGradeSheet(workspace, rows, newGradeHeaderIdx, fileName, sheetName, totalSheetsInFile, summary, targetSemester, forceTargetSemester, subjectMetaOverride, cohortYearMap);
            return;
        }

        // 2. Tương thích thêm định dạng Bảng điểm chi tiết kiểu Mark11..Mark211
        int machineRowIdx = FindRowIndex(rows, r =>
            r.Any(c => c.Equals("StudentCode", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("Mark11", StringComparison.OrdinalIgnoreCase)));
        if (machineRowIdx >= 0)
        {
            ImportLegacyMachineGradeSheet(workspace, rows, machineRowIdx, fileName, sheetName, totalSheetsInFile, summary, targetSemester, subjectMetaOverride);
            return;
        }

        if (FindRowIndex(rows, r => r.Any(c => c.Contains("BẢNG ĐIỂM CHI TIẾT MÔN HỌC", StringComparison.OrdinalIgnoreCase))) >= 0)
        {
            int vnHeaderIdx = FindRowIndex(rows, r =>
                r.Any(c => c.Contains("MÃ SỐ", StringComparison.OrdinalIgnoreCase)) &&
                r.Any(c => c.Contains("TBKT", StringComparison.OrdinalIgnoreCase)));
            if (vnHeaderIdx >= 0)
            {
                ImportLegacyVietnameseGradeSheet(workspace, rows, vnHeaderIdx, fileName, sheetName, totalSheetsInFile, summary, targetSemester, subjectMetaOverride);
                return;
            }
        }

        // 3. Kiểm tra Mẫu 1 (Danh sách học viên 51 cột: HỒ SƠ SINH VIÊN / THÔNG TIN SINH VIÊN hoặc Trích ngang / Biên chế lớp)
        int studentHeaderIdx = FindRowIndex(rows, r =>
            r.Any(c => c.Equals("Mã SV", StringComparison.OrdinalIgnoreCase) || c.Contains("Mã số HS", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("Họ đệm", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Contains("Hộ khẩu", StringComparison.OrdinalIgnoreCase)));
        if (studentHeaderIdx >= 0)
        {
            ImportStudentListProfiles(workspace, rows, studentHeaderIdx, fileName, sheetName, summary, overrideCohortLabel, overrideAcademicYears, cohortYearMap);
            return;
        }

        // 4. Bảng tổng hợp kết quả học tập nhiều môn trong học kỳ
        if (FindRowIndex(rows, r => r.Any(c => c.Contains("BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP", StringComparison.OrdinalIgnoreCase))) >= 0)
        {
            ImportSemesterSynthesisSheet(workspace, rows, sheetName, summary);
        }
    }

    private static int FindFlatSemesterMultiSubjectHeader(List<List<string>> rows)
    {
        return FindRowIndex(rows, r =>
            r.Any(c => c.Equals("Mã SV", StringComparison.OrdinalIgnoreCase) ||
                       c.Contains("Mã số HS", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("MaSV", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("Mã môn", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Tên môn", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Mã MH", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Tên MH", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Tên môn học", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("TBKT", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Thi lần 1", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("Thi 1", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("TKM1", StringComparison.OrdinalIgnoreCase) ||
                       c.Equals("TKM", StringComparison.OrdinalIgnoreCase)));
    }

    private static void ImportFlatSemesterMultiSubjectSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackFileName,
        string sheetName,
        ImportSummaryResult summary,
        string? targetSemester,
        bool forceTargetSemester,
        IDictionary<string, string>? cohortYearMap = null,
        string? sourceFullPath = null,
        IReadOnlyDictionary<string, SubjectImportOverride>? flatSubjectOverrides = null)
    {
        var colMap = BuildColumnIndexMap(rows[headerIdx]);
        var fallbackSem = SemesterCatalog.NormalizeSemester(
            string.IsNullOrWhiteSpace(targetSemester) ? SemesterCatalog.All[0].CanonicalName : targetSemester);

        // Gom các dòng theo lớp (ClassKey) để dùng ResolveClassSmart chính xác và không tạo lớp trùng
        var groupedByClass = new Dictionary<string, List<(string StudentCode, List<string> Row)>>(StringComparer.OrdinalIgnoreCase);
        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            var stCode = GetCellAny(row, colMap, "Mã SV", "Mã số HS", "Mã số HS, SV", "MaSV");
            if (string.IsNullOrWhiteSpace(stCode)) continue;

            var classLabel = GetCellAny(row, colMap, "Lớp học", "Lớp", "Nhóm học phần", "Lop");
            var classKey = !string.IsNullOrWhiteSpace(classLabel) ? classLabel : fallbackFileName;
            if (!groupedByClass.TryGetValue(classKey, out var bucket))
            {
                bucket = [];
                groupedByClass[classKey] = bucket;
            }
            bucket.Add((stCode, row));
        }

        foreach (var (classKey, entries) in groupedByClass)
        {
            var stCodes = entries.Select(e => e.StudentCode).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            var fallbackName = string.IsNullOrWhiteSpace(classKey) ? fallbackFileName : classKey;
            var schoolClass = ResolveClassSmart(workspace, classKey, stCodes, fallbackName, cohortYearMap);

            int classGradeCount = 0;
            var touchedSubjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var (stCode, row) in entries)
            {
                var firstName = GetCellAny(row, colMap, "Họ đệm", "Họ và tên đệm", "HoDem");
                var lastName = GetCellAny(row, colMap, "Tên", "Ten");
                var birthDate = GetCellAny(row, colMap, "Ngày sinh", "NgaySinh");
                var gender = GetCellAny(row, colMap, "Giới tính", "Phái", "GioiTinh");

                var student = UpsertStudentBasic(schoolClass, stCode, firstName, lastName, summary);
                if (!string.IsNullOrWhiteSpace(birthDate) && string.IsNullOrWhiteSpace(student.BirthDate))
                    student.BirthDate = StudentProfile.NormalizeBirthDate(birthDate);
                if (!string.IsNullOrWhiteSpace(gender) && string.IsNullOrWhiteSpace(student.Gender))
                    student.Gender = gender;

                var rawSubCode = GetCellAny(row, colMap, "Mã môn", "Mã MH", "Mã học phần", "MaMon");
                var rawSubName = GetCellAny(row, colMap, "Tên môn", "Tên MH", "Tên môn học", "Tên học phần", "TenMon");
                if (string.IsNullOrWhiteSpace(rawSubCode) && string.IsNullOrWhiteSpace(rawSubName))
                    continue;

                var sourceSubjectKey = !string.IsNullOrWhiteSpace(rawSubCode) ? rawSubCode : rawSubName;
                SubjectImportOverride? flatOv = null;
                if (flatSubjectOverrides is not null && !string.IsNullOrWhiteSpace(sourceFullPath))
                {
                    flatSubjectOverrides.TryGetValue($"{sourceFullPath}|{sourceSubjectKey}", out flatOv);
                }

                var displayName = !string.IsNullOrWhiteSpace(flatOv?.SubjectName)
                    ? flatOv.SubjectName.Trim()
                    : (!string.IsNullOrWhiteSpace(rawSubName) ? rawSubName : rawSubCode);
                var rawSem = GetCellAny(row, colMap, "Học kì", "Học kỳ", "HK", "HocKi", "HocKy");
                string resolvedSem;
                if (forceTargetSemester && !string.IsNullOrWhiteSpace(targetSemester))
                {
                    resolvedSem = SemesterCatalog.NormalizeSemester(targetSemester);
                }
                else if (!string.IsNullOrWhiteSpace(rawSem))
                {
                    var semNum = SemesterCatalog.GetSemesterNumber(rawSem);
                    if (semNum >= 1 && semNum <= 6)
                        resolvedSem = SemesterCatalog.NormalizeSemester($"Học kỳ {semNum}");
                    else if (int.TryParse(rawSem.Trim(), out var parsedNum) && parsedNum >= 1 && parsedNum <= 6)
                        resolvedSem = SemesterCatalog.NormalizeSemester($"Học kỳ {parsedNum}");
                    else
                        resolvedSem = SemesterCatalog.NormalizeSemester(rawSem);
                }
                else
                {
                    resolvedSem = fallbackSem;
                }

                var academicYear = GetCellAny(row, colMap, "Niên học", "Năm học", "NienHoc");
                var rawCredits = GetCellAny(row, colMap, "Số ĐVHT", "ĐVHT", "Số tín chỉ", "Tín chỉ", "Số TC", "DVHT");
                double? fileCredits = ParseNullableDouble(rawCredits);

                // Tín chỉ từ file (Số ĐVHT) hoặc người dùng sửa trực tiếp ở Bulk Import CHỈ áp dụng cho môn của riêng lớp này, TUYỆT ĐỐI KHÔNG sửa workspace.SubjectCatalog!
                var catalogHit = SubjectCatalogService.MatchFromCatalog(workspace.SubjectCatalog, displayName, rawSubCode);
                double? resolvedCredits = flatOv?.Credits is > 0
                    ? flatOv.Credits
                    : (fileCredits is > 0
                        ? fileCredits
                        : (catalogHit?.Credits > 0 ? catalogHit.Credits : null));
                bool? resolvedExclude = flatOv?.ExcludeFromSummary ?? (catalogHit is not null ? catalogHit.ExcludeFromSummary : null);
                var resolvedCode = !string.IsNullOrWhiteSpace(flatOv?.SubjectCode)
                    ? flatOv.SubjectCode.Trim()
                    : (!string.IsNullOrWhiteSpace(rawSubCode) ? rawSubCode : (catalogHit?.SubjectCode ?? string.Empty));

                var subject = GetOrCreateSubject(
                    schoolClass,
                    displayName,
                    resolvedCode,
                    resolvedSem,
                    academicYear,
                    out bool isNewSub,
                    credits: resolvedCredits,
                    excludeFromSummary: resolvedExclude);

                if (isNewSub) summary.ImportedSubjects++;
                touchedSubjects.Add(subject.Id);

                var grade = GetOrCreateGrade(subject, student.StudentCode);
                if (grade.IsLocked) continue; // Giữ nguyên điểm dòng đã khóa khi Bulk Import
                var tbkt = ParseNullableDouble(GetCellAny(row, colMap, "TBKT", "Điểm TBKT"));
                var exam1 = ParseNullableDouble(GetCellAny(row, colMap, "Thi lần 1", "Thi 1", "Điểm thi L1"));
                var exam2 = ParseNullableDouble(GetCellAny(row, colMap, "Thi lần 2", "Thi 2", "Điểm thi L2"));
                var sum1 = ParseNullableDouble(GetCellAny(row, colMap, "TKM1", "Lần 1", "Đ.MH L1"));
                var sum2 = ParseNullableDouble(GetCellAny(row, colMap, "TKM2", "Lần 2", "Đ.MH L2"));
                var tkm = ParseNullableDouble(GetCellAny(row, colMap, "TKM", "Tổng kết", "Điểm TK"));

                if (tbkt.HasValue) grade.TestAverage = tbkt;
                if (exam1.HasValue) grade.Exam1 = exam1;
                if (exam2.HasValue) grade.Exam2 = exam2;
                if (sum1.HasValue) grade.Summary1 = sum1;
                else if (tkm.HasValue && !exam2.HasValue) grade.Summary1 = tkm;
                if (sum2.HasValue) grade.Summary2 = sum2;

                if (!grade.Summary1.HasValue && (grade.TestAverage.HasValue || grade.Exam1.HasValue))
                {
                    GradeCalculator.RecalculateGrade(grade, subject, student);
                }

                classGradeCount++;
                summary.ImportedGradeRecords++;
            }

            schoolClass.IsDirtyForSql = true;
            schoolClass.LastModifiedUtc = DateTime.UtcNow;
            summary.Messages.Add($"Đã nạp bảng điểm 1 kỳ ({touchedSubjects.Count} môn, {classGradeCount} lượt điểm, giữ nguyên Số ĐVHT từng môn) vào lớp '{schoolClass.Name}'.");
        }
    }

    private static void Import30ColSubjectGradeSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackFileName,
        string sheetName,
        int totalSheetsInFile,
        ImportSummaryResult summary,
        string? targetSemester,
        bool forceTargetSemester,
        SubjectImportOverride? subjectMetaOverride,
        IDictionary<string, string>? cohortYearMap = null)
    {
        // Phân tích dòng tiêu đề: "BẢNG ĐIỂM MÔN D-HQTCSDLACES-HQT CSDL ACCESS _ LỚP TCTHUDAK28 _ NIÊN HỌC 2025 - 2026 _ HỌC KÌ 1"
        string bannerLine = FindBannerLine(rows, headerIdx, "BẢNG ĐIỂM MÔN");
        var (subjectCode, subjectName, classShortCode, academicYear, parsedSemester) =
            ParseGradeBannerLine(bannerLine, sheetName, fallbackFileName, totalSheetsInFile);

        // Nếu không có dòng "BẢNG ĐIỂM MÔN", thử quét thêm tiền tố "Môn học:", "Tên MH/MĐ:"...
        if (string.IsNullOrWhiteSpace(bannerLine))
        {
            var prefixedSub = ExtractAnySubjectPrefix(rows, headerIdx);
            if (!string.IsNullOrWhiteSpace(prefixedSub))
                subjectName = prefixedSub;
        }

        var resolvedMeta = ResolveSubjectMetadata(workspace, subjectName, subjectCode, subjectMetaOverride);
        subjectName = resolvedMeta.Name;
        subjectCode = resolvedMeta.Code;

        var colMap = BuildColumnIndexMap(rows[headerIdx]);

        // Thu thập danh sách Mã SV trong bảng điểm này để tìm đúng Lớp học đã nạp từ Mẫu 1 (Danh sách học viên)
        var studentCodesInSheet = new List<string>();
        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            if (IsFooterStartRow(rows[r])) break;
            var code = GetCellAny(rows[r], colMap, "Mã SV", "Mã số HS, SV", "Mã số HS,SV");
            if (IsValidStudentCodeRow(code))
                studentCodesInSheet.Add(code);
        }

        var schoolClass = ResolveClassSmart(workspace, classShortCode, studentCodesInSheet, fallbackFileName, cohortYearMap);
        if (!string.IsNullOrWhiteSpace(classShortCode) && string.IsNullOrWhiteSpace(schoolClass.ClassCode))
            schoolClass.ClassCode = classShortCode;
        if (!string.IsNullOrWhiteSpace(academicYear) && string.IsNullOrWhiteSpace(schoolClass.AcademicYears))
            schoolClass.AcademicYears = academicYear;

        string resolvedSemester;
        if (forceTargetSemester && !string.IsNullOrWhiteSpace(targetSemester))
        {
            resolvedSemester = SemesterCatalog.NormalizeSemester(targetSemester);
        }
        else if (!string.IsNullOrWhiteSpace(parsedSemester))
        {
            resolvedSemester = SemesterCatalog.NormalizeSemester(parsedSemester);
        }
        else
        {
            resolvedSemester = SemesterCatalog.NormalizeSemester(targetSemester);
        }

        var subject = GetOrCreateSubject(schoolClass, subjectName, subjectCode, resolvedSemester, academicYear, out bool isNewSub, resolvedMeta.Credits, resolvedMeta.ExcludeFromSummary);
        if (isNewSub) summary.ImportedSubjects++;

        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            if (IsFooterStartRow(row)) break;
            var code = GetCellAny(row, colMap, "Mã SV");
            if (!IsValidStudentCodeRow(code)) continue;

            var firstName = GetCellAny(row, colMap, "Họ đệm");
            var lastName = GetCellAny(row, colMap, "Tên");
            var dob = GetCellAny(row, colMap, "Ngày sinh");

            var student = UpsertStudentBasic(schoolClass, code, firstName, lastName, summary);
            if (!string.IsNullOrWhiteSpace(dob) && string.IsNullOrWhiteSpace(student.BirthDate))
                student.BirthDate = StudentProfile.NormalizeBirthDate(dob);

            var grade = GetOrCreateGrade(subject, student.StudentCode);
            if (grade.IsLocked) continue; // Giữ nguyên điểm dòng đã khóa khi Import
            // Bỏ qua nhập các cột điểm thành phần HS 11..HS 14 và HS 21..HS 26 theo yêu cầu, chỉ lấy TBKT và các cột điểm thi/tổng kết
            grade.TestAverage = ParseNullableDouble(GetCellAny(row, colMap, "TBKT"));
            grade.Exam1 = ParseNullableDouble(GetCellAny(row, colMap, "Thi 1", "Thi1"));
            grade.Exam2 = ParseNullableDouble(GetCellAny(row, colMap, "Thi 2", "Thi2"));
            grade.Exam3 = ParseNullableDouble(GetCellAny(row, colMap, "Thi 3", "Thi3"));

            grade.Summary1 = ParseNullableDouble(GetCellAny(row, colMap, "Lần 1", "TKM 1"));
            grade.Summary2 = ParseNullableDouble(GetCellAny(row, colMap, "Lần 2", "TKM 2"));
            grade.Summary3 = ParseNullableDouble(GetCellAny(row, colMap, "Lần 3", "TKM 3"));

            SetIfNotEmpty(v => grade.StudyGroup = v, GetCellAny(row, colMap, "Nhóm"));
            if (int.TryParse(GetCellAny(row, colMap, "Lần học"), out var attempt) && attempt > 0)
                grade.AttemptCount = attempt;

            grade.NotRegistered = ParseCheckbox(GetCellAny(row, colMap, "Không ĐK"));
            grade.TransferredGrade = ParseCheckbox(GetCellAny(row, colMap, "Điểm chuyển"));
            grade.Exempted = ParseCheckbox(GetCellAny(row, colMap, "Miễn học"));

            SetIfNotEmpty(v => grade.CreatedDate = v, GetCellAny(row, colMap, "Ngày tạo"));
            SetIfNotEmpty(v => grade.CreatedBy = v, GetCellAny(row, colMap, "Người tạo"));
            SetIfNotEmpty(v => grade.ModifiedDate = v, GetCellAny(row, colMap, "Ngày sửa"));
            SetIfNotEmpty(v => grade.ModifiedBy = v, GetCellAny(row, colMap, "Người sửa"));

            GradeCalculator.RecalculateGrade(grade, subject, student);
            summary.ImportedGradeRecords++;
        }

        summary.Messages.Add($"Đã nạp Danh sách điểm môn '{subject.DisplayCodeAndName}' ({resolvedSemester}) vào lớp '{schoolClass.Name}' ({subject.Grades.Count} HV).");
    }

    private static bool IsGenericSheetName(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName)) return true;
        var s = sheetName.Trim();
        if (s.Equals("Sheet", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Worksheet", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Bảng điểm", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("BangDiem", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Bang diem", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Data", StringComparison.OrdinalIgnoreCase) ||
            s.Equals("Export", StringComparison.OrdinalIgnoreCase))
            return true;

        if (s.StartsWith("Sheet", StringComparison.OrdinalIgnoreCase) && s[5..].Trim().All(char.IsDigit))
            return true;
        if (s.StartsWith("Trang", StringComparison.OrdinalIgnoreCase) && s.Any(char.IsDigit))
            return true;

        return false;
    }

    private static string ResolveFallbackSubjectName(string fallbackFileName, string sheetName, int totalSheetsInFile)
    {
        // Khi mỗi file Excel là 1 môn riêng (ví dụ CSL.xlsx, english.xlsx, GDQP.xlsx... có sheet mặc định tên "Sheet" / "Sheet1"),
        // BẮT BUỘC ưu tiên lấy tên file (CSL, english, GDQP...) thay vì tên tab "Sheet"!
        if (totalSheetsInFile <= 1 || IsGenericSheetName(sheetName))
        {
            if (totalSheetsInFile > 1 && !string.IsNullOrWhiteSpace(sheetName))
                return $"{fallbackFileName} - {sheetName}";
            return fallbackFileName;
        }

        return sheetName.Trim();
    }

    private static string? ExtractAnySubjectPrefix(List<List<string>> rows, int maxRow)
    {
        string[] prefixes = ["Môn học/mô đun:", "Tên MH/MĐ:", "Tên môn học/mô đun:", "Tên môn học:", "Môn học:", "Mô đun:", "Môn:"];
        foreach (var p in prefixes)
        {
            var v = ExtractPrefixedValue(rows, maxRow, p);
            if (!string.IsNullOrWhiteSpace(v))
            {
                var dashIdx = v.IndexOf("- Số tín chỉ", StringComparison.OrdinalIgnoreCase);
                return dashIdx > 0 ? v[..dashIdx].Trim() : v.Trim();
            }
        }
        return null;
    }

    private static (string SubjectCode, string SubjectName, string ClassShortCode, string AcademicYear, string Semester) ParseGradeBannerLine(
        string bannerLine,
        string sheetName,
        string fallbackFileName,
        int totalSheetsInFile)
    {
        var defaultSub = ResolveFallbackSubjectName(fallbackFileName, sheetName, totalSheetsInFile);
        if (string.IsNullOrWhiteSpace(bannerLine))
        {
            return (string.Empty, defaultSub, string.Empty, "2025 - 2026", string.Empty);
        }

        string subCode = string.Empty;
        string subName = defaultSub;
        string classCode = string.Empty;
        string acadYear = "2025 - 2026";
        string semester = string.Empty;

        var parts = bannerLine.Split('_').Select(p => p.Trim()).Where(p => p.Length > 0).ToList();
        foreach (var part in parts)
        {
            if (part.StartsWith("BẢNG ĐIỂM MÔN HỌC", StringComparison.OrdinalIgnoreCase))
            {
                var rawSub = part["BẢNG ĐIỂM MÔN HỌC".Length..].Trim(' ', ':', '-');
                if (!string.IsNullOrWhiteSpace(rawSub))
                    (subCode, subName) = SplitSubjectCodeAndName(rawSub);
            }
            else if (part.StartsWith("BẢNG ĐIỂM MÔN", StringComparison.OrdinalIgnoreCase))
            {
                var rawSub = part["BẢNG ĐIỂM MÔN".Length..].Trim(' ', ':', '-');
                if (!string.IsNullOrWhiteSpace(rawSub))
                    (subCode, subName) = SplitSubjectCodeAndName(rawSub);
            }
            else if (part.StartsWith("LỚP ", StringComparison.OrdinalIgnoreCase))
            {
                classCode = part["LỚP ".Length..].Trim();
            }
            else if (part.StartsWith("NIÊN HỌC", StringComparison.OrdinalIgnoreCase))
            {
                acadYear = part["NIÊN HỌC".Length..].Trim();
            }
            else if (part.StartsWith("HỌC KÌ", StringComparison.OrdinalIgnoreCase) || part.StartsWith("HỌC KỲ", StringComparison.OrdinalIgnoreCase))
            {
                semester = NormalizeBannerSemester(part);
            }
        }

        return (subCode, subName, classCode, acadYear, semester);
    }

    public static (string Code, string Name) SplitSubjectCodeAndName(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return (string.Empty, "Môn học mới");
        var s = raw.Trim();

        // Tìm dấu '-' cuối cùng mà toàn bộ chuỗi bên trái không chứa khoảng trắng (ví dụ: "D-HQTCSDLACES-HQT CSDL ACCESS")
        int splitIdx = -1;
        for (int i = 0; i < s.Length; i++)
        {
            if (s[i] == '-')
            {
                var left = s[..i];
                if (!left.Contains(' ') && left.Length >= 2)
                {
                    splitIdx = i;
                }
            }
        }

        if (splitIdx > 0 && splitIdx + 1 < s.Length)
        {
            return (s[..splitIdx].Trim(), s[(splitIdx + 1)..].Trim());
        }

        return (string.Empty, s);
    }

    private static string NormalizeBannerSemester(string raw)
    {
        var digits = new string(raw.Where(char.IsDigit).ToArray());
        return digits switch
        {
            "1" => "Học kỳ I (Năm thứ nhất)",
            "2" => "Học kỳ II (Năm thứ nhất)",
            "3" => "Học kỳ I (Năm thứ hai)",
            "4" => "Học kỳ II (Năm thứ hai)",
            _ => raw.Trim()
        };
    }

    private static bool IsFooterStartRow(List<string> row)
    {
        for (int i = 0; i < Math.Min(5, row.Count); i++)
        {
            var c = row[i].Trim();
            if (string.IsNullOrEmpty(c)) continue;
            if (c.Contains("PHÒNG ĐÀO TẠO", StringComparison.OrdinalIgnoreCase) ||
                c.Contains("TRƯỞNG KHOA", StringComparison.OrdinalIgnoreCase) ||
                c.Contains("NGƯỜI LẬP", StringComparison.OrdinalIgnoreCase) ||
                c.Contains("CB TỔNG HỢP", StringComparison.OrdinalIgnoreCase) ||
                c.Contains("GIẢNG VIÊN GIẢNG DẠY", StringComparison.OrdinalIgnoreCase) ||
                c.StartsWith("Cộng:", StringComparison.OrdinalIgnoreCase) ||
                c.StartsWith("Tổng số", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }
        return false;
    }

    private static bool IsValidStudentCodeRow(string? code)
    {
        if (string.IsNullOrWhiteSpace(code)) return false;
        var s = code.Trim();
        if (s.Contains(' ') ||
            s.Contains("PHÒNG ĐÀO TẠO", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("TRƯỞNG KHOA", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("NGƯỜI LẬP", StringComparison.OrdinalIgnoreCase) ||
            s.StartsWith("Cộng:", StringComparison.OrdinalIgnoreCase) ||
            s.StartsWith("Tổng", StringComparison.OrdinalIgnoreCase))
            return false;
        return true;
    }

    private static void ImportLegacyMachineGradeSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackName,
        string sheetName,
        int totalSheetsInFile,
        ImportSummaryResult summary,
        string? targetSemester,
        SubjectImportOverride? subjectMetaOverride)
    {
        string className = ExtractPrefixedValue(rows, headerIdx, "Lớp:") ?? fallbackName;
        string rawSubName = ExtractAnySubjectPrefix(rows, headerIdx) ?? ResolveFallbackSubjectName(fallbackName, sheetName, totalSheetsInFile);
        var resolvedMeta = ResolveSubjectMetadata(workspace, rawSubName, string.Empty, subjectMetaOverride);
        string subjectName = resolvedMeta.Name;

        var colMap = BuildColumnIndexMap(rows[headerIdx]);
        var codes = new List<string>();
        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var c = GetCell(rows[r], colMap, "StudentCode");
            if (IsValidStudentCodeRow(c)) codes.Add(c);
        }

        var schoolClass = ResolveClassSmart(workspace, className, codes, fallbackName);
        var semester = SemesterCatalog.NormalizeSemester(targetSemester);
        var subject = GetOrCreateSubject(schoolClass, subjectName, resolvedMeta.Code, semester, schoolClass.AcademicYears, out bool isNewSub, resolvedMeta.Credits, resolvedMeta.ExcludeFromSummary);
        if (isNewSub) summary.ImportedSubjects++;

        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCell(row, colMap, "StudentCode");
            if (!IsValidStudentCodeRow(code)) continue;

            var firstName = GetCell(row, colMap, "StudentFirstName");
            var lastName = GetCell(row, colMap, "StudentLastName");

            var student = UpsertStudentBasic(schoolClass, code, firstName, lastName, summary);
            var grade = GetOrCreateGrade(subject, student.StudentCode);
            if (grade.IsLocked) continue; // Giữ nguyên điểm dòng đã khóa khi Import

            // Bỏ qua các cột Mark11..Mark211 (HS 11..HS 26), giữ nguyên TestAverage và điểm thi/tổng kết
            grade.TestAverage = ParseNullableDouble(GetCell(row, colMap, "TestAverage"));
            grade.Exam1 = ParseNullableDouble(GetCell(row, colMap, "Exam1"));
            grade.Exam2 = ParseNullableDouble(GetCell(row, colMap, "Exam2"));
            grade.Summary1 = ParseNullableDouble(GetCell(row, colMap, "Summary1"));
            grade.Summary2 = ParseNullableDouble(GetCell(row, colMap, "Summary2"));
            var desc = GetCell(row, colMap, "Description");
            if (!string.IsNullOrWhiteSpace(desc))
                grade.Note = desc;

            GradeCalculator.RecalculateGrade(grade, subject, student);
            summary.ImportedGradeRecords++;
        }

        summary.Messages.Add($"Đã nạp Danh sách điểm môn '{subject.Name}' cho lớp '{schoolClass.Name}' ({subject.Grades.Count} HV).");
    }

    private static void ImportLegacyVietnameseGradeSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackName,
        string sheetName,
        int totalSheetsInFile,
        ImportSummaryResult summary,
        string? targetSemester,
        SubjectImportOverride? subjectMetaOverride)
    {
        string className = ExtractPrefixedValue(rows, headerIdx, "Lớp:") ?? fallbackName;
        string rawSubName = ExtractAnySubjectPrefix(rows, headerIdx) ?? ResolveFallbackSubjectName(fallbackName, sheetName, totalSheetsInFile);
        var resolvedMeta = ResolveSubjectMetadata(workspace, rawSubName, string.Empty, subjectMetaOverride);
        string subjectName = resolvedMeta.Name;
        var schoolClass = ResolveClassSmart(workspace, className, [], fallbackName);
        var semester = SemesterCatalog.NormalizeSemester(targetSemester);
        var subject = GetOrCreateSubject(schoolClass, subjectName, resolvedMeta.Code, semester, schoolClass.AcademicYears, out bool isNewSub, resolvedMeta.Credits, resolvedMeta.ExcludeFromSummary);
        if (isNewSub) summary.ImportedSubjects++;

        int startRow = headerIdx + 1;
        while (startRow < rows.Count && !int.TryParse(GetCellAt(rows[startRow], 0), out _))
            startRow++;

        for (int r = startRow; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCellAt(row, 1);
            if (!IsValidStudentCodeRow(code)) continue;

            var student = UpsertStudentBasic(schoolClass, code, GetCellAt(row, 2), GetCellAt(row, 3), summary);
            var grade = GetOrCreateGrade(subject, student.StudentCode);
            if (grade.IsLocked) continue; // Giữ nguyên điểm dòng đã khóa khi Import

            // Bỏ qua các cột điểm thành phần HS 11..26 (cột 4..17), chỉ nạp trực tiếp TBKT & điểm thi
            grade.TestAverage = ParseNullableDouble(GetCellAt(row, 18));
            grade.Exam1 = ParseNullableDouble(GetCellAt(row, 19));
            grade.Exam2 = ParseNullableDouble(GetCellAt(row, 20));
            grade.Summary1 = ParseNullableDouble(GetCellAt(row, 21));
            grade.Summary2 = ParseNullableDouble(GetCellAt(row, 22));
            grade.Note = GetCellAt(row, 23);

            GradeCalculator.RecalculateGrade(grade, subject, student);
            summary.ImportedGradeRecords++;
        }

        summary.Messages.Add($"Đã nạp Danh sách điểm môn '{subject.Name}' cho lớp '{schoolClass.Name}'.");
    }

    private static void ImportStudentListProfiles(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fileName,
        string sheetName,
        ImportSummaryResult summary,
        string? overrideCohortLabel = null,
        string? overrideAcademicYears = null,
        IDictionary<string, string>? cohortYearMap = null)
    {
        string? headerClassName = ExtractPrefixedValue(rows, headerIdx, "LỚP:")
                                  ?? ExtractPrefixedValue(rows, headerIdx, "Lớp:");
        var colMap = BuildColumnIndexMap(rows[headerIdx]);
        int countBefore = summary.ImportedStudents + summary.UpdatedStudents;

        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCellAny(row, colMap, "Mã SV", "Mã số HS, SV", "Mã số HS,SV");
            if (!IsValidStudentCodeRow(code)) continue;

            var firstName = GetCellAny(row, colMap, "Họ đệm");
            var lastName = GetCellAny(row, colMap, "Tên");
            if (string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(lastName))
                continue;

            var rowClassName = GetCellAny(row, colMap, "Lớp học", "Mã lớp");
            var resolvedClassLabel = !string.IsNullOrWhiteSpace(rowClassName)
                ? rowClassName
                : (!string.IsNullOrWhiteSpace(headerClassName) ? headerClassName : InferClassFromStudentCode(code, fileName));

            var schoolClass = ResolveClassSmart(workspace, resolvedClassLabel, [code], fileName, cohortYearMap);

            // Nếu trước đó nạp Danh sách điểm trước (tên lớp đang là mã ngắn TCTHUDAK28), nay nạp Danh sách học viên có tên đầy đủ thì nâng cấp tên lớp!
            if (!string.IsNullOrWhiteSpace(rowClassName) && rowClassName.Contains(' ') && !schoolClass.Name.Contains(' '))
            {
                if (string.IsNullOrWhiteSpace(schoolClass.ClassCode))
                    schoolClass.ClassCode = schoolClass.Name;
                schoolClass.Name = rowClassName.Trim();
                InferMajorFromClassName(schoolClass, cohortYearMap);
            }

            if (!string.IsNullOrWhiteSpace(overrideCohortLabel))
            {
                schoolClass.CohortLabel = CohortCatalogHelper.NormalizeCohortLabel(overrideCohortLabel);
                schoolClass.AcademicYears = !string.IsNullOrWhiteSpace(overrideAcademicYears)
                    ? overrideAcademicYears.Trim()
                    : CohortCatalogHelper.ResolveAcademicYearsForCohort(schoolClass.CohortLabel, cohortYearMap);
            }
            else if (!string.IsNullOrWhiteSpace(overrideAcademicYears))
            {
                schoolClass.AcademicYears = overrideAcademicYears.Trim();
            }

            var existing = schoolClass.Students.FirstOrDefault(s => s.StudentCode.Equals(code, StringComparison.OrdinalIgnoreCase));
            bool isNew = existing is null;
            var st = existing ?? new StudentProfile { StudentCode = code.Trim() };

            st.FirstName = firstName.Trim();
            st.LastName = lastName.Trim();
            st.ClassName = schoolClass.Name;

            var genderRaw = GetCellAny(row, colMap, "Giới tính", "Phái", "GT  (1. Nam, 0. Nữ)", "GT (1. Nam, 0. Nữ)");
            if (!string.IsNullOrWhiteSpace(genderRaw))
            {
                st.Gender = genderRaw.Trim() switch
                {
                    "0" => "Nữ",
                    "1" => "Nam",
                    _ => genderRaw.Trim()
                };
            }

            var dob = GetCellAny(row, colMap, "Ngày sinh");
            var bMonth = GetCellAny(row, colMap, "Tháng sinh");
            var bYear = GetCellAny(row, colMap, "Năm sinh");
            if (!string.IsNullOrWhiteSpace(dob) && !string.IsNullOrWhiteSpace(bMonth) && !string.IsNullOrWhiteSpace(bYear) && dob.Length <= 2)
                st.BirthDate = $"{dob.PadLeft(2, '0')}/{bMonth.PadLeft(2, '0')}/{bYear}";
            else if (!string.IsNullOrWhiteSpace(dob))
                st.BirthDate = StudentProfile.NormalizeBirthDate(dob);

            SetIfNotEmpty(v => st.ClassGroup = v, GetCellAny(row, colMap, "Nhóm lớp"));
            SetIfNotEmpty(v => st.IdCardNumber = v, GetCellAny(row, colMap, "CMND", "CCCD"));
            SetIfNotEmpty(v => st.BirthPlace = v, GetCellAny(row, colMap, "Nơi sinh"));
            SetIfNotEmpty(v => st.Ethnicity = v, GetCellAny(row, colMap, "Dân tộc"));
            SetIfNotEmpty(v => st.EthnicityCode = v, GetCellAny(row, colMap, "Mã dân tộc"));
            SetIfNotEmpty(v => st.Religion = v, GetCellAny(row, colMap, "Tôn giáo"));
            SetIfNotEmpty(v => st.EducationLevel = v, GetCellAny(row, colMap, "Bậc đào tạo"));
            SetIfNotEmpty(v => st.CulturalClass = v, GetCellAny(row, colMap, "Lớp VH"));
            SetIfNotEmpty(v => st.Phone = v, GetCellAny(row, colMap, "Số điện thoại", "Điện thoại"));

            st.AdmissionScore1 = ParseNullableDouble(GetCellAny(row, colMap, "Điểm 1", "ĐM1", "Toán")) ?? st.AdmissionScore1;
            st.AdmissionScore2 = ParseNullableDouble(GetCellAny(row, colMap, "Điểm 2", "ĐM2", "Văn")) ?? st.AdmissionScore2;
            st.AdmissionScore3 = ParseNullableDouble(GetCellAny(row, colMap, "Điểm 3")) ?? st.AdmissionScore3;
            st.PriorityScore = ParseNullableDouble(GetCellAny(row, colMap, "ĐBQ")) ?? st.PriorityScore;

            SetIfNotEmpty(v => st.AdmissionsOfficer = v, GetCellAny(row, colMap, "Cán bộ tuyển sinh", "CBTS"));
            SetIfNotEmpty(v => st.PermanentAddress = v, GetCellAny(row, colMap, "Hộ khẩu thường trú"));
            SetIfNotEmpty(v => st.GraduationSystem = v, GetCellAny(row, colMap, "TĐHV", "Hệ tốt nghiệp"));
            SetIfNotEmpty(v => st.ContactAddress = v, GetCellAny(row, colMap, "Địa chỉ liên lạc"));
            SetIfNotEmpty(v => st.HighSchoolName = v, GetCellAny(row, colMap, "Trường THPT", "Nơi tốt nghiệp"));
            SetIfNotEmpty(v => st.GraduationYear = v, GetCellAny(row, colMap, "Năm TN", "Năm tốt nghiệp"));
            SetIfNotEmpty(v => st.DiplomaSerial = v, GetCellAny(row, colMap, "Số hiệu BTN"));

            SetIfNotEmpty(v => st.MotherName = v, GetCellAny(row, colMap, "Tên mẹ", "Họ tên mẹ"));
            SetIfNotEmpty(v => st.MotherPhone = v, GetCellAny(row, colMap, "Điện thoại mẹ"));
            SetIfNotEmpty(v => st.FatherName = v, GetCellAny(row, colMap, "Tên cha", "Họ tên cha"));
            SetIfNotEmpty(v => st.FatherPhone = v, GetCellAny(row, colMap, "Điện thoại cha"));

            st.DocWorkConfirm = ParseCheckbox(GetCellAny(row, colMap, "X.nhận C.tác")) || st.DocWorkConfirm;
            st.DocAdmissionNotice = ParseCheckbox(GetCellAny(row, colMap, "Giấy Báo Nhập học")) || st.DocAdmissionNotice;
            st.DocBirthCert = ParseCheckbox(GetCellAny(row, colMap, "Giấy KS", "GKS, CCCD")) || st.DocBirthCert;
            st.DocIdCard = ParseCheckbox(GetCellAny(row, colMap, "Giấy CMND")) || st.DocIdCard;
            st.DocHousehold = ParseCheckbox(GetCellAny(row, colMap, "HKTT", "HK")) || st.DocHousehold;
            st.DocTempGrad = ParseCheckbox(GetCellAny(row, colMap, "C.nhận TN TT", "CN")) || st.DocTempGrad;
            st.DocDiploma = ParseCheckbox(GetCellAny(row, colMap, "Bằng TN", "Bằng")) || st.DocDiploma;
            SetIfNotEmpty(v => st.DocOtherCert = v, GetCellAny(row, colMap, "C.nhận / BTN khác"));
            st.DocTranscript = ParseCheckbox(GetCellAny(row, colMap, "Bảng điểm")) || st.DocTranscript;
            st.DocSchoolRecord = ParseCheckbox(GetCellAny(row, colMap, "Học bạ", "HB")) || st.DocSchoolRecord;
            st.DocPhoto = ParseCheckbox(GetCellAny(row, colMap, "Ảnh thẻ", "Ảnh")) || st.DocPhoto;
            st.TuitionPhase1 = ParseCheckbox(GetCellAny(row, colMap, "Học phí đợt 1")) || st.TuitionPhase1;
            st.TuitionDebt = ParseCheckbox(GetCellAny(row, colMap, "Nợ học phí")) || st.TuitionDebt;

            SetIfNotEmpty(v => st.Decision = v, GetCellAny(row, colMap, "Quyết định"));
            SetIfNotEmpty(v => st.Status = v, GetCellAny(row, colMap, "Trạng thái"));
            SetIfNotEmpty(v => st.Note = v, GetCellAny(row, colMap, "Ghi chú"));
            SetIfNotEmpty(v => st.OverallClassification = v, GetCellAny(row, colMap, "Xếp loại"));
            st.OverallGpa = ParseNullableDouble(GetCellAny(row, colMap, "TCB")) ?? st.OverallGpa;
            SetIfNotEmpty(v => st.Province = v, GetCellAny(row, colMap, "Tỉnh-TP"));
            SetIfNotEmpty(v => st.ProvinceCode = v, GetCellAny(row, colMap, "Mã tỉnh thành"));
            SetIfNotEmpty(v => st.District = v, GetCellAny(row, colMap, "Quận-Huyện"));
            SetIfNotEmpty(v => st.DistrictCode = v, GetCellAny(row, colMap, "Mã quận huyện"));
            SetIfNotEmpty(v => st.ExemptionCategory = v, GetCellAny(row, colMap, "Đối tượng miễn giảm"));
            st.ExemptionPercent = ParseNullableDouble(GetCellAny(row, colMap, "PT miễn")) ?? st.ExemptionPercent;

            var major = GetCellAny(row, colMap, "Ngành học");
            if (!string.IsNullOrWhiteSpace(major))
                schoolClass.MajorName = major;

            if (isNew)
            {
                schoolClass.Students.Add(st);
                summary.ImportedStudents++;
            }
            else
            {
                summary.UpdatedStudents++;
            }
        }

        int processed = (summary.ImportedStudents + summary.UpdatedStudents) - countBefore;
        summary.Messages.Add($"Đã nạp Danh sách học viên ({processed} học viên) từ '{sheetName}'.");
    }

    private static void ImportSemesterSynthesisSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        string sheetName,
        ImportSummaryResult summary)
    {
        int titleIdx = FindRowIndex(rows, r => r.Any(c => c.Contains("BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP", StringComparison.OrdinalIgnoreCase)));
        string className = ExtractPrefixedValue(rows, Math.Min(rows.Count - 1, titleIdx + 4), "LỚP:") ?? sheetName;
        string semesterLine = rows.Skip(titleIdx + 1).Take(4)
            .SelectMany(r => r)
            .FirstOrDefault(c => c.Contains("Học kì", StringComparison.OrdinalIgnoreCase) || c.Contains("Học kỳ", StringComparison.OrdinalIgnoreCase))
            ?? "Học kỳ I (Năm thứ nhất)";
        var semester = semesterLine.Split('-')[0].Trim();

        int headerIdx = FindRowIndex(rows, r => r.Any(c => c.Contains("Mã số HS", StringComparison.OrdinalIgnoreCase)) &&
                                                r.Any(c => c.Contains("TBC học tập", StringComparison.OrdinalIgnoreCase)));
        if (headerIdx < 0) return;

        var schoolClass = ResolveClassSmart(workspace, className, [], sheetName);
        var headerRow = rows[headerIdx];
        var creditRow = headerIdx > 0 ? rows[headerIdx - 1] : [];

        int tbcCol = headerRow.FindIndex(c => c.Contains("TBC học tập", StringComparison.OrdinalIgnoreCase));
        if (tbcCol < 0) tbcCol = headerRow.Count;

        var subjectCols = new List<(int StartCol, SubjectModule Subject)>();
        for (int c = 6; c < tbcCol; c++)
        {
            var subName = headerRow[c].Trim();
            if (string.IsNullOrWhiteSpace(subName)) continue;

            var sub = GetOrCreateSubject(schoolClass, subName, string.Empty, semester, schoolClass.AcademicYears, out bool isNewSub);
            if (isNewSub) summary.ImportedSubjects++;

            for (int k = c; k < Math.Min(c + 5, creditRow.Count); k++)
            {
                if (double.TryParse(creditRow[k], NumberStyles.Any, CultureInfo.InvariantCulture, out var cr) && cr > 0 && cr <= 15)
                {
                    sub.Credits = cr;
                    break;
                }
            }

            subjectCols.Add((c, sub));
        }

        int dataStart = headerIdx + 3;
        for (int r = dataStart; r < rows.Count; r++)
        {
            var row = rows[r];
            if (!int.TryParse(GetCellAt(row, 0), out _)) continue;
            var code = GetCellAt(row, 1);
            if (!IsValidStudentCodeRow(code)) continue;

            var student = UpsertStudentBasic(schoolClass, code, GetCellAt(row, 2), GetCellAt(row, 3), summary);
            var dob = GetCellAt(row, 5);
            if (!string.IsNullOrWhiteSpace(dob) && string.IsNullOrWhiteSpace(student.BirthDate))
                student.BirthDate = StudentProfile.NormalizeBirthDate(dob);

            var noteColVal = GetCellAt(row, tbcCol + 3);
            if (!string.IsNullOrWhiteSpace(noteColVal))
            {
                student.Note = noteColVal;
                if (noteColVal.Contains("Rút", StringComparison.OrdinalIgnoreCase))
                    student.Status = "Rút HS";
            }

            foreach (var (col, sub) in subjectCols)
            {
                var grade = GetOrCreateGrade(sub, student.StudentCode);
                if (grade.IsLocked) continue; // Giữ nguyên điểm dòng đã khóa khi Import
                grade.TestAverage = ParseNullableDouble(GetCellAt(row, col)) ?? grade.TestAverage;
                grade.Exam1 = ParseNullableDouble(GetCellAt(row, col + 1)) ?? grade.Exam1;
                grade.Exam2 = ParseNullableDouble(GetCellAt(row, col + 2)) ?? grade.Exam2;
                grade.Summary1 = ParseNullableDouble(GetCellAt(row, col + 3)) ?? grade.Summary1;
                grade.Summary2 = ParseNullableDouble(GetCellAt(row, col + 4)) ?? grade.Summary2;
                summary.ImportedGradeRecords++;
            }
        }

        summary.Messages.Add($"Đã nạp bảng tổng hợp học kỳ '{semester}' ({subjectCols.Count} môn) cho lớp '{schoolClass.Name}'.");
    }

    // =========================================================================
    // XUẤT MẪU 2 CHUẨN 30 CỘT: DANH SÁCH ĐIỂM MÔN HỌC (1 MÔN HOẶC NHIỀU MÔN A,B,C)
    // =========================================================================

    public static void ExportSubjectGradeListExcel(
        SchoolClass schoolClass,
        SubjectModule subject,
        string outputPath,
        AppSettings? settings = null)
    {
        using var wb = new XLWorkbook();
        var sheetName = MakeUniqueExcelSheetName(wb, subject.Name);
        WriteSubjectGrade30ColSheet(wb, sheetName, schoolClass, subject, settings ?? new AppSettings());
        wb.SaveAs(outputPath);
    }

    public static void ExportMultipleSubjectsToSingleExcel(
        SchoolClass schoolClass,
        IReadOnlyList<SubjectModule> subjects,
        string outputPath,
        AppSettings settings,
        MultiSubjectSheetLayout layout = MultiSubjectSheetLayout.Standard30ColGradeList,
        CustomTemplateDefinition? customTemplate = null,
        bool includeStudentRosterSheet = false,
        bool includeSemesterSummarySheet = false,
        bool includeCourseTotalTkSheet = false)
    {
        if (subjects.Count == 0 && !includeCourseTotalTkSheet)
            throw new InvalidOperationException("Vui lòng chọn ít nhất 1 môn học để xuất Excel.");

        if (layout == MultiSubjectSheetLayout.UserCustomTemplate && customTemplate is not null)
        {
            ExportMultipleSubjectsUsingCustomTemplate(schoolClass, subjects, customTemplate, settings, outputPath, includeStudentRosterSheet, includeCourseTotalTkSheet);
            return;
        }

        using var wb = new XLWorkbook();

        if (includeStudentRosterSheet)
        {
            WriteStudentRoster51ColSheet(wb, "DanhSachHocVien", schoolClass);
        }

        foreach (var sub in subjects)
        {
            var sheetName = MakeUniqueExcelSheetName(wb, sub.Name);
            switch (layout)
            {
                case MultiSubjectSheetLayout.Standard30ColGradeList:
                    WriteSubjectGrade30ColSheet(wb, sheetName, schoolClass, sub, settings);
                    break;
                case MultiSubjectSheetLayout.OfficialFinalSummary:
                    var finalKind = sub.ExamMode == SubjectExamMode.Internship
                        ? BuiltInTemplateKind.DiemTongKetThucTap
                        : BuiltInTemplateKind.DiemTongKetMonHoc;
                    var finalDoc = BuiltInReportEngine.BuildDocument(finalKind, schoolClass, sub, sub.Semester, settings);
                    BuiltInReportEngine.WriteReportDocumentToWorksheet(wb, sheetName, finalDoc);
                    break;
                case MultiSubjectSheetLayout.ExamEligibilitySheet:
                    var eligDoc = BuiltInReportEngine.BuildDocument(BuiltInTemplateKind.XetDieuKienDuThi, schoolClass, sub, sub.Semester, settings);
                    BuiltInReportEngine.WriteReportDocumentToWorksheet(wb, sheetName, eligDoc);
                    break;
                case MultiSubjectSheetLayout.ExamAttendanceSheet:
                    var examKind = sub.ExamMode == SubjectExamMode.OralOrPractical
                        ? BuiltInTemplateKind.DanhSachDuThiVanDap
                        : BuiltInTemplateKind.DanhSachDuThiViet;
                    var examDoc = BuiltInReportEngine.BuildDocument(examKind, schoolClass, sub, sub.Semester, settings);
                    BuiltInReportEngine.WriteReportDocumentToWorksheet(wb, sheetName, examDoc);
                    break;
            }
        }

        if (includeSemesterSummarySheet && subjects.Count > 0)
        {
            var semDoc = BuiltInReportEngine.BuildDocument(
                BuiltInTemplateKind.BangTongHopKetQuaHocKy,
                schoolClass,
                subjects[0],
                "Tất cả các học kỳ (Toàn khóa)",
                settings);
            BuiltInReportEngine.WriteReportDocumentToWorksheet(wb, MakeUniqueExcelSheetName(wb, "TongHopChung"), semDoc);
        }

        if (includeCourseTotalTkSheet)
        {
            var tkTab = MakeUniqueExcelSheetName(wb, "TK");
            BuiltInReportEngine.WriteCourseTotalTkSheet(wb, tkTab, schoolClass, subjects.Count > 0 ? subjects : schoolClass.Subjects, settings);
        }

        wb.SaveAs(outputPath);
    }

    private static void ExportMultipleSubjectsUsingCustomTemplate(
        SchoolClass schoolClass,
        IReadOnlyList<SubjectModule> subjects,
        CustomTemplateDefinition customTemplate,
        AppSettings settings,
        string outputPath,
        bool includeStudentRosterSheet,
        bool includeCourseTotalTkSheet)
    {
        using var masterWb = new XLWorkbook();
        if (includeStudentRosterSheet)
        {
            WriteStudentRoster51ColSheet(masterWb, "DanhSachHocVien", schoolClass);
        }

        foreach (var sub in subjects)
        {
            var tempSingle = Path.Combine(Path.GetTempPath(), $"sctccd_sub_{Guid.NewGuid():N}.xlsx");
            try
            {
                CustomTemplateEngine.ExportPopulatedExcel(customTemplate, schoolClass, sub, sub.Semester, settings, tempSingle);
                using var subWb = new XLWorkbook(tempSingle);
                var srcSheet = subWb.Worksheets.First();
                var targetName = MakeUniqueExcelSheetName(masterWb, sub.Name);
                srcSheet.CopyTo(masterWb, targetName);
            }
            finally
            {
                if (File.Exists(tempSingle)) File.Delete(tempSingle);
            }
        }

        if (includeCourseTotalTkSheet)
        {
            var tkTab = MakeUniqueExcelSheetName(masterWb, "TK");
            BuiltInReportEngine.WriteCourseTotalTkSheet(masterWb, tkTab, schoolClass, subjects.Count > 0 ? subjects : schoolClass.Subjects, settings);
        }

        masterWb.SaveAs(outputPath);
    }

    public static void WriteSubjectGrade30ColSheet(
        XLWorkbook wb,
        string sheetName,
        SchoolClass schoolClass,
        SubjectModule subject,
        AppSettings settings)
    {
        var ws = wb.Worksheets.Add(sheetName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        ws.Cell(1, 1).Value = settings.GoverningBody;
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(2, 1).Value = settings.SchoolName;
        ws.Cell(2, 1).Style.Font.Bold = true;

        var subTitlePart = string.IsNullOrWhiteSpace(subject.SubjectCode)
            ? subject.Name.ToUpperInvariant()
            : $"{subject.SubjectCode.ToUpperInvariant()}-{subject.Name.ToUpperInvariant()}";
        var classCodePart = !string.IsNullOrWhiteSpace(schoolClass.ClassCode)
            ? schoolClass.ClassCode.ToUpperInvariant()
            : BuildClassAcronym(schoolClass.Name);
        var yearPart = !string.IsNullOrWhiteSpace(subject.AcademicYear) ? subject.AcademicYear : schoolClass.AcademicYears;
        var semPart = FormatShortBannerSemester(subject.Semester);

        ws.Cell(3, 1).Value = $"BẢNG ĐIỂM MÔN {subTitlePart} _ LỚP {classCodePart} _ NIÊN HỌC {yearPart} _ {semPart}";
        ws.Cell(3, 1).Style.Font.Bold = true;
        ws.Cell(3, 1).Style.Font.FontSize = 12;
        ws.Range(3, 1, 3, 30).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        // Dòng 4: Nhóm tiêu đề cột
        SetMergedGroupHeader(ws, 4, 1, 4, "SINH VIÊN");
        SetMergedGroupHeader(ws, 4, 5, 8, "KT THƯỜNG XUYÊN (HS1)");
        SetMergedGroupHeader(ws, 4, 9, 14, "KT ĐỊNH KÌ (HS2)");
        ws.Cell(4, 15).Value = "TBKT";
        SetMergedGroupHeader(ws, 4, 16, 18, "KT HẾT MÔN");
        SetMergedGroupHeader(ws, 4, 19, 21, "TKM");
        SetMergedGroupHeader(ws, 4, 22, 23, "LẦN HỌC");
        SetMergedGroupHeader(ws, 4, 24, 26, "ĐĂNG KÝ");
        SetMergedGroupHeader(ws, 4, 27, 30, "Hệ thống");

        // Dòng 5: 30 tiêu đề cột chi tiết chuẩn Mẫu 2
        string[] cols =
        [
            "Mã SV", "Họ đệm", "Tên", "Ngày sinh",
            "HS 11", "HS 12", "HS 13", "HS 14",
            "HS 21", "HS 22", "HS 23", "HS 24", "HS 25", "HS 26",
            "TBKT",
            "Thi 1", "Thi 2", "Thi 3",
            "Lần 1", "Lần 2", "Lần 3",
            "Nhóm", "Lần học",
            "Không ĐK", "Điểm chuyển", "Miễn học",
            "Ngày tạo", "Người tạo", "Ngày sửa", "Người sửa"
        ];

        for (int c = 0; c < cols.Length; c++)
        {
            ws.Cell(5, c + 1).Value = cols[c];
        }

        var headerRange = ws.Range(4, 1, 5, 30);
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        int rowIdx = 6;
        string todayIso = DateTime.Now.ToString("yyyy-MM-dd");
        var enrolledStudents = schoolClass.Students
            .Where(s => s.IsEnrolledInSemester(subject.Semester))
            .ToList();

        foreach (var st in enrolledStudents)
        {
            var g = subject.Grades.FirstOrDefault(x => x.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase))
                    ?? new StudentSubjectGrade { StudentCode = st.StudentCode };

            ws.Cell(rowIdx, 1).Value = st.StudentCode;
            ws.Cell(rowIdx, 2).Value = st.FirstName;
            ws.Cell(rowIdx, 3).Value = st.LastName;
            ws.Cell(rowIdx, 4).Value = st.BirthDate;

            SetNum(ws.Cell(rowIdx, 5), g.Mark11);
            SetNum(ws.Cell(rowIdx, 6), g.Mark12);
            SetNum(ws.Cell(rowIdx, 7), g.Mark13);
            SetNum(ws.Cell(rowIdx, 8), g.Mark14);

            SetNum(ws.Cell(rowIdx, 9), g.Mark21);
            SetNum(ws.Cell(rowIdx, 10), g.Mark22);
            SetNum(ws.Cell(rowIdx, 11), g.Mark23);
            SetNum(ws.Cell(rowIdx, 12), g.Mark24);
            SetNum(ws.Cell(rowIdx, 13), g.Mark25);
            SetNum(ws.Cell(rowIdx, 14), g.Mark26);

            SetNum(ws.Cell(rowIdx, 15), g.TestAverage, highlightZero: true);
            ws.Cell(rowIdx, 15).Style.Font.Bold = true;

            SetNum(ws.Cell(rowIdx, 16), g.Exam1, highlightZero: true);
            SetNum(ws.Cell(rowIdx, 17), g.Exam2, highlightZero: true);
            SetNum(ws.Cell(rowIdx, 18), g.Exam3, highlightZero: true);

            SetNum(ws.Cell(rowIdx, 19), g.Summary1, highlightZero: true);
            ws.Cell(rowIdx, 19).Style.Font.Bold = true;
            SetNum(ws.Cell(rowIdx, 20), g.Summary2, highlightZero: true);
            SetNum(ws.Cell(rowIdx, 21), g.Summary3, highlightZero: true);

            ws.Cell(rowIdx, 22).Value = string.IsNullOrWhiteSpace(g.StudyGroup) ? "0" : g.StudyGroup;
            ws.Cell(rowIdx, 23).Value = g.AttemptCount > 0 ? g.AttemptCount : 1;

            ws.Cell(rowIdx, 24).Value = BoolChk(g.NotRegistered);
            ws.Cell(rowIdx, 25).Value = BoolChk(g.TransferredGrade);
            ws.Cell(rowIdx, 26).Value = BoolChk(g.Exempted);

            ws.Cell(rowIdx, 27).Value = string.IsNullOrWhiteSpace(g.CreatedDate) ? todayIso : g.CreatedDate;
            ws.Cell(rowIdx, 28).Value = string.IsNullOrWhiteSpace(g.CreatedBy) ? settings.CompilerName : g.CreatedBy;
            ws.Cell(rowIdx, 29).Value = string.IsNullOrWhiteSpace(g.ModifiedDate) ? todayIso : g.ModifiedDate;
            ws.Cell(rowIdx, 30).Value = string.IsNullOrWhiteSpace(g.ModifiedBy) ? settings.CompilerName : g.ModifiedBy;
            rowIdx++;
        }

        var tableRange = ws.Range(4, 1, Math.Max(5, rowIdx - 1), 30);
        tableRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tableRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        rowIdx += 1;
        ws.Cell(rowIdx, 1).Value = "PHÒNG ĐÀO TẠO";
        ws.Cell(rowIdx, 1).Style.Font.Bold = true;

        var now = DateTime.Now;
        ws.Cell(rowIdx, 10).Value = $"{settings.ProvinceName}, ngày {now:dd} tháng {now:MM} năm {now:yyyy}";
        ws.Cell(rowIdx, 10).Style.Font.Italic = true;
        ws.Cell(rowIdx + 1, 10).Value = "NGƯỜI LẬP BIỂU";
        ws.Cell(rowIdx + 1, 10).Style.Font.Bold = true;

        if (!string.IsNullOrWhiteSpace(settings.TrainingHeadName))
            ws.Cell(rowIdx + 5, 1).Value = settings.TrainingHeadName;
        if (!string.IsNullOrWhiteSpace(settings.CompilerName))
            ws.Cell(rowIdx + 5, 10).Value = settings.CompilerName;

        ws.Columns().AdjustToContents();
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    // =========================================================================
    // XUẤT MẪU 1 CHUẨN 51 CỘT: DANH SÁCH HỌC VIÊN
    // =========================================================================

    public static void ExportStudentRosterExcel(SchoolClass schoolClass, string outputPath)
    {
        using var wb = new XLWorkbook();
        WriteStudentRoster51ColSheet(wb, "DanhSachHocVien", schoolClass);
        wb.SaveAs(outputPath);
    }

    public static void WriteStudentRoster51ColSheet(XLWorkbook wb, string sheetName, SchoolClass schoolClass)
    {
        var ws = wb.Worksheets.Add(sheetName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        ws.Cell(1, 1).Value = "HỒ SƠ SINH VIÊN";
        ws.Cell(1, 7).Value = "THÔNG TIN SINH VIÊN";
        ws.Range(1, 1, 1, 51).Style.Font.Bold = true;

        string[] headers =
        [
            "Chọn","Mã SV","Họ đệm","Tên","Giới tính","Ngày sinh","Nhóm lớp","CMND","Nơi sinh","Dân tộc",
            "Tôn giáo","Lớp học","Bậc đào tạo","Lớp VH","Số điện thoại","Điểm 1","Điểm 2","Điểm 3","Cán bộ tuyển sinh","Hộ khẩu thường trú",
            "TĐHV","Địa chỉ liên lạc","Trường THPT","Năm TN","Số hiệu BTN","Tên mẹ","Điện thoại mẹ","Tên cha","Điện thoại cha","X.nhận C.tác",
            "Giấy Báo Nhập học","Giấy KS","Giấy CMND","HKTT","C.nhận TN TT","Bằng TN","C.nhận / BTN khác","Bảng điểm","Học bạ","Ảnh thẻ",
            "Học phí đợt 1","Nợ học phí","Quyết định","Trạng thái","Ghi chú","Xếp loại","TCB","Tỉnh-TP","Đối tượng miễn giảm","PT miễn","Quận-Huyện"
        ];

        for (int c = 0; c < headers.Length; c++)
        {
            ws.Cell(2, c + 1).Value = headers[c];
            ws.Cell(2, c + 1).Style.Font.Bold = true;
            ws.Cell(2, c + 1).Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");
        }

        int r = 3;
        foreach (var s in schoolClass.Students)
        {
            ws.Cell(r, 1).Value = s.IsSelected ? "Checked" : "Unchecked";
            ws.Cell(r, 2).Value = s.StudentCode;
            ws.Cell(r, 3).Value = s.FirstName;
            ws.Cell(r, 4).Value = s.LastName;
            ws.Cell(r, 5).Value = s.Gender;
            ws.Cell(r, 6).Value = s.BirthDate;
            ws.Cell(r, 7).Value = s.ClassGroup;
            ws.Cell(r, 8).Value = s.IdCardNumber;
            ws.Cell(r, 9).Value = s.BirthPlace;
            ws.Cell(r, 10).Value = s.Ethnicity;
            ws.Cell(r, 11).Value = s.Religion;
            ws.Cell(r, 12).Value = string.IsNullOrWhiteSpace(s.ClassName) ? schoolClass.Name : s.ClassName;
            ws.Cell(r, 13).Value = s.EducationLevel;
            ws.Cell(r, 14).Value = s.CulturalClass;
            ws.Cell(r, 15).Value = s.Phone;
            SetNum(ws.Cell(r, 16), s.AdmissionScore1 ?? 0);
            SetNum(ws.Cell(r, 17), s.AdmissionScore2 ?? 0);
            SetNum(ws.Cell(r, 18), s.AdmissionScore3 ?? 0);
            ws.Cell(r, 19).Value = s.AdmissionsOfficer;
            ws.Cell(r, 20).Value = s.PermanentAddress;
            ws.Cell(r, 21).Value = s.GraduationSystem;
            ws.Cell(r, 22).Value = s.ContactAddress;
            ws.Cell(r, 23).Value = s.HighSchoolName;
            ws.Cell(r, 24).Value = s.GraduationYear;
            ws.Cell(r, 25).Value = s.DiplomaSerial;
            ws.Cell(r, 26).Value = s.MotherName;
            ws.Cell(r, 27).Value = s.MotherPhone;
            ws.Cell(r, 28).Value = s.FatherName;
            ws.Cell(r, 29).Value = s.FatherPhone;
            ws.Cell(r, 30).Value = BoolChk(s.DocWorkConfirm);
            ws.Cell(r, 31).Value = BoolChk(s.DocAdmissionNotice);
            ws.Cell(r, 32).Value = BoolChk(s.DocBirthCert);
            ws.Cell(r, 33).Value = BoolChk(s.DocIdCard);
            ws.Cell(r, 34).Value = BoolChk(s.DocHousehold);
            ws.Cell(r, 35).Value = BoolChk(s.DocTempGrad);
            ws.Cell(r, 36).Value = BoolChk(s.DocDiploma);
            ws.Cell(r, 37).Value = s.DocOtherCert;
            ws.Cell(r, 38).Value = BoolChk(s.DocTranscript);
            ws.Cell(r, 39).Value = BoolChk(s.DocSchoolRecord);
            ws.Cell(r, 40).Value = BoolChk(s.DocPhoto);
            ws.Cell(r, 41).Value = BoolChk(s.TuitionPhase1);
            ws.Cell(r, 42).Value = BoolChk(s.TuitionDebt);
            ws.Cell(r, 43).Value = s.Decision;
            ws.Cell(r, 44).Value = s.Status;
            ws.Cell(r, 45).Value = s.Note;
            ws.Cell(r, 46).Value = s.OverallClassification;
            SetNum(ws.Cell(r, 47), s.OverallGpa);
            ws.Cell(r, 48).Value = s.Province;
            ws.Cell(r, 49).Value = s.ExemptionCategory;
            ws.Cell(r, 50).Value = s.ExemptionPercent;
            ws.Cell(r, 51).Value = s.District;
            r++;
        }

        ws.Range(2, 1, Math.Max(2, r - 1), 51).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        ws.Range(2, 1, Math.Max(2, r - 1), 51).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Columns().AdjustToContents();
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        ws.PageSetup.CenterHorizontally = true;
    }

    public static string MakeUniqueExcelSheetName(XLWorkbook wb, string rawName)
    {
        char[] invalidChars = [':', '\\', '/', '?', '*', '[', ']'];
        var clean = new string((rawName ?? "MonHoc").Where(c => !invalidChars.Contains(c)).ToArray()).Trim();
        if (string.IsNullOrWhiteSpace(clean)) clean = "MonHoc";

        var baseName = clean.Length > 28 ? clean[..28].Trim() : clean;
        var candidate = baseName;
        int suffix = 2;
        while (wb.Worksheets.Any(w => w.Name.Equals(candidate, StringComparison.OrdinalIgnoreCase)))
        {
            candidate = $"{baseName}_{suffix++}";
            if (candidate.Length > 31)
                candidate = $"{baseName[..Math.Min(26, baseName.Length)]}_{suffix}";
        }
        return candidate;
    }

    private static void SetMergedGroupHeader(IXLWorksheet ws, int row, int col1, int col2, string text)
    {
        ws.Cell(row, col1).Value = text;
        ws.Range(row, col1, row, col2).Merge();
    }

    private static string FormatShortBannerSemester(string? semester)
    {
        if (string.IsNullOrWhiteSpace(semester)) return "HỌC KÌ 1";
        if (semester.Contains("II (Năm thứ nhất)", StringComparison.OrdinalIgnoreCase)) return "HỌC KÌ 2";
        if (semester.Contains("I (Năm thứ hai)", StringComparison.OrdinalIgnoreCase)) return "HỌC KÌ 3";
        if (semester.Contains("II (Năm thứ hai)", StringComparison.OrdinalIgnoreCase)) return "HỌC KÌ 4";
        if (semester.Contains("I (Năm thứ nhất)", StringComparison.OrdinalIgnoreCase)) return "HỌC KÌ 1";
        return semester.ToUpperInvariant();
    }

    private static string BoolChk(bool val) => val ? "Checked" : "Unchecked";

    private static void SetNum(IXLCell cell, double? val, bool highlightZero = false)
    {
        if (!val.HasValue) return;
        cell.Value = val.Value;
        if (highlightZero)
            BuiltInReportEngine.ApplyScoreCellFill(cell, val.Value);
    }

    private static SchoolClass ResolveClassSmart(
        CohortWorkspace ws,
        string? classLabelOrCode,
        IReadOnlyCollection<string> studentCodesInSheet,
        string fallbackName,
        IDictionary<string, string>? cohortYearMap = null)
    {
        // 1. Ưu tiên tuyệt đối ghép theo Mã SV trùng khớp (ví dụ TC04K28A01 có trong cả Mẫu 1 "Trung cấp Tin học ứng dụng A khóa 28" và Mẫu 2 "TCTHUDAK28")
        if (studentCodesInSheet.Count > 0)
        {
            var codeSet = new HashSet<string>(studentCodesInSheet, StringComparer.OrdinalIgnoreCase);
            var byStudentOverlap = ws.Classes
                .Select(c => (Class: c, Hits: c.Students.Count(s => codeSet.Contains(s.StudentCode))))
                .Where(x => x.Hits > 0)
                .OrderByDescending(x => x.Hits)
                .FirstOrDefault();

            if (byStudentOverlap.Class is not null)
                return byStudentOverlap.Class;
        }

        var clean = NormalizeClassName(string.IsNullOrWhiteSpace(classLabelOrCode) ? fallbackName : classLabelOrCode);
        var cleanIdentity = NormalizeClassIdentity(clean);
        var cleanAcronym = BuildClassAcronym(clean);

        // 2. Ghép theo Tên lớp, Mã lớp hoặc Chữ viết tắt tiếng Việt ("Trung cấp Tin học ứng dụng A khóa 28" <-> "TCTHUDAK28")
        var found = ws.Classes.FirstOrDefault(c =>
            NormalizeClassIdentity(c.Name) == cleanIdentity ||
            (!string.IsNullOrWhiteSpace(c.ClassCode) && NormalizeClassIdentity(c.ClassCode) == cleanIdentity) ||
            (!string.IsNullOrWhiteSpace(cleanAcronym) &&
                (BuildClassAcronym(c.Name).Equals(cleanAcronym, StringComparison.OrdinalIgnoreCase) ||
                 NormalizeClassIdentity(c.ClassCode).Equals(cleanAcronym, StringComparison.OrdinalIgnoreCase))));

        if (found is not null)
            return found;

        var created = new SchoolClass
        {
            Name = clean,
            ClassCode = clean.Contains(' ') ? cleanAcronym : clean
        };
        InferMajorFromClassName(created, cohortYearMap);
        ws.Classes.Add(created);
        return created;
    }

    private static void InferMajorFromClassName(SchoolClass sc, IDictionary<string, string>? cohortYearMap = null)
    {
        var n = sc.Name;
        if (n.Contains("Tin học ứng dụng", StringComparison.OrdinalIgnoreCase))
            sc.MajorName = "Tin học ứng dụng";
        else if (n.Contains("chế biến món ăn", StringComparison.OrdinalIgnoreCase))
            sc.MajorName = "Kỹ thuật chế biến món ăn";
        else if (n.Contains("Điện công nghiệp", StringComparison.OrdinalIgnoreCase))
            sc.MajorName = "Điện công nghiệp và dân dụng";
        else if (n.Contains("Kế toán", StringComparison.OrdinalIgnoreCase))
            sc.MajorName = "Kế toán doanh nghiệp";

        var detectedCohort = CohortCatalogHelper.ExtractCohortLabel(sc.Name);
        if (string.IsNullOrWhiteSpace(detectedCohort))
            detectedCohort = CohortCatalogHelper.ExtractCohortLabel(sc.ClassCode);

        if (!string.IsNullOrWhiteSpace(detectedCohort))
        {
            sc.CohortLabel = detectedCohort;
            sc.AcademicYears = CohortCatalogHelper.ResolveAcademicYearsForCohort(detectedCohort, cohortYearMap);
        }
    }

    public static string BuildClassAcronym(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return string.Empty;
        if (!name.Contains(' ')) return NormalizeClassIdentity(name).ToUpperInvariant();

        var unaccented = RemoveVietnameseDiacritics(name);
        // Chuẩn hóa "khoa 28" -> "K28"
        var words = unaccented.Split(new[] { ' ', '-', '_', ',', '(', ')' }, StringSplitOptions.RemoveEmptyEntries);
        var sb = new StringBuilder();
        for (int i = 0; i < words.Length; i++)
        {
            var w = words[i];
            if (w.Equals("khoa", StringComparison.OrdinalIgnoreCase) && i + 1 < words.Length && words[i + 1].All(char.IsDigit))
            {
                sb.Append('K').Append(words[i + 1]);
                i++;
            }
            else if (w.Length <= 3 && w.Any(char.IsDigit))
            {
                sb.Append(w.ToUpperInvariant());
            }
            else
            {
                sb.Append(char.ToUpperInvariant(w[0]));
            }
        }
        return sb.ToString();
    }

    private static string RemoveVietnameseDiacritics(string text)
    {
        var normalized = text.Replace('đ', 'd').Replace('Đ', 'D').Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        foreach (var ch in normalized)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
                sb.Append(ch);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    private static (string Name, string Code, double? Credits, bool? ExcludeFromSummary) ResolveSubjectMetadata(
        CohortWorkspace workspace,
        string rawName,
        string rawCode,
        SubjectImportOverride? ov)
    {
        var baseName = !string.IsNullOrWhiteSpace(ov?.SubjectName) && !ov.SubjectName.StartsWith("(")
            ? ov.SubjectName.Trim()
            : rawName;
        var baseCode = !string.IsNullOrWhiteSpace(ov?.SubjectCode)
            ? ov.SubjectCode.Trim()
            : rawCode;

        var catalogHit = SubjectCatalogService.MatchFromCatalog(workspace.SubjectCatalog, baseName, baseCode);

        string resolvedName = !string.IsNullOrWhiteSpace(ov?.SubjectName) && !ov.SubjectName.StartsWith("(")
            ? ov.SubjectName.Trim()
            : (catalogHit?.Name ?? rawName);

        string resolvedCode = !string.IsNullOrWhiteSpace(ov?.SubjectCode)
            ? ov.SubjectCode.Trim()
            : (!string.IsNullOrWhiteSpace(rawCode) ? rawCode : (catalogHit?.SubjectCode ?? string.Empty));

        double? resolvedCredits = ov?.Credits is > 0
            ? ov.Credits
            : (catalogHit?.Credits > 0 ? catalogHit.Credits : null);

        bool? resolvedExclude = ov?.ExcludeFromSummary ?? (catalogHit is not null ? catalogHit.ExcludeFromSummary : null);
        return (resolvedName, resolvedCode, resolvedCredits, resolvedExclude);
    }

    private static SubjectModule GetOrCreateSubject(
        SchoolClass schoolClass,
        string subjectName,
        string subjectCode,
        string semester,
        string academicYear,
        out bool isNew,
        double? credits = null,
        bool? excludeFromSummary = null)
    {
        // Dọn bỏ môn mặc định rỗng ("Môn học mới 1") chưa có bất kỳ điểm nào để không làm rác danh sách môn
        schoolClass.Subjects.RemoveAll(s =>
            s.Name.StartsWith("Môn học mới", StringComparison.OrdinalIgnoreCase) &&
            s.Grades.All(g => !g.HasComponentMarks && !g.TestAverage.HasValue && !g.Exam1.HasValue && !g.Summary1.HasValue));

        var clean = subjectName.Trim();
        var normSem = SemesterCatalog.NormalizeSemester(semester);

        // Khớp cả Tên/Mã môn VÀ Học kỳ để các môn ở Học kỳ khác nhau luôn tách biệt rõ ràng
        var found = schoolClass.Subjects.FirstOrDefault(s =>
            SemesterCatalog.AreSameSemester(s.Semester, normSem) &&
            (s.Name.Equals(clean, StringComparison.OrdinalIgnoreCase) ||
             (!string.IsNullOrWhiteSpace(subjectCode) && s.SubjectCode.Equals(subjectCode, StringComparison.OrdinalIgnoreCase))));
        if (found is not null)
        {
            if (!string.IsNullOrWhiteSpace(subjectCode) && string.IsNullOrWhiteSpace(found.SubjectCode))
                found.SubjectCode = subjectCode;
            if (credits is > 0)
                found.Credits = credits.Value;
            if (excludeFromSummary.HasValue)
                found.ExcludeFromSummary = excludeFromSummary.Value;
            isNew = false;
            return found;
        }

        isNew = true;
        var mode = SubjectExamMode.Standard;
        if (clean.Contains("Thực tập", StringComparison.OrdinalIgnoreCase) || clean.Contains("TT tham quan", StringComparison.OrdinalIgnoreCase))
            mode = SubjectExamMode.Internship;
        else if (clean.Contains("Vấn đáp", StringComparison.OrdinalIgnoreCase))
            mode = SubjectExamMode.OralOrPractical;

        var sub = new SubjectModule
        {
            Name = clean,
            SubjectCode = subjectCode,
            Semester = normSem,
            AcademicYear = string.IsNullOrWhiteSpace(academicYear) ? "2025 - 2026" : academicYear,
            Credits = credits is > 0 ? credits.Value : 3,
            ExcludeFromSummary = excludeFromSummary ?? false,
            ExamMode = mode
        };
        schoolClass.Subjects.Add(sub);
        return sub;
    }

    private static StudentProfile UpsertStudentBasic(SchoolClass schoolClass, string code, string firstName, string lastName, ImportSummaryResult summary)
    {
        var cleanCode = code.Trim();
        var existing = schoolClass.Students.FirstOrDefault(s => s.StudentCode.Equals(cleanCode, StringComparison.OrdinalIgnoreCase));
        if (existing is not null)
        {
            if (string.IsNullOrWhiteSpace(existing.FirstName) && !string.IsNullOrWhiteSpace(firstName))
                existing.FirstName = firstName.Trim();
            if (string.IsNullOrWhiteSpace(existing.LastName) && !string.IsNullOrWhiteSpace(lastName))
                existing.LastName = lastName.Trim();
            return existing;
        }

        var st = new StudentProfile
        {
            StudentCode = cleanCode,
            FirstName = firstName.Trim(),
            LastName = lastName.Trim(),
            ClassName = schoolClass.Name
        };
        schoolClass.Students.Add(st);
        summary.ImportedStudents++;
        return st;
    }

    private static StudentSubjectGrade GetOrCreateGrade(SubjectModule subject, string studentCode)
    {
        var g = subject.Grades.FirstOrDefault(x => x.StudentCode.Equals(studentCode, StringComparison.OrdinalIgnoreCase));
        if (g is not null) return g;
        g = new StudentSubjectGrade { StudentCode = studentCode };
        subject.Grades.Add(g);
        return g;
    }

    private static string NormalizeClassName(string raw)
    {
        var s = raw.Trim().Trim(':', '-', ' ');
        return string.IsNullOrWhiteSpace(s) ? "Lớp chưa đặt tên" : s;
    }

    private static string NormalizeClassIdentity(string? name)
        => string.IsNullOrWhiteSpace(name)
            ? string.Empty
            : new string(RemoveVietnameseDiacritics(name).ToLowerInvariant().Where(char.IsLetterOrDigit).ToArray());

    private static string InferClassFromStudentCode(string code, string fallback)
    {
        if (code.Length >= 8)
            return $"Lớp {code[..8]}";
        return fallback;
    }

    private static int FindRowIndex(List<List<string>> rows, Func<List<string>, bool> predicate)
    {
        for (int i = 0; i < Math.Min(rows.Count, 30); i++)
        {
            if (predicate(rows[i])) return i;
        }
        return -1;
    }

    private static string FindBannerLine(List<List<string>> rows, int maxRow, string containsToken)
    {
        for (int i = 0; i <= Math.Min(maxRow, rows.Count - 1); i++)
        {
            foreach (var cell in rows[i])
            {
                if (cell.Contains(containsToken, StringComparison.OrdinalIgnoreCase))
                    return cell.Trim();
            }
        }
        return string.Empty;
    }

    private static string? ExtractPrefixedValue(List<List<string>> rows, int maxRow, string prefix)
    {
        for (int i = 0; i <= Math.Min(maxRow, rows.Count - 1); i++)
        {
            foreach (var cell in rows[i])
            {
                if (cell.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    var val = cell[prefix.Length..].Trim();
                    if (!string.IsNullOrWhiteSpace(val))
                        return val;
                }
            }
        }
        return null;
    }

    private static Dictionary<string, int> BuildColumnIndexMap(List<string> headerRow)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < headerRow.Count; i++)
        {
            var key = headerRow[i].Trim();
            if (!string.IsNullOrWhiteSpace(key) && !map.ContainsKey(key))
                map[key] = i;
        }
        return map;
    }

    private static string GetCell(List<string> row, Dictionary<string, int> map, string key)
        => map.TryGetValue(key, out var idx) && idx >= 0 && idx < row.Count ? row[idx].Trim() : string.Empty;

    private static string GetCellAny(List<string> row, Dictionary<string, int> map, params string[] keys)
    {
        foreach (var k in keys)
        {
            if (map.TryGetValue(k, out var idx) && idx >= 0 && idx < row.Count && !string.IsNullOrWhiteSpace(row[idx]))
                return row[idx].Trim();
        }
        return string.Empty;
    }

    private static string GetCellAt(List<string> row, int index)
        => index >= 0 && index < row.Count ? row[index].Trim() : string.Empty;

    private static double? ParseNullableDouble(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var clean = raw.Trim().Replace(',', '.');
        if (double.TryParse(clean, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
            return d;
        return null;
    }

    private static bool ParseCheckbox(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return false;
        var s = raw.Trim();
        return s.Equals("Checked", StringComparison.OrdinalIgnoreCase)
               || s.Equals("true", StringComparison.OrdinalIgnoreCase)
               || s.Equals("x", StringComparison.OrdinalIgnoreCase)
               || s == "1";
    }

    private static void SetIfNotEmpty(Action<string> setter, string val)
    {
        if (!string.IsNullOrWhiteSpace(val))
            setter(val.Trim());
    }
}

public enum MultiSubjectSheetLayout
{
    Standard30ColGradeList = 0, // Mẫu chuẩn Danh sách điểm 30 cột (BẢNG ĐIỂM MÔN ...)
    OfficialFinalSummary = 1,   // Biểu mẫu Điểm tổng kết môn học / mô đun
    ExamEligibilitySheet = 2,   // Biểu mẫu Xét điều kiện dự thi kết thúc MH/MĐ
    ExamAttendanceSheet = 3,    // Biểu mẫu Danh sách học sinh dự thi
    UserCustomTemplate = 4      // Mẫu Excel tùy biến của người dùng
}
