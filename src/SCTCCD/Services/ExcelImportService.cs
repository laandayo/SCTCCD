using System.Data;
using System.Globalization;
using System.IO;
using System.Text;
using ClosedXML.Excel;
using ExcelDataReader;
using SCTCCD.Models;

namespace SCTCCD.Services;

public sealed class ImportSummaryResult
{
    public int ImportedStudents { get; set; }
    public int UpdatedStudents { get; set; }
    public int ImportedSubjects { get; set; }
    public int ImportedGradeRecords { get; set; }
    public List<string> Messages { get; } = [];
}

public sealed class ExcelImportService
{
    static ExcelImportService()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public ImportSummaryResult ImportFiles(CohortWorkspace workspace, IEnumerable<string> filePaths, string? targetSemester = null)
    {
        var result = new ImportSummaryResult();
        foreach (var path in filePaths)
        {
            if (!File.Exists(path))
            {
                result.Messages.Add($"Không tìm thấy tệp: {path}");
                continue;
            }

            var sheets = ReadAllSheetsAsGrid(path);
            foreach (var (sheetName, rows) in sheets)
            {
                ImportGrid(workspace, rows, Path.GetFileNameWithoutExtension(path), sheetName, result, targetSemester);
            }
        }
        return result;
    }

    public ImportSummaryResult ImportCsvText(CohortWorkspace workspace, string csvContent, string sourceLabel = "CSV", string? targetSemester = null)
    {
        var result = new ImportSummaryResult();
        var rows = ParseCsvLines(csvContent);
        ImportGrid(workspace, rows, sourceLabel, sourceLabel, result, targetSemester);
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
        ImportSummaryResult summary,
        string? targetSemester)
    {
        if (rows.Count < 2) return;

        // 1. Kiểm tra xem có phải File 1 (BẢNG ĐIỂM CHI TIẾT MÔN HỌC - có dòng StudentCode, Mark11...) không
        int machineRowIdx = FindRowIndex(rows, r => r.Any(c => c.Equals("StudentCode", StringComparison.OrdinalIgnoreCase)) &&
                                                    r.Any(c => c.Equals("Mark11", StringComparison.OrdinalIgnoreCase)));
        if (machineRowIdx >= 0)
        {
            ImportFile1GradeSheet(workspace, rows, machineRowIdx, fileName, summary, targetSemester);
            return;
        }

        // Kiểm tra File 1 không có dòng tiếng Anh nhưng có "BẢNG ĐIỂM CHI TIẾT MÔN HỌC" + "HỆ SỐ 1" + "TBKT"
        if (FindRowIndex(rows, r => r.Any(c => c.Contains("BẢNG ĐIỂM CHI TIẾT MÔN HỌC", StringComparison.OrdinalIgnoreCase))) >= 0)
        {
            int vnHeaderIdx = FindRowIndex(rows, r => r.Any(c => c.Contains("MÃ SỐ", StringComparison.OrdinalIgnoreCase)) &&
                                                      r.Any(c => c.Contains("TBKT", StringComparison.OrdinalIgnoreCase)));
            if (vnHeaderIdx >= 0)
            {
                ImportFile1VietnameseHeader(workspace, rows, vnHeaderIdx, fileName, summary, targetSemester);
                return;
            }
        }

        // 2. Kiểm tra File 3 (HỒ SƠ SINH VIÊN: có Mã SV, Họ đệm, Tên, Hộ khẩu thường trú, Trạng thái / Tên mẹ / Lớp học)
        int file3HeaderIdx = FindRowIndex(rows, r =>
            r.Any(c => c.Equals("Mã SV", StringComparison.OrdinalIgnoreCase) || c.Contains("Mã số HS", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Equals("Họ đệm", StringComparison.OrdinalIgnoreCase)) &&
            r.Any(c => c.Contains("Hộ khẩu", StringComparison.OrdinalIgnoreCase)));

        if (file3HeaderIdx >= 0)
        {
            ImportFile3StudentProfiles(workspace, rows, file3HeaderIdx, fileName, sheetName, summary);
            return;
        }

        // 3. Kiểm tra Bảng tổng hợp kết quả học tập nhiều môn (File 2: BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN)
        if (FindRowIndex(rows, r => r.Any(c => c.Contains("BẢNG TỔNG HỢP KẾT QUẢ HỌC TẬP", StringComparison.OrdinalIgnoreCase))) >= 0)
        {
            ImportSemesterSynthesisSheet(workspace, rows, sheetName, summary);
            return;
        }
    }

    private static void ImportFile1GradeSheet(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackName,
        ImportSummaryResult summary,
        string? targetSemester)
    {
        string className = ExtractPrefixedValue(rows, headerIdx, "Lớp:") ?? fallbackName;
        string subjectName = ExtractPrefixedValue(rows, headerIdx, "Môn học/mô đun:")
                             ?? ExtractPrefixedValue(rows, headerIdx, "Tên MH/MĐ:")
                             ?? fallbackName;

        var schoolClass = GetOrCreateClass(workspace, className);
        var semester = string.IsNullOrWhiteSpace(targetSemester) ? "Học kỳ I (Năm thứ nhất)" : targetSemester;
        var subject = GetOrCreateSubject(schoolClass, subjectName, semester, out bool isNewSub);
        if (isNewSub) summary.ImportedSubjects++;

        var colMap = BuildColumnIndexMap(rows[headerIdx]);

        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCell(row, colMap, "StudentCode");
            var firstName = GetCell(row, colMap, "StudentFirstName");
            var lastName = GetCell(row, colMap, "StudentLastName");

            if (string.IsNullOrWhiteSpace(code) || code.Contains("TRƯỞNG KHOA", StringComparison.OrdinalIgnoreCase))
                continue;

            var student = UpsertStudentBasic(schoolClass, code, firstName, lastName, summary);
            var grade = GetOrCreateGrade(subject, student.StudentCode);

            grade.Mark11 = ParseNullableDouble(GetCell(row, colMap, "Mark11"));
            grade.Mark12 = ParseNullableDouble(GetCell(row, colMap, "Mark12"));
            grade.Mark13 = ParseNullableDouble(GetCell(row, colMap, "Mark13"));

            grade.Mark21 = ParseNullableDouble(GetCell(row, colMap, "Mark21"));
            grade.Mark22 = ParseNullableDouble(GetCell(row, colMap, "Mark22"));
            grade.Mark23 = ParseNullableDouble(GetCell(row, colMap, "Mark23"));
            grade.Mark24 = ParseNullableDouble(GetCell(row, colMap, "Mark24"));
            grade.Mark25 = ParseNullableDouble(GetCell(row, colMap, "Mark25"));
            grade.Mark26 = ParseNullableDouble(GetCell(row, colMap, "Mark26"));
            grade.Mark27 = ParseNullableDouble(GetCell(row, colMap, "Mark27"));
            grade.Mark28 = ParseNullableDouble(GetCell(row, colMap, "Mark28"));
            grade.Mark29 = ParseNullableDouble(GetCell(row, colMap, "Mark29"));
            grade.Mark210 = ParseNullableDouble(GetCell(row, colMap, "Mark210"));
            grade.Mark211 = ParseNullableDouble(GetCell(row, colMap, "Mark211"));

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

        summary.Messages.Add($"Đã nạp bảng điểm môn '{subject.Name}' cho lớp '{schoolClass.Name}' ({subject.Grades.Count} HS).");
    }

    private static void ImportFile1VietnameseHeader(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fallbackName,
        ImportSummaryResult summary,
        string? targetSemester)
    {
        string className = ExtractPrefixedValue(rows, headerIdx, "Lớp:") ?? fallbackName;
        string subjectName = ExtractPrefixedValue(rows, headerIdx, "Môn học/mô đun:") ?? fallbackName;
        var schoolClass = GetOrCreateClass(workspace, className);
        var semester = string.IsNullOrWhiteSpace(targetSemester) ? "Học kỳ I (Năm thứ nhất)" : targetSemester;
        var subject = GetOrCreateSubject(schoolClass, subjectName, semester, out bool isNewSub);
        if (isNewSub) summary.ImportedSubjects++;

        int startRow = headerIdx + 1;
        while (startRow < rows.Count && !int.TryParse(GetCellAt(rows[startRow], 0), out _))
            startRow++;

        for (int r = startRow; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCellAt(row, 1);
            if (string.IsNullOrWhiteSpace(code)) continue;

            var student = UpsertStudentBasic(schoolClass, code, GetCellAt(row, 2), GetCellAt(row, 3), summary);
            var grade = GetOrCreateGrade(subject, student.StudentCode);

            grade.Mark11 = ParseNullableDouble(GetCellAt(row, 4));
            grade.Mark12 = ParseNullableDouble(GetCellAt(row, 5));
            grade.Mark13 = ParseNullableDouble(GetCellAt(row, 6));
            grade.Mark21 = ParseNullableDouble(GetCellAt(row, 7));
            grade.Mark22 = ParseNullableDouble(GetCellAt(row, 8));
            grade.Mark23 = ParseNullableDouble(GetCellAt(row, 9));
            grade.Mark24 = ParseNullableDouble(GetCellAt(row, 10));
            grade.Mark25 = ParseNullableDouble(GetCellAt(row, 11));
            grade.Mark26 = ParseNullableDouble(GetCellAt(row, 12));
            grade.Mark27 = ParseNullableDouble(GetCellAt(row, 13));
            grade.Mark28 = ParseNullableDouble(GetCellAt(row, 14));
            grade.Mark29 = ParseNullableDouble(GetCellAt(row, 15));
            grade.Mark210 = ParseNullableDouble(GetCellAt(row, 16));
            grade.Mark211 = ParseNullableDouble(GetCellAt(row, 17));
            grade.TestAverage = ParseNullableDouble(GetCellAt(row, 18));
            grade.Exam1 = ParseNullableDouble(GetCellAt(row, 19));
            grade.Exam2 = ParseNullableDouble(GetCellAt(row, 20));
            grade.Summary1 = ParseNullableDouble(GetCellAt(row, 21));
            grade.Summary2 = ParseNullableDouble(GetCellAt(row, 22));
            grade.Note = GetCellAt(row, 23);

            GradeCalculator.RecalculateGrade(grade, subject, student);
            summary.ImportedGradeRecords++;
        }

        summary.Messages.Add($"Đã nạp bảng điểm môn '{subject.Name}' cho lớp '{schoolClass.Name}'.");
    }

    private static void ImportFile3StudentProfiles(
        CohortWorkspace workspace,
        List<List<string>> rows,
        int headerIdx,
        string fileName,
        string sheetName,
        ImportSummaryResult summary)
    {
        string? headerClassName = ExtractPrefixedValue(rows, headerIdx, "LỚP:")
                                  ?? ExtractPrefixedValue(rows, headerIdx, "Lớp:");
        var colMap = BuildColumnIndexMap(rows[headerIdx]);
        int countBefore = summary.ImportedStudents + summary.UpdatedStudents;

        for (int r = headerIdx + 1; r < rows.Count; r++)
        {
            var row = rows[r];
            var code = GetCellAny(row, colMap, "Mã SV", "Mã số HS, SV", "Mã số HS,SV");
            if (string.IsNullOrWhiteSpace(code) || code.StartsWith("Cộng:", StringComparison.OrdinalIgnoreCase))
                continue;

            var firstName = GetCellAny(row, colMap, "Họ đệm");
            var lastName = GetCellAny(row, colMap, "Tên");
            if (string.IsNullOrWhiteSpace(firstName) && string.IsNullOrWhiteSpace(lastName))
                continue;

            var rowClassName = GetCellAny(row, colMap, "Lớp học", "Mã lớp");
            var resolvedClass = !string.IsNullOrWhiteSpace(rowClassName)
                ? rowClassName
                : (!string.IsNullOrWhiteSpace(headerClassName) ? headerClassName : InferClassFromStudentCode(code, fileName));

            var schoolClass = GetOrCreateClass(workspace, resolvedClass);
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
        summary.Messages.Add($"Đã thu thập {processed} hồ sơ học sinh từ '{sheetName}'.");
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

        var schoolClass = GetOrCreateClass(workspace, className);
        var headerRow = rows[headerIdx];
        var creditRow = headerIdx > 0 ? rows[headerIdx - 1] : [];

        // Các môn học bắt đầu từ cột 6 cho tới trước cột "TBC học tập" (mỗi môn rộng 5 cột: KT, Thi L1, Thi L2, Đ.MH L1, Đ.MH L2)
        int tbcCol = headerRow.FindIndex(c => c.Contains("TBC học tập", StringComparison.OrdinalIgnoreCase));
        if (tbcCol < 0) tbcCol = headerRow.Count;

        var subjectCols = new List<(int StartCol, SubjectModule Subject)>();
        for (int c = 6; c < tbcCol; c++)
        {
            var subName = headerRow[c].Trim();
            if (string.IsNullOrWhiteSpace(subName)) continue;

            var sub = GetOrCreateSubject(schoolClass, subName, semester, out bool isNewSub);
            if (isNewSub) summary.ImportedSubjects++;

            // Tìm số tín chỉ ở dòng ngay trên (thường nằm ở cột c..c+4)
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

        int dataStart = headerIdx + 3; // bỏ qua 2 dòng phụ KT/Thi & L1/L2
        for (int r = dataStart; r < rows.Count; r++)
        {
            var row = rows[r];
            if (!int.TryParse(GetCellAt(row, 0), out _)) continue;
            var code = GetCellAt(row, 1);
            if (string.IsNullOrWhiteSpace(code)) continue;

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

    public static void ExportFile1CompatibleExcel(SchoolClass schoolClass, SubjectModule subject, string outputPath, string departmentHead = "", string teacherName = "")
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("BangDiemChiTiet");
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        ws.Cell(1, 1).Value = "BẢNG ĐIỂM CHI TIẾT MÔN HỌC";
        ws.Cell(1, 1).Style.Font.Bold = true;
        ws.Cell(1, 1).Style.Font.FontSize = 14;
        ws.Range(1, 1, 1, 24).Merge().Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        ws.Cell(2, 1).Value = $"Lớp: {schoolClass.Name}";
        ws.Cell(2, 1).Style.Font.Bold = true;
        ws.Cell(3, 1).Value = $"Môn học/mô đun: {subject.Name}";
        ws.Cell(3, 1).Style.Font.Bold = true;

        ws.Cell(4, 1).Value = "TT";
        ws.Cell(4, 2).Value = "MÃ SỐ";
        ws.Cell(4, 3).Value = "HỌ ĐỆM";
        ws.Cell(4, 4).Value = "TÊN";
        ws.Cell(4, 5).Value = "HỆ SỐ 1";
        ws.Range(4, 5, 4, 7).Merge();
        ws.Cell(4, 8).Value = "HỆ SỐ 2";
        ws.Range(4, 8, 4, 18).Merge();
        ws.Cell(4, 19).Value = "TBKT";
        ws.Cell(4, 20).Value = "ĐIỂM THI";
        ws.Range(4, 20, 4, 21).Merge();
        ws.Cell(4, 22).Value = "TKM";
        ws.Range(4, 22, 4, 23).Merge();
        ws.Cell(4, 24).Value = "GHI CHÚ";

        for (int i = 1; i <= 14; i++) ws.Cell(5, 3 + i + 1).Value = i;
        ws.Cell(5, 20).Value = "L1";
        ws.Cell(5, 21).Value = "L2";
        ws.Cell(5, 22).Value = "L1";
        ws.Cell(5, 23).Value = "L2";

        string[] machineCols =
        [
            "TT","StudentCode","StudentFirstName","StudentLastName",
            "Mark11","Mark12","Mark13",
            "Mark21","Mark22","Mark23","Mark24","Mark25","Mark26","Mark27","Mark28","Mark29","Mark210","Mark211",
            "TestAverage","Exam1","Exam2","Summary1","Summary2","Description"
        ];
        for (int c = 0; c < machineCols.Length; c++)
        {
            ws.Cell(6, c + 1).Value = machineCols[c];
            ws.Cell(6, c + 1).Style.Font.FontSize = 9;
            ws.Cell(6, c + 1).Style.Font.FontColor = XLColor.FromHtml("#64748B");
        }

        ws.Range(4, 1, 6, 24).Style.Font.Bold = true;
        ws.Range(4, 1, 6, 24).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(4, 1, 6, 24).Style.Fill.BackgroundColor = XLColor.FromHtml("#F1F5F9");

        int rowIdx = 7;
        int tt = 1;
        foreach (var st in schoolClass.Students)
        {
            var g = subject.Grades.FirstOrDefault(x => x.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase))
                    ?? new StudentSubjectGrade { StudentCode = st.StudentCode };
            ws.Cell(rowIdx, 1).Value = tt++;
            ws.Cell(rowIdx, 2).Value = st.StudentCode;
            ws.Cell(rowIdx, 3).Value = st.FirstName;
            ws.Cell(rowIdx, 4).Value = st.LastName;

            SetNum(ws.Cell(rowIdx, 5), g.Mark11);
            SetNum(ws.Cell(rowIdx, 6), g.Mark12);
            SetNum(ws.Cell(rowIdx, 7), g.Mark13);
            SetNum(ws.Cell(rowIdx, 8), g.Mark21);
            SetNum(ws.Cell(rowIdx, 9), g.Mark22);
            SetNum(ws.Cell(rowIdx, 10), g.Mark23);
            SetNum(ws.Cell(rowIdx, 11), g.Mark24);
            SetNum(ws.Cell(rowIdx, 12), g.Mark25);
            SetNum(ws.Cell(rowIdx, 13), g.Mark26);
            SetNum(ws.Cell(rowIdx, 14), g.Mark27);
            SetNum(ws.Cell(rowIdx, 15), g.Mark28);
            SetNum(ws.Cell(rowIdx, 16), g.Mark29);
            SetNum(ws.Cell(rowIdx, 17), g.Mark210);
            SetNum(ws.Cell(rowIdx, 18), g.Mark211);
            SetNum(ws.Cell(rowIdx, 19), g.TestAverage);
            SetNum(ws.Cell(rowIdx, 20), g.Exam1);
            SetNum(ws.Cell(rowIdx, 21), g.Exam2);
            SetNum(ws.Cell(rowIdx, 22), g.Summary1);
            SetNum(ws.Cell(rowIdx, 23), g.Summary2);
            ws.Cell(rowIdx, 24).Value = g.Note;
            rowIdx++;
        }

        var tableRange = ws.Range(4, 1, Math.Max(6, rowIdx - 1), 24);
        tableRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tableRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        rowIdx += 1;
        ws.Cell(rowIdx, 3).Value = "TRƯỞNG KHOA";
        ws.Cell(rowIdx, 3).Style.Font.Bold = true;
        ws.Cell(rowIdx, 19).Value = "GIẢNG VIÊN GIẢNG DẠY";
        ws.Cell(rowIdx, 19).Style.Font.Bold = true;
        ws.Cell(rowIdx + 1, 3).Value = "(Ký, ghi rõ họ tên)";
        ws.Cell(rowIdx + 1, 19).Value = "(Ký, ghi rõ họ tên)";
        if (!string.IsNullOrWhiteSpace(departmentHead))
            ws.Cell(rowIdx + 5, 3).Value = departmentHead;
        if (!string.IsNullOrWhiteSpace(teacherName))
            ws.Cell(rowIdx + 5, 19).Value = teacherName;

        ws.Columns().AdjustToContents();
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Landscape;
        ws.PageSetup.FitToPages(1, 0);
        wb.SaveAs(outputPath);
    }

    public static void ExportFile3CompatibleExcel(SchoolClass schoolClass, string outputPath)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add("HoSoSinhVien");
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
        wb.SaveAs(outputPath);
    }

    private static string BoolChk(bool val) => val ? "Checked" : "Unchecked";

    private static void SetNum(IXLCell cell, double? val)
    {
        if (val.HasValue)
            cell.Value = val.Value;
    }

    private static SchoolClass GetOrCreateClass(CohortWorkspace ws, string className)
    {
        var clean = NormalizeClassName(className);
        var found = ws.Classes.FirstOrDefault(c =>
            NormalizeClassIdentity(c.Name) == NormalizeClassIdentity(clean) ||
            (!string.IsNullOrWhiteSpace(c.ClassCode) && clean.Contains(c.ClassCode, StringComparison.OrdinalIgnoreCase)));

        if (found is not null)
            return found;

        var created = new SchoolClass
        {
            Name = clean,
            ClassCode = ExtractShortClassCode(clean)
        };
        if (clean.Contains("khóa 28", StringComparison.OrdinalIgnoreCase))
        {
            created.CohortLabel = "Khóa 28";
            created.AcademicYears = "2024 - 2026";
        }
        else if (clean.Contains("khóa 29", StringComparison.OrdinalIgnoreCase))
        {
            created.CohortLabel = "Khóa 29";
            created.AcademicYears = "2025 - 2027";
        }
        ws.Classes.Add(created);
        return created;
    }

    private static SubjectModule GetOrCreateSubject(SchoolClass schoolClass, string subjectName, string semester, out bool isNew)
    {
        var clean = subjectName.Trim();
        var found = schoolClass.Subjects.FirstOrDefault(s =>
            s.Name.Equals(clean, StringComparison.OrdinalIgnoreCase));
        if (found is not null)
        {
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
            Semester = semester,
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

    private static string NormalizeClassIdentity(string name)
        => new string(name.ToLowerInvariant().Where(char.IsLetterOrDigit).ToArray());

    private static string ExtractShortClassCode(string name)
    {
        if (name.Contains("khóa 28", StringComparison.OrdinalIgnoreCase) && name.Contains(" A ", StringComparison.OrdinalIgnoreCase))
            return "TC10K28A";
        if (name.Contains("khóa 29", StringComparison.OrdinalIgnoreCase) && name.Contains(" B", StringComparison.OrdinalIgnoreCase))
            return "TC10K29B";
        return string.Empty;
    }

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
