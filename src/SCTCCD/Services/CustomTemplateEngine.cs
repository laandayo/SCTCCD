using System.Data;
using System.IO;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed class CustomTemplateEngine
{
    public static CustomTemplateDefinition CreateFromExcelFile(string excelFilePath, string? customName = null)
    {
        byte[] bytes;
        var ext = Path.GetExtension(excelFilePath).ToLowerInvariant();

        if (ext == ".xlsx")
        {
            bytes = File.ReadAllBytes(excelFilePath);
        }
        else
        {
            // Nếu người dùng nạp file .xls hoặc .csv làm mẫu, tự chuyển đổi sang .xlsx chuẩn trong bộ nhớ!
            var grids = ExcelImportService.ReadAllSheetsAsGrid(excelFilePath);
            using var wb = new XLWorkbook();
            foreach (var (sName, rows) in grids)
            {
                var safeName = string.IsNullOrWhiteSpace(sName) ? "MauBieu" : sName[..Math.Min(31, sName.Length)];
                var ws = wb.Worksheets.Add(safeName);
                ws.Style.Font.FontName = "Times New Roman";
                ws.Style.Font.FontSize = 11;
                for (int r = 0; r < rows.Count; r++)
                {
                    for (int c = 0; c < rows[r].Count; c++)
                    {
                        ws.Cell(r + 1, c + 1).Value = rows[r][c];
                    }
                }
                ws.Columns().AdjustToContents();
            }
            using var ms = new MemoryStream();
            wb.SaveAs(ms);
            bytes = ms.ToArray();
        }

        using var checkStream = new MemoryStream(bytes);
        using var checkWb = new XLWorkbook(checkStream);
        var firstSheet = checkWb.Worksheets.First();

        // Tự động gợi ý dòng bắt đầu dữ liệu & ánh xạ cột thông minh từ tiêu đề cột trong mẫu!
        var (detectedDataRow, existingCount, autoCols) = AutoDetectStructure(firstSheet);

        return new CustomTemplateDefinition
        {
            Name = string.IsNullOrWhiteSpace(customName) ? Path.GetFileNameWithoutExtension(excelFilePath) : customName,
            SourceExcelFileName = Path.GetFileName(excelFilePath),
            TemplateFileBase64 = Convert.ToBase64String(bytes),
            TargetSheetName = firstSheet.Name,
            DataStartRow = detectedDataRow,
            ExistingSampleRowCount = existingCount,
            InsertRowsPreservingFooter = true,
            ColumnMappings = autoCols
        };
    }

    public static List<string> GetTemplateSheetNames(CustomTemplateDefinition template)
    {
        if (string.IsNullOrWhiteSpace(template.TemplateFileBase64)) return [];
        var bytes = Convert.FromBase64String(template.TemplateFileBase64);
        using var ms = new MemoryStream(bytes);
        using var wb = new XLWorkbook(ms);
        return wb.Worksheets.Select(w => w.Name).ToList();
    }

    public static DataTable InspectRawTemplateGrid(CustomTemplateDefinition template, int maxRows = 25, int maxCols = 18)
    {
        var dt = new DataTable();
        dt.Columns.Add("Dòng", typeof(string));
        for (int c = 1; c <= maxCols; c++)
        {
            dt.Columns.Add(XLHelper.GetColumnLetterFromNumber(c), typeof(string));
        }

        if (string.IsNullOrWhiteSpace(template.TemplateFileBase64))
            return dt;

        var bytes = Convert.FromBase64String(template.TemplateFileBase64);
        using var ms = new MemoryStream(bytes);
        using var wb = new XLWorkbook(ms);
        var ws = FindTargetSheet(wb, template.TargetSheetName);

        int lastRow = Math.Min(maxRows, Math.Max(15, ws.LastRowUsed()?.RowNumber() ?? 15));
        for (int r = 1; r <= lastRow; r++)
        {
            var dr = dt.NewRow();
            dr[0] = $"Dòng {r}";
            for (int c = 1; c <= maxCols; c++)
            {
                dr[c] = ws.Cell(r, c).GetFormattedString();
            }
            dt.Rows.Add(dr);
        }
        return dt;
    }

    public static DataTable GeneratePopulatedPreviewTable(
        CustomTemplateDefinition template,
        SchoolClass schoolClass,
        SubjectModule? subject,
        string? semester,
        AppSettings settings)
    {
        var dt = new DataTable();
        var activeMappings = template.ColumnMappings
            .Where(m => !string.IsNullOrWhiteSpace(m.ColumnLetter))
            .OrderBy(m => XLHelper.GetColumnNumberFromLetter(m.ColumnLetter.Trim().ToUpperInvariant()))
            .ToList();

        if (activeMappings.Count == 0)
        {
            dt.Columns.Add("Thông báo");
            dt.Rows.Add("Hãy thêm ít nhất 1 cột ánh xạ dữ liệu cho mẫu này.");
            return dt;
        }

        foreach (var col in activeMappings)
        {
            var fieldInfo = FieldCatalog.StudentFields.FirstOrDefault(f => f.Key == col.FieldKey);
            var colTitle = !string.IsNullOrWhiteSpace(col.HeaderLabel)
                ? $"{col.ColumnLetter}: {col.HeaderLabel}"
                : $"{col.ColumnLetter}: {fieldInfo?.DisplayName ?? col.FieldKey}";
            if (dt.Columns.Contains(colTitle))
                colTitle += $" ({Guid.NewGuid().ToString()[..3]})";
            dt.Columns.Add(colTitle);
        }

        var semReport = GradeCalculator.BuildSemesterSynthesis(schoolClass, semester ?? subject?.Semester);
        var filteredStudents = FilterStudents(template.StudentFilterMode, schoolClass, subject, settings);

        int stt = 1;
        int sbd = 1;
        foreach (var st in filteredStudents)
        {
            var grade = subject?.Grades.FirstOrDefault(g => g.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase));
            var semRow = semReport.Rows.FirstOrDefault(r => r.Student.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase));

            var dr = dt.NewRow();
            for (int i = 0; i < activeMappings.Count; i++)
            {
                var val = FieldCatalog.ResolveFieldValue(activeMappings[i].FieldKey, stt, sbd, st, grade, semRow, settings);
                dr[i] = val?.ToString() ?? string.Empty;
            }
            dt.Rows.Add(dr);
            stt++;
            sbd++;
        }

        return dt;
    }

    public static void ExportPopulatedExcel(
        CustomTemplateDefinition template,
        SchoolClass schoolClass,
        SubjectModule? subject,
        string? semester,
        AppSettings settings,
        string outputPath)
    {
        if (string.IsNullOrWhiteSpace(template.TemplateFileBase64))
            throw new InvalidOperationException("Mẫu tùy biến chưa có tệp Excel nền.");

        var bytes = Convert.FromBase64String(template.TemplateFileBase64);
        using var ms = new MemoryStream(bytes);
        using var wb = new XLWorkbook(ms);
        var ws = FindTargetSheet(wb, template.TargetSheetName);

        var filteredStudents = FilterStudents(template.StudentFilterMode, schoolClass, subject, settings);
        var semReport = GradeCalculator.BuildSemesterSynthesis(schoolClass, semester ?? subject?.Semester);

        // 1. Áp dụng các ánh xạ ô cố định (CellMappings) trước khi dịch chuyển dòng hoặc thay thế {{Tag}} có sẵn trên toàn sheet
        foreach (var cm in template.CellMappings)
        {
            if (string.IsNullOrWhiteSpace(cm.CellAddress)) continue;
            try
            {
                var cell = ws.Cell(cm.CellAddress.Trim());
                cell.Value = FieldCatalog.ReplacePlaceholders(cm.TemplateText, schoolClass, subject, semester, filteredStudents.Count, settings);
            }
            catch
            {
                // Bỏ qua nếu tọa độ ô không hợp lệ
            }
        }

        // Quét toàn bộ ô text trong sheet có chứa {{...}} để tự thay thế biến thông tin
        foreach (var cell in ws.CellsUsed())
        {
            if (cell.DataType == XLDataType.Text)
            {
                var txt = cell.GetString();
                if (txt.Contains("{{"))
                {
                    cell.Value = FieldCatalog.ReplacePlaceholders(txt, schoolClass, subject, semester, filteredStudents.Count, settings);
                }
            }
        }

        int startRow = Math.Max(1, template.DataStartRow);
        int sampleRows = Math.Max(1, template.ExistingSampleRowCount);

        // 2. Xóa các dòng dữ liệu mẫu dư thừa nếu file gốc có sẵn nhiều dòng mẫu cũ, chỉ giữ lại đúng 1 dòng mẫu chuẩn (startRow) để nhân bản style!
        if (sampleRows > 1)
        {
            ws.Rows(startRow + 1, startRow + sampleRows - 1).Delete();
        }

        // 3. Nếu danh sách học sinh > 1 và bật chế độ chèn dòng đẩy chân trang xuống:
        int targetCount = filteredStudents.Count;
        if (template.InsertRowsPreservingFooter && targetCount > 1)
        {
            ws.Row(startRow).InsertRowsBelow(targetCount - 1);
            var maxColUsed = Math.Max(26, ws.LastColumnUsed()?.ColumnNumber() ?? 26);

            // Nhân bản style, chiều cao dòng & gộp ô ngang (nếu có, ví dụ cột Họ và tên gộp 2 cột) từ dòng mẫu startRow
            var templateMerges = ws.MergedRanges
                .Where(mr => mr.FirstRow().RowNumber() == startRow && mr.LastRow().RowNumber() == startRow)
                .Select(mr => (FirstCol: mr.FirstColumn().ColumnNumber(), LastCol: mr.LastColumn().ColumnNumber()))
                .ToList();

            var rowHeight = ws.Row(startRow).Height;
            for (int offset = 1; offset < targetCount; offset++)
            {
                int r = startRow + offset;
                ws.Row(r).Height = rowHeight;
                for (int c = 1; c <= maxColUsed; c++)
                {
                    ws.Cell(r, c).Style = ws.Cell(startRow, c).Style;
                }
                foreach (var (fc, lc) in templateMerges)
                {
                    ws.Range(r, fc, r, lc).Merge();
                }
            }
        }

        // 4. Đổ dữ liệu từng học sinh vào các cột đã ánh xạ
        if (targetCount == 0)
        {
            foreach (var colMap in template.ColumnMappings)
            {
                int colNum = XLHelper.GetColumnNumberFromLetter(colMap.ColumnLetter.Trim().ToUpperInvariant());
                ws.Cell(startRow, colNum).Clear(XLClearOptions.Contents);
            }
        }
        else
        {
            for (int i = 0; i < targetCount; i++)
            {
                int rowNum = startRow + i;
                var st = filteredStudents[i];
                var grade = subject?.Grades.FirstOrDefault(g => g.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase));
                var semRow = semReport.Rows.FirstOrDefault(r => r.Student.StudentCode.Equals(st.StudentCode, StringComparison.OrdinalIgnoreCase));

                foreach (var colMap in template.ColumnMappings)
                {
                    if (string.IsNullOrWhiteSpace(colMap.ColumnLetter)) continue;
                    int colNum = XLHelper.GetColumnNumberFromLetter(colMap.ColumnLetter.Trim().ToUpperInvariant());
                    var val = FieldCatalog.ResolveFieldValue(colMap.FieldKey, i + 1, i + 1, st, grade, semRow, settings);
                    var targetCell = ws.Cell(rowNum, colNum);
                    SetCellTypedValue(targetCell, val);
                }
            }
        }

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.FitToPages(1, 1);
        ws.PageSetup.CenterHorizontally = true;
        wb.SaveAs(outputPath);
    }

    private static void SetCellTypedValue(IXLCell cell, object? val)
    {
        switch (val)
        {
            case null:
                cell.Clear(XLClearOptions.Contents);
                break;
            case int iv:
                cell.Value = iv;
                break;
            case double dv:
                cell.Value = dv;
                break;
            default:
                cell.Value = val.ToString() ?? string.Empty;
                break;
        }
    }

    private static List<StudentProfile> FilterStudents(
        string mode,
        SchoolClass schoolClass,
        SubjectModule? subject,
        AppSettings settings)
    {
        return mode switch
        {
            "ActiveOnly" => schoolClass.Students.Where(s => !s.IsWithdrawnOrDropped).ToList(),
            "EligibleOnly" when subject is not null => schoolClass.Students
                .Where(s =>
                {
                    var g = subject.Grades.FirstOrDefault(x => x.StudentCode.Equals(s.StudentCode, StringComparison.OrdinalIgnoreCase));
                    return g is not null && GradeCalculator.IsEligibleForExam(g, s, settings.MinEligibleTestAverage, settings.MaxAllowedAbsencePercent);
                }).ToList(),
            "RetakeOnly" when subject is not null => schoolClass.Students
                .Where(s =>
                {
                    var g = subject.Grades.FirstOrDefault(x => x.StudentCode.Equals(s.StudentCode, StringComparison.OrdinalIgnoreCase));
                    return GradeCalculator.NeedsRetake(g, s);
                }).ToList(),
            _ => schoolClass.Students.ToList()
        };
    }

    private static IXLWorksheet FindTargetSheet(XLWorkbook wb, string? sheetName)
    {
        if (!string.IsNullOrWhiteSpace(sheetName))
        {
            var match = wb.Worksheets.FirstOrDefault(w => w.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
            if (match is not null) return match;
        }
        return wb.Worksheets.First();
    }

    private static (int DataStartRow, int ExistingRows, List<ColumnFieldMapping> Mappings) AutoDetectStructure(IXLWorksheet ws)
    {
        int maxR = Math.Min(25, ws.LastRowUsed()?.RowNumber() ?? 15);
        int maxC = Math.Min(35, ws.LastColumnUsed()?.ColumnNumber() ?? 15);

        int headerRow = -1;
        for (int r = 1; r <= maxR; r++)
        {
            bool hasStt = false;
            bool hasNameOrCode = false;
            for (int c = 1; c <= maxC; c++)
            {
                var txt = ws.Cell(r, c).GetString().Trim();
                if (txt.Equals("TT", StringComparison.OrdinalIgnoreCase) || txt.Equals("STT", StringComparison.OrdinalIgnoreCase))
                    hasStt = true;
                if (txt.Contains("Mã", StringComparison.OrdinalIgnoreCase) || txt.Contains("Họ", StringComparison.OrdinalIgnoreCase))
                    hasNameOrCode = true;
            }
            if (hasStt && hasNameOrCode)
            {
                headerRow = r;
                break;
            }
        }

        if (headerRow < 0)
        {
            return (9, 1,
            [
                new() { ColumnLetter = "A", FieldKey = "STT", HeaderLabel = "STT" },
                new() { ColumnLetter = "B", FieldKey = "StudentCode", HeaderLabel = "Mã SV" },
                new() { ColumnLetter = "C", FieldKey = "FirstName", HeaderLabel = "Họ đệm" },
                new() { ColumnLetter = "D", FieldKey = "LastName", HeaderLabel = "Tên" },
                new() { ColumnLetter = "E", FieldKey = "BirthDate", HeaderLabel = "Ngày sinh" },
                new() { ColumnLetter = "F", FieldKey = "TestAverage", HeaderLabel = "TBKT" },
                new() { ColumnLetter = "G", FieldKey = "Exam1", HeaderLabel = "Điểm thi" },
                new() { ColumnLetter = "H", FieldKey = "Summary1", HeaderLabel = "Điểm TK" }
            ]);
        }

        // Tìm dòng bắt đầu dữ liệu thực tế (dòng có cột A = 1)
        int dataStart = headerRow + 1;
        for (int r = headerRow + 1; r <= Math.Min(headerRow + 5, ws.LastRowUsed()?.RowNumber() ?? headerRow + 1); r++)
        {
            var firstVal = ws.Cell(r, 1).GetString().Trim();
            var secondVal = ws.Cell(r, 2).GetString().Trim();
            // Bỏ qua dòng đánh số thứ tự cột mẫu (1, 2, 3, 4, 5...)
            if (firstVal == "1" && secondVal == "2")
            {
                dataStart = r + 1;
                break;
            }
            if (firstVal == "1")
            {
                dataStart = r;
                break;
            }
        }

        int totalLastRow = ws.LastRowUsed()?.RowNumber() ?? dataStart;
        int existingCount = 0;
        for (int r = dataStart; r <= totalLastRow; r++)
        {
            var c1 = ws.Cell(r, 1).GetString().Trim();
            if (int.TryParse(c1, out _))
                existingCount++;
            else if (existingCount > 0)
                break;
        }
        if (existingCount == 0) existingCount = 1;

        var mappings = new List<ColumnFieldMapping>();
        for (int c = 1; c <= maxC; c++)
        {
            var h1 = ws.Cell(headerRow, c).GetString().Trim();
            var h2 = headerRow + 1 < dataStart ? ws.Cell(headerRow + 1, c).GetString().Trim() : string.Empty;
            var combined = $"{h1} {h2}".Trim();
            if (string.IsNullOrWhiteSpace(combined))
            {
                // Kiểm tra nếu cột ngay trước là "Họ và tên" gộp 2 cột (Họ đệm | Tên)
                var prevH = c > 1 ? ws.Cell(headerRow, c - 1).GetString().Trim() : string.Empty;
                if (prevH.Contains("Họ và tên", StringComparison.OrdinalIgnoreCase) || prevH.Contains("HỌ VÀ TÊN", StringComparison.OrdinalIgnoreCase))
                {
                    mappings.Add(new ColumnFieldMapping
                    {
                        ColumnLetter = XLHelper.GetColumnLetterFromNumber(c),
                        FieldKey = "LastName",
                        HeaderLabel = "Tên"
                    });
                }
                continue;
            }

            var guessedKey = GuessFieldKeyFromHeader(combined, c < maxC && string.IsNullOrWhiteSpace(ws.Cell(headerRow, c + 1).GetString()));
            if (guessedKey is not null)
            {
                mappings.Add(new ColumnFieldMapping
                {
                    ColumnLetter = XLHelper.GetColumnLetterFromNumber(c),
                    FieldKey = guessedKey,
                    HeaderLabel = combined
                });
            }
        }

        return (dataStart, existingCount, mappings);
    }

    private static string? GuessFieldKeyFromHeader(string header, bool nextColEmpty)
    {
        var h = header.ToLowerInvariant();
        if (h is "tt" or "stt") return "STT";
        if (h.Contains("sbd")) return "SBD";
        if (h.Contains("mã sv") || h.Contains("mã số")) return "StudentCode";
        if (h.Contains("họ đệm")) return "FirstName";
        if (h == "tên") return "LastName";
        if (h.Contains("họ và tên")) return nextColEmpty ? "FirstName" : "FullName";
        if (h.Contains("ngày sinh")) return "BirthDate";
        if (h.Contains("năm sinh")) return "BirthYear";
        if (h.Contains("phái") || h.Contains("giới tính")) return "Gender";
        if (h.Contains("dân tộc")) return "Ethnicity";
        if (h.Contains("hộ khẩu")) return "PermanentAddress";
        if (h.Contains("điện thoại")) return "Phone";
        if (h.Contains("hệ tốt nghiệp")) return "GraduationSystem";
        if (h.Contains("số tờ")) return "PaperSheets";
        if (h.Contains("phách")) return "SealCode";
        if (h.Contains("đề số")) return "QuestionCode";
        if (h.Contains("ký tên")) return "Empty";
        if (h.Contains("vắng mặt")) return "AbsencePercent";
        if (h.Contains("đủ điều kiện") || h.Contains("không đủ điều kiện")) return "Eligibility";
        if (h.Contains("viết")) return "WrittenScore";
        if (h.Contains("vấn đáp")) return "OralScore";
        if (h.Contains("hướng dẫn")) return "SupervisorScore";
        if (h.Contains("doanh nghiệp")) return "EnterpriseScore";
        if (h.Contains("trung bình") || h.Contains("tbkt") || h.Contains("điểm tb")) return "TestAverage";
        if (h.Contains("điểm thi")) return "Exam1";
        if (h.Contains("chữ")) return "Exam1Words";
        if (h.Contains("môn học") || h.Contains("mô đun") || h.Contains("tkm") || h.Contains("tổng")) return "Summary1";
        if (h.Contains("tbc học tập")) return "SemesterGpa";
        if (h.Contains("xl học tập")) return "AcademicRank";
        if (h.Contains("ghi chú")) return "GradeNote";
        return null;
    }
}
