using System.Data;
using System.Globalization;
using System.IO;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Settings;

namespace SCTCCD.Services;

public sealed class ClassAcademicConductStat
{
    public SchoolClass SchoolClass { get; init; } = new();
    public string DepartmentId { get; init; } = string.Empty;
    public string DepartmentName { get; init; } = "CHƯA PHÂN NGÀNH";
    public string DepartmentShortName { get; init; } = "Chưa phân";
    public string CohortDisplay { get; init; } = string.Empty;
    public int SelectedSemesterNumber { get; init; } = 1;
    public string ConductAcademicYear { get; init; } = string.Empty;
    public int StudentCount { get; init; }

    // Thứ tự 5 mức: [0]=Xuất sắc, [1]=Giỏi (HT)/Tốt (RL), [2]=Khá, [3]=TB, [4]=Yếu
    public int[] AcademicCounts { get; init; } = new int[5];
    public int[] ConductCounts { get; init; } = new int[5];
    public int UnrankedConductCount { get; init; }
}

public static class AcademicConductReportService
{
    private static readonly string[] AcademicLabels = ["Xuất sắc", "Giỏi  ", "Khá", "TB", "Yếu"];
    private static readonly string[] ConductLabels = ["Xuất sắc", "Tốt", "Khá", "TB", "Yếu"];

    private static int BucketToIndex(string? bucket, bool isConduct) => bucket switch
    {
        "Xuất sắc" => 0,
        "Giỏi" when !isConduct => 1,
        "Tốt" when isConduct => 1,
        "Khá" => 2,
        "TB" => 3,
        "Yếu" => 4,
        _ => -1
    };

    public static List<ClassAcademicConductStat> BuildStatsForClasses(
        IReadOnlyList<SchoolClass> selectedClasses,
        CohortWorkspace workspace,
        int? forcedSemesterNumber = null,
        IReadOnlyDictionary<string, int>? perClassSemesterOverrides = null)
    {
        // Index rèn luyện nhanh theo (StudentCode|AcademicYear)
        var conductLookup = new Dictionary<string, ConductRecord>(StringComparer.OrdinalIgnoreCase);
        foreach (var rec in workspace.ConductRecords)
        {
            var key = $"{rec.StudentCode.Trim()}|{ConductAndDepartmentService.NormalizeAcademicYear(rec.AcademicYear)}";
            if (!conductLookup.ContainsKey(key))
                conductLookup[key] = rec;
        }

        var result = new List<ClassAcademicConductStat>();
        foreach (var sc in selectedClasses)
        {
            var dep = ConductAndDepartmentService.FindDepartmentForClass(workspace.Departments, sc.Id);
            int semNum = (perClassSemesterOverrides is not null &&
                          perClassSemesterOverrides.TryGetValue(sc.Id, out var overrideSem) &&
                          overrideSem > 0)
                ? overrideSem
                : (forcedSemesterNumber ?? ConductAndDepartmentService.ResolveLatestNonEmptySemester(sc));
            var semOpt = SemesterCatalog.All.FirstOrDefault(x => x.Number == semNum);
            var semName = semOpt?.CanonicalName ?? $"Học kỳ {semNum}";
            var conductYear = ConductAndDepartmentService.ResolveConductAcademicYearForSemester(sc.AcademicYears, semNum);

            var synthesis = GradeCalculator.BuildSemesterSynthesis(sc, semName);
            var activeRows = synthesis.Rows.Where(r => !r.IsFlaggedDroppedInSemester).ToList();

            var acCounts = new int[5];
            var rlCounts = new int[5];
            int unrankedRl = 0;

            foreach (var row in activeRows)
            {
                var acBucket = ConductAndDepartmentService.NormalizeAcademicBucket(row.AcademicRank);
                int acIdx = BucketToIndex(acBucket, isConduct: false);
                if (acIdx >= 0) acCounts[acIdx]++;

                var key = $"{row.Student.StudentCode.Trim()}|{conductYear}";
                string? rlBucket = null;
                if (conductLookup.TryGetValue(key, out var rec))
                {
                    rlBucket = ConductAndDepartmentService.NormalizeConductBucket(rec.Classification, rec.Score);
                }
                else if (!string.IsNullOrWhiteSpace(row.Student.ConductGrade))
                {
                    rlBucket = ConductAndDepartmentService.NormalizeConductBucket(row.Student.ConductGrade, null);
                }

                int rlIdx = BucketToIndex(rlBucket, isConduct: true);
                if (rlIdx >= 0) rlCounts[rlIdx]++;
                else unrankedRl++;
            }

            result.Add(new ClassAcademicConductStat
            {
                SchoolClass = sc,
                DepartmentId = dep?.Id ?? string.Empty,
                DepartmentName = dep?.Name?.Trim().ToUpperInvariant() is { Length: > 0 } dn ? dn : "CHƯA PHÂN NGÀNH",
                DepartmentShortName = dep?.DisplayShort is { Length: > 0 } ds ? ds : "Chưa phân",
                CohortDisplay = ExtractCohortNumber(sc.CohortLabel, sc.Name),
                SelectedSemesterNumber = semNum,
                ConductAcademicYear = conductYear,
                StudentCount = activeRows.Count,
                AcademicCounts = acCounts,
                ConductCounts = rlCounts,
                UnrankedConductCount = unrankedRl
            });
        }

        return result;
    }

    public static void ExportAcademicConductSummaryWorkbook(
        IReadOnlyList<SchoolClass> selectedClasses,
        CohortWorkspace workspace,
        string outputPath,
        int? forcedSemesterNumber = null,
        AppSettings? settings = null,
        IReadOnlyDictionary<string, int>? perClassSemesterOverrides = null)
    {
        var stats = BuildStatsForClasses(selectedClasses, workspace, forcedSemesterNumber, perClassSemesterOverrides);
        if (stats.Count == 0)
            throw new InvalidOperationException("Chưa có lớp học nào được chọn để xuất báo cáo.");

        var byDepartment = GroupStatsByDepartment(stats, workspace.Departments);

        using var wb = new XLWorkbook();
        wb.Style.Font.FontName = "Times New Roman";
        wb.Style.Font.FontSize = 11;

        foreach (var (depName, depShort, depItems) in byDepartment)
        {
            WriteDepartmentSheet(wb, depShort, depName, depItems);
        }

        WriteSummaryAllDepartmentsSheet(wb, byDepartment);

        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(dir))
            Directory.CreateDirectory(dir);
        wb.SaveAs(outputPath);
    }

    public static List<(string SheetName, GeneratedReportDocument Document)> BuildPrintableDocuments(
        IReadOnlyList<SchoolClass> selectedClasses,
        CohortWorkspace workspace,
        int? forcedSemesterNumber = null,
        AppSettings? settings = null,
        IReadOnlyDictionary<string, int>? perClassSemesterOverrides = null)
    {
        var stats = BuildStatsForClasses(selectedClasses, workspace, forcedSemesterNumber, perClassSemesterOverrides);
        var byDepartment = GroupStatsByDepartment(stats, workspace.Departments);
        var docs = new List<(string, GeneratedReportDocument)>();

        foreach (var (depName, _, depItems) in byDepartment)
        {
            var dt = new DataTable();
            dt.Columns.Add("TT");
            dt.Columns.Add("Lớp");
            dt.Columns.Add("Khóa");
            dt.Columns.Add("SLHS");
            dt.Columns.Add("HT - Loại");
            dt.Columns.Add("HT - SL");
            dt.Columns.Add("HT - %");
            dt.Columns.Add("RL - Loại");
            dt.Columns.Add("RL - SL");
            dt.Columns.Add("RL - %");
            dt.Columns.Add("Ghi chú");

            int totalSlhs = 0;
            var totalAc = new int[5];
            var totalRl = new int[5];

            for (int i = 0; i < depItems.Count; i++)
            {
                var item = depItems[i];
                totalSlhs += item.StudentCount;
                double denom = item.StudentCount > 0 ? item.StudentCount : 1;

                for (int b = 0; b < 5; b++)
                {
                    totalAc[b] += item.AcademicCounts[b];
                    totalRl[b] += item.ConductCounts[b];
                    dt.Rows.Add(
                        b == 0 ? (i + 1).ToString() : "",
                        b == 0 ? item.SchoolClass.Name : "",
                        b == 0 ? item.CohortDisplay : "",
                        b == 0 ? item.StudentCount.ToString() : "",
                        AcademicLabels[b].Trim(),
                        item.AcademicCounts[b],
                        item.StudentCount > 0 ? (item.AcademicCounts[b] * 100.0 / denom).ToString("0.00", CultureInfo.InvariantCulture) : "0",
                        ConductLabels[b],
                        item.ConductCounts[b],
                        item.StudentCount > 0 ? (item.ConductCounts[b] * 100.0 / denom).ToString("0.00", CultureInfo.InvariantCulture) : "0",
                        b == 0 ? $"Kỳ {item.SelectedSemesterNumber} / RL {item.ConductAcademicYear}" : "");
                }

                int sumAc = item.AcademicCounts.Sum();
                int sumRl = item.ConductCounts.Sum();
                dt.Rows.Add(
                    "Cộng", "", "", "", "",
                    sumAc, item.StudentCount > 0 ? (sumAc * 100.0 / denom).ToString("0.00", CultureInfo.InvariantCulture) : "0",
                    "", sumRl, item.StudentCount > 0 ? (sumRl * 100.0 / denom).ToString("0.00", CultureInfo.InvariantCulture) : "0", "");
            }

            dt.Rows.Add("Cộng toàn khoa", "", "", totalSlhs, "", "", "", "", "", "", "");

            docs.Add((depName, new GeneratedReportDocument
            {
                GoverningBody = string.Empty,
                SchoolName = string.Empty,
                ReportTitle = "TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN",
                SubtitleLines = [depName],
                Table = dt,
                FooterNotes = ["Trong đó Kết quả rèn luyện KXL: là những hs bị xóa tên và nhập học muộn"],
                IsLandscape = false
            }));
        }

        // Trang Tổng hợp toàn trường
        var sumDt = new DataTable();
        sumDt.Columns.Add("Khoa / Ngành");
        sumDt.Columns.Add("Số lớp TC");
        sumDt.Columns.Add("Số lớp CĐ");
        sumDt.Columns.Add("Tổng lớp");
        sumDt.Columns.Add("Tổng SLHS");

        foreach (var (depName, depShort, depItems) in byDepartment)
        {
            int tcCount = depItems.Count(x => !IsCollegeClass(x.SchoolClass));
            int cdCount = depItems.Count(x => IsCollegeClass(x.SchoolClass));
            sumDt.Rows.Add(depShort == "Chưa phân" ? depName : depShort, tcCount, cdCount, depItems.Count, depItems.Sum(x => x.StudentCount));
        }

        docs.Add(("TỔNG HỢP", new GeneratedReportDocument
        {
            GoverningBody = string.Empty,
            SchoolName = string.Empty,
            ReportTitle = "TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN (TOÀN TRƯỜNG)",
            SubtitleLines = [$"Tổng số {stats.Count} lớp • {stats.Sum(x => x.StudentCount)} học sinh"],
            Table = sumDt,
            FooterNotes = ["Trong đó Kết quả rèn luyện KÉM / KXL: là những hs bị xóa tên và nhập học muộn"],
            IsLandscape = false
        }));

        return docs;
    }

    private static List<(string DepName, string DepShort, List<ClassAcademicConductStat> Items)> GroupStatsByDepartment(
        List<ClassAcademicConductStat> stats,
        IReadOnlyList<DepartmentGroup> departments)
    {
        var orderMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < departments.Count; i++)
            orderMap[departments[i].Id] = i;

        return stats
            .GroupBy(s => s.DepartmentId, StringComparer.OrdinalIgnoreCase)
            .OrderBy(g => orderMap.TryGetValue(g.Key, out var idx) ? idx : 9999)
            .ThenBy(g => g.First().DepartmentName, StringComparer.OrdinalIgnoreCase)
            .Select(g =>
            {
                var items = g
                    .OrderBy(x => int.TryParse(x.CohortDisplay, out var cn) ? cn : 999)
                    .ThenBy(x => x.SchoolClass.Name, StringComparer.OrdinalIgnoreCase)
                    .ToList();
                return (items[0].DepartmentName, items[0].DepartmentShortName, items);
            })
            .ToList();
    }

    private static void WriteDepartmentSheet(
        XLWorkbook wb,
        string rawSheetName,
        string departmentTitle,
        List<ClassAcademicConductStat> items)
    {
        var safeName = ExcelImportService.MakeUniqueExcelSheetName(wb, rawSheetName);
        var ws = wb.Worksheets.Add(safeName);
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        // Dòng 1..2: Tiêu đề chuẩn File 1
        var titleRange = ws.Range(1, 1, 1, 11);
        titleRange.Merge().Value = "TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN";
        titleRange.Style.Font.Bold = true;
        titleRange.Style.Font.FontSize = 13.5;
        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        titleRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(1).Height = 25;

        var depRange = ws.Range(2, 1, 2, 11);
        depRange.Merge().Value = departmentTitle;
        depRange.Style.Font.Bold = true;
        depRange.Style.Font.FontSize = 12;
        depRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        depRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(2).Height = 22;

        // Dòng 4..5: Header 11 cột A..K
        ws.Range(4, 1, 5, 1).Merge().Value = "TT";
        ws.Range(4, 2, 5, 2).Merge().Value = "Lớp";
        ws.Range(4, 3, 5, 3).Merge().Value = "Khóa";
        ws.Range(4, 4, 5, 4).Merge().Value = "SLHS";
        ws.Range(4, 5, 4, 7).Merge().Value = "Học tập";
        ws.Range(4, 8, 4, 10).Merge().Value = "Rèn luyện";
        ws.Range(4, 11, 5, 11).Merge().Value = "Ghi chú";

        ws.Cell(5, 5).Value = "Loại";
        ws.Cell(5, 6).Value = "SL";
        ws.Cell(5, 7).Value = "%";
        ws.Cell(5, 8).Value = "Loại";
        ws.Cell(5, 9).Value = "SL";
        ws.Cell(5, 10).Value = "%";

        var hdr = ws.Range(4, 1, 5, 11);
        hdr.Style.Font.Bold = true;
        hdr.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        hdr.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        hdr.Style.Alignment.WrapText = true;
        hdr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        hdr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Row(4).Height = 20;
        ws.Row(5).Height = 20;

        int r = 6;
        int totalSlhs = 0;
        var totalAc = new int[5];
        var totalRl = new int[5];

        for (int i = 0; i < items.Count; i++)
        {
            var item = items[i];
            totalSlhs += item.StudentCount;
            double denom = item.StudentCount;

            // Merge dọc 5 dòng đầu cho TT, Lớp, Khóa, SLHS, Ghi chú
            ws.Range(r, 1, r + 4, 1).Merge().Value = i + 1;
            ws.Range(r, 2, r + 4, 2).Merge().Value = item.SchoolClass.Name;
            ws.Range(r, 3, r + 4, 3).Merge().Value = item.CohortDisplay;
            ws.Range(r, 4, r + 4, 4).Merge().Value = item.StudentCount;
            ws.Range(r, 11, r + 4, 11).Merge().Value = item.UnrankedConductCount > 0 ? $"RL KXL: {item.UnrankedConductCount}" : string.Empty;

            ws.Range(r, 1, r + 4, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(r, 2, r + 4, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
            ws.Range(r, 2, r + 4, 2).Style.Alignment.WrapText = true;
            ws.Range(r, 3, r + 4, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(r, 1, r + 4, 11).Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

            for (int b = 0; b < 5; b++)
            {
                int rr = r + b;
                totalAc[b] += item.AcademicCounts[b];
                totalRl[b] += item.ConductCounts[b];

                ws.Cell(rr, 5).Value = AcademicLabels[b];
                ws.Cell(rr, 6).Value = item.AcademicCounts[b];
                ws.Cell(rr, 7).Value = denom > 0 ? Math.Round(item.AcademicCounts[b] * 100.0 / denom, 2) : 0;
                ws.Cell(rr, 7).Style.NumberFormat.Format = "0.##";

                ws.Cell(rr, 8).Value = ConductLabels[b];
                ws.Cell(rr, 9).Value = item.ConductCounts[b];
                ws.Cell(rr, 10).Value = denom > 0 ? Math.Round(item.ConductCounts[b] * 100.0 / denom, 2) : 0;
                ws.Cell(rr, 10).Style.NumberFormat.Format = "0.##";

                ws.Cell(rr, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(rr, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(rr, 9).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Cell(rr, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                ws.Row(rr).Height = 18;
            }

            // Dòng Cộng của lớp
            int sumRow = r + 5;
            ws.Range(sumRow, 1, sumRow, 4).Merge().Value = "Cộng";
            int sumAc = item.AcademicCounts.Sum();
            int sumRl = item.ConductCounts.Sum();
            ws.Cell(sumRow, 6).Value = sumAc;
            ws.Cell(sumRow, 7).Value = denom > 0 ? Math.Round(sumAc * 100.0 / denom, 2) : 0;
            ws.Cell(sumRow, 7).Style.NumberFormat.Format = "0.##";
            ws.Cell(sumRow, 9).Value = sumRl;
            ws.Cell(sumRow, 10).Value = denom > 0 ? Math.Round(sumRl * 100.0 / denom, 2) : 0;
            ws.Cell(sumRow, 10).Style.NumberFormat.Format = "0.##";

            var sumRange = ws.Range(sumRow, 1, sumRow, 11);
            sumRange.Style.Font.Bold = true;
            sumRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            sumRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            ws.Row(sumRow).Height = 19;

            var blockRange = ws.Range(r, 1, sumRow, 11);
            blockRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            blockRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

            r += 6;
        }

        // Dòng Cộng toàn khoa
        ws.Range(r, 1, r, 3).Merge().Value = "Cộng toàn khoa";
        ws.Cell(r, 4).Value = totalSlhs;
        var totalLine = ws.Range(r, 1, r, 11);
        totalLine.Style.Font.Bold = true;
        totalLine.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        totalLine.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        totalLine.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        totalLine.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Row(r).Height = 20;
        r += 2;

        // Bảng tổng hợp cấp Trung cấp của Khoa
        ws.Cell(r, 2).Value = "Trung cấp";
        ws.Cell(r, 2).Style.Font.Bold = true;
        ws.Cell(r, 4).Value = totalSlhs;
        ws.Cell(r, 4).Style.Font.Bold = true;
        ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        r++;

        ws.Range(r, 5, r, 7).Merge().Value = "Học tập";
        ws.Range(r, 8, r, 10).Merge().Value = "Rèn luyện";
        ws.Cell(r + 1, 5).Value = "Loại";
        ws.Cell(r + 1, 6).Value = "SL";
        ws.Cell(r + 1, 7).Value = "%";
        ws.Cell(r + 1, 8).Value = "Loại";
        ws.Cell(r + 1, 9).Value = "SL";
        ws.Cell(r + 1, 10).Value = "%";
        var subHdr = ws.Range(r, 5, r + 1, 10);
        subHdr.Style.Font.Bold = true;
        subHdr.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        subHdr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        subHdr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        r += 2;

        int subStart = r;
        double totalDenom = totalSlhs;
        for (int b = 0; b < 5; b++)
        {
            ws.Cell(r, 5).Value = AcademicLabels[b];
            ws.Cell(r, 6).Value = totalAc[b];
            ws.Cell(r, 7).Value = totalDenom > 0 ? Math.Round(totalAc[b] * 100.0 / totalDenom, 2) : 0;
            ws.Cell(r, 7).Style.NumberFormat.Format = "0.##";

            ws.Cell(r, 8).Value = ConductLabels[b];
            ws.Cell(r, 9).Value = totalRl[b];
            ws.Cell(r, 10).Value = totalDenom > 0 ? Math.Round(totalRl[b] * 100.0 / totalDenom, 2) : 0;
            ws.Cell(r, 10).Style.NumberFormat.Format = "0.##";
            ws.Range(r, 6, r, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(r, 9, r, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            r++;
        }

        ws.Cell(r, 6).Value = totalAc.Sum();
        ws.Cell(r, 7).Value = totalDenom > 0 ? Math.Round(totalAc.Sum() * 100.0 / totalDenom, 2) : 0;
        ws.Cell(r, 7).Style.NumberFormat.Format = "0.##";
        ws.Cell(r, 9).Value = totalRl.Sum();
        ws.Cell(r, 10).Value = totalDenom > 0 ? Math.Round(totalRl.Sum() * 100.0 / totalDenom, 2) : 0;
        ws.Cell(r, 10).Style.NumberFormat.Format = "0.##";
        ws.Range(r, 5, r, 10).Style.Font.Bold = true;
        ws.Range(r, 6, r, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(r, 9, r, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(subStart, 5, r, 10).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        ws.Range(subStart, 5, r, 10).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        r += 2;
        ws.Range(r, 2, r, 11).Merge().Value = "Trong đó Kết quả rèn luyện KXL: là những hs bị xóa tên và nhập học muộn";
        ws.Cell(r, 2).Style.Font.Italic = true;

        ws.Column(1).Width = 5;
        ws.Column(2).Width = 28;
        ws.Column(3).Width = 7;
        ws.Column(4).Width = 7;
        ws.Column(5).Width = 10;
        ws.Column(6).Width = 6.5;
        ws.Column(7).Width = 8.5;
        ws.Column(8).Width = 10;
        ws.Column(9).Width = 6.5;
        ws.Column(10).Width = 8.5;
        ws.Column(11).Width = 14;

        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 1);
        ws.PageSetup.CenterHorizontally = true;
    }

    private static void WriteSummaryAllDepartmentsSheet(
        XLWorkbook wb,
        List<(string DepName, string DepShort, List<ClassAcademicConductStat> Items)> byDepartment)
    {
        var ws = wb.Worksheets.Add("TONG HOP");
        ws.Style.Font.FontName = "Times New Roman";
        ws.Style.Font.FontSize = 11;

        int depCount = byDepartment.Count;
        int totalCol = Math.Max(10, 3 + depCount);

        var titleRange = ws.Range(1, 1, 1, totalCol);
        titleRange.Merge().Value = "TỔNG HỢP KẾT QUẢ HỌC TẬP - RÈN LUYỆN";
        titleRange.Style.Font.Bold = true;
        titleRange.Style.Font.FontSize = 14;
        titleRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        titleRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Row(1).Height = 26;

        // Ma trận số lớp theo từng Khoa
        int r = 3;
        int grandClasses = 0;
        ws.Cell(r, 2).Value = "Chỉ tiêu";
        for (int i = 0; i < depCount; i++)
            ws.Cell(r, 3 + i).Value = byDepartment[i].DepShort;
        ws.Cell(r, 3 + depCount).Value = "Tổng";
        ws.Range(r, 2, r, 3 + depCount).Style.Font.Bold = true;
        ws.Range(r, 2, r, 3 + depCount).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        int totalTc = 0, totalCd = 0;
        ws.Cell(r + 1, 2).Value = "Tổng số lớp TC";
        ws.Cell(r + 2, 2).Value = "Tổng số lớp CĐ";
        ws.Cell(r + 3, 2).Value = "Tổng";

        for (int i = 0; i < depCount; i++)
        {
            var items = byDepartment[i].Items;
            int tc = items.Count(x => !IsCollegeClass(x.SchoolClass));
            int cd = items.Count(x => IsCollegeClass(x.SchoolClass));
            int tot = tc + cd;
            totalTc += tc;
            totalCd += cd;
            grandClasses += tot;

            ws.Cell(r + 1, 3 + i).Value = tc;
            ws.Cell(r + 2, 3 + i).Value = cd > 0 ? cd : string.Empty;
            ws.Cell(r + 3, 3 + i).Value = tot;
        }
        ws.Cell(r + 1, 3 + depCount).Value = totalTc;
        ws.Cell(r + 2, 3 + depCount).Value = totalCd > 0 ? totalCd : string.Empty;
        ws.Cell(r + 3, 3 + depCount).Value = grandClasses;

        var matrixRange = ws.Range(r, 2, r + 3, 3 + depCount);
        matrixRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        matrixRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Range(r + 1, 3, r + 3, 3 + depCount).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(r + 3, 2, r + 3, 3 + depCount).Style.Font.Bold = true;

        // Bảng tổng hợp kết quả toàn trường
        r += 5;
        var allItems = byDepartment.SelectMany(d => d.Items).ToList();
        int totalSlhs = allItems.Sum(x => x.StudentCount);
        var acSum = new int[5];
        var rlSum = new int[5];
        foreach (var item in allItems)
        {
            for (int b = 0; b < 5; b++)
            {
                acSum[b] += item.AcademicCounts[b];
                rlSum[b] += item.ConductCounts[b];
            }
        }

        ws.Cell(r, 2).Value = "Trung cấp";
        ws.Cell(r, 2).Style.Font.Bold = true;
        ws.Cell(r, 4).Value = grandClasses;
        ws.Cell(r, 4).Style.Font.Bold = true;
        ws.Range(r, 5, r, 7).Merge().Value = "Học tập";
        ws.Range(r, 8, r, 10).Merge().Value = "Rèn luyện";
        ws.Cell(r + 1, 5).Value = "Loại";
        ws.Cell(r + 1, 6).Value = "SL";
        ws.Cell(r + 1, 7).Value = "%";
        ws.Cell(r + 1, 8).Value = "Loại";
        ws.Cell(r + 1, 9).Value = "SL";
        ws.Cell(r + 1, 10).Value = "%";
        var sHdr = ws.Range(r, 5, r + 1, 10);
        sHdr.Style.Font.Bold = true;
        sHdr.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        sHdr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        sHdr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        r += 2;
        int dataStart = r;
        double denom = totalSlhs;
        for (int b = 0; b < 5; b++)
        {
            ws.Cell(r, 5).Value = AcademicLabels[b];
            ws.Cell(r, 6).Value = acSum[b];
            ws.Cell(r, 7).Value = denom > 0 ? Math.Round(acSum[b] * 100.0 / denom, 2) : 0;
            ws.Cell(r, 7).Style.NumberFormat.Format = "0.##";

            ws.Cell(r, 8).Value = ConductLabels[b];
            ws.Cell(r, 9).Value = rlSum[b];
            ws.Cell(r, 10).Value = denom > 0 ? Math.Round(rlSum[b] * 100.0 / denom, 2) : 0;
            ws.Cell(r, 10).Style.NumberFormat.Format = "0.##";
            ws.Range(r, 6, r, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            ws.Range(r, 9, r, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            r++;
        }

        ws.Cell(r, 5).Value = "Cộng";
        ws.Cell(r, 6).Value = acSum.Sum();
        ws.Cell(r, 7).Value = denom > 0 ? Math.Round(acSum.Sum() * 100.0 / denom, 2) : 0;
        ws.Cell(r, 7).Style.NumberFormat.Format = "0.##";
        ws.Cell(r, 8).Value = "Cộng";
        ws.Cell(r, 9).Value = rlSum.Sum();
        ws.Cell(r, 10).Value = denom > 0 ? Math.Round(rlSum.Sum() * 100.0 / denom, 2) : 0;
        ws.Cell(r, 10).Style.NumberFormat.Format = "0.##";
        ws.Range(r, 5, r, 10).Style.Font.Bold = true;
        ws.Range(r, 6, r, 7).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(r, 9, r, 10).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(dataStart, 5, r, 10).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        ws.Range(dataStart, 5, r, 10).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

        r += 2;
        ws.Range(r, 2, r, totalCol).Merge().Value = "Trong đó Kết quả rèn luyện KÉM / KXL: là những hs bị xóa tên và nhập học muộn";
        ws.Cell(r, 2).Style.Font.Italic = true;

        ws.Columns(1, totalCol).AdjustToContents(4, 30);
        ws.Column(2).Width = Math.Max(ws.Column(2).Width, 18);
        ws.PageSetup.PaperSize = XLPaperSize.A4Paper;
        ws.PageSetup.PageOrientation = XLPageOrientation.Portrait;
        ws.PageSetup.FitToPages(1, 1);
        ws.PageSetup.CenterHorizontally = true;
    }

    private static string ExtractCohortNumber(string? cohortLabel, string? className)
    {
        var source = !string.IsNullOrWhiteSpace(cohortLabel) ? cohortLabel : className ?? string.Empty;
        var m = System.Text.RegularExpressions.Regex.Match(source, @"\b(\d{2})\b");
        return m.Success ? m.Groups[1].Value : source.Trim();
    }

    private static bool IsCollegeClass(SchoolClass sc)
        => sc.EducationLevel.Contains("Cao đẳng", StringComparison.OrdinalIgnoreCase) ||
           sc.Name.StartsWith("CĐ", StringComparison.OrdinalIgnoreCase) ||
           sc.Name.StartsWith("CD", StringComparison.OrdinalIgnoreCase);
}
