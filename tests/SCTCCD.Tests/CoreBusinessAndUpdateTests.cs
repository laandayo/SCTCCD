using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using ClosedXML.Excel;
using SCTCCD.Models;
using SCTCCD.Services;
using SCTCCD.Settings;
using Xunit;

namespace SCTCCD.Tests;

public class CoreBusinessAndUpdateTests
{
    [Fact]
    public void AppMetadata_ReadsSingleSourceOfTruthFromProps()
    {
        Assert.Equal("SCTCCD", AppMetadata.AppShortCode);
        Assert.Equal("SCTCCD", AppMetadata.GitHubRepo);
        Assert.Equal("laandayo", AppMetadata.GitHubOwner);
        Assert.Matches(@"^\d+\.\d+\.\d+$", AppMetadata.Version);
        Assert.Equal($"v{AppMetadata.Version}", AppMetadata.VersionTag);
    }

    [Fact]
    public void BulkImport_FolderAndMultipleSubjectFiles_IgnoresTempLockFilesAndMergesAllSubjects()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), $"sctccd_bulk_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);

        try
        {
            var fileRoster = Path.Combine(tempDir, "00_DanhSachHocVien_TCTHUDAK28.csv");
            var fileSubA = Path.Combine(tempDir, "01_BangDiem_Access.csv");
            var fileSubB = Path.Combine(tempDir, "02_BangDiem_TinHocVP.csv");
            var fileSubC = Path.Combine(tempDir, "03_BangDiem_LapTrinhCB.csv");
            var lockFile = Path.Combine(tempDir, "~$01_BangDiem_Access.xlsx");

            File.WriteAllText(fileRoster, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, Encoding.UTF8);
            File.WriteAllText(fileSubA, SampleDataSeeder.SampleSubjectGradeAccessTinHocK28ACsv, Encoding.UTF8);
            File.WriteAllText(fileSubB, SampleDataSeeder.SampleSubjectGradeOfficeTinHocK28ACsv, Encoding.UTF8);
            File.WriteAllText(fileSubC, SampleDataSeeder.SampleSubjectGradeProgTinHocK28ACsv, Encoding.UTF8);
            File.WriteAllText(lockFile, "temp-lock-content", Encoding.UTF8);

            // Quét cả thư mục: phải lấy đúng 4 file thật và tự bỏ qua file tạm ~$ của Excel
            var discovered = ExcelImportService.ExpandPathsToExcelFiles([tempDir]);
            Assert.Equal(4, discovered.Count);
            Assert.DoesNotContain(discovered, f => Path.GetFileName(f).StartsWith("~$"));

            var ws = new CohortWorkspace();
            var importer = new ExcelImportService();
            int callbackHits = 0;

            var summary = importer.ImportFiles(ws, [tempDir], perFileProgress: (done, total, _, _) =>
            {
                callbackHits++;
                Assert.Equal(4, total);
                Assert.True(done >= 1 && done <= 4);
            });

            Assert.Equal(4, callbackHits);
            Assert.Single(ws.Classes);
            Assert.Equal("Trung cấp Tin học ứng dụng A khóa 28", ws.Classes[0].Name);
            Assert.Equal(18, ws.Classes[0].Students.Count);
            Assert.Equal(3, ws.Classes[0].Subjects.Count);
            Assert.Equal(18 * 3, summary.ImportedGradeRecords);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
        }
    }

    [Fact]
    public void GradeCalculator_CalculatesWeightedTestAverageAndFinalSummaryExact()
    {
        var subject = new SubjectModule
        {
            Name = "HQT CSDL ACCESS",
            SubjectCode = "D-HQTCSDLACES",
            TestWeight = 0.4,
            ExamWeight = 0.6
        };

        // Nguyễn Đàm Quốc Bảo (TC04K28A01): HS11=7, HS21=8, HS22=7, HS23=7 -> TBKT = (7 + 16 + 14 + 14)/7 = 51/7 = 7.3; Thi1=8 -> TKM = 0.4*7.3 + 0.6*8 = 7.72 -> 7.7
        var grade = new StudentSubjectGrade
        {
            StudentCode = "TC04K28A01",
            Mark11 = 7,
            Mark21 = 8,
            Mark22 = 7,
            Mark23 = 7,
            Exam1 = 8
        };

        GradeCalculator.RecalculateGrade(grade, subject);

        Assert.Equal(7.3, grade.TestAverage);
        Assert.Equal(7.7, grade.Summary1);
        Assert.True(GradeCalculator.IsEligibleForExam(grade));
        Assert.Equal("Bảy phẩy bảy", GradeCalculator.ScoreToVietnameseWords(grade.Summary1));
        Assert.Equal("Tám phẩy năm", GradeCalculator.ScoreToVietnameseWords(8.5));
    }

    [Fact]
    public void ExcelImportService_MergesStudentRosterAnd30ColSubjectGradeInEitherOrder()
    {
        var importer = new ExcelImportService();

        // Thứ tự 1: Nạp Danh sách học viên (Mẫu 1) trước -> Nạp Danh sách điểm môn (Mẫu 2) sau
        var ws1 = new CohortWorkspace();
        importer.ImportCsvText(ws1, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, "DanhSachHocVien");
        importer.ImportCsvText(ws1, SampleDataSeeder.SampleSubjectGradeAccessTinHocK28ACsv, "BangDiemAccess");

        Assert.Single(ws1.Classes);
        var cls1 = ws1.Classes[0];
        Assert.Equal("Trung cấp Tin học ứng dụng A khóa 28", cls1.Name);
        Assert.Equal("TCTHUDAK28", cls1.ClassCode);
        Assert.Equal(18, cls1.Students.Count);
        Assert.Single(cls1.Subjects);
        Assert.Equal("D-HQTCSDLACES", cls1.Subjects[0].SubjectCode);
        Assert.Equal("HQT CSDL ACCESS", cls1.Subjects[0].Name);

        var baoGrade = cls1.Subjects[0].Grades.First(g => g.StudentCode == "TC04K28A01");
        Assert.Equal(7.3, baoGrade.TestAverage);
        Assert.Equal(8.0, baoGrade.Exam1);
        Assert.Equal(7.7, baoGrade.Summary1);
        Assert.Equal("duongthidiu", baoGrade.CreatedBy);

        // Thứ tự 2: Nạp Danh sách điểm môn (Mẫu 2 - mã lớp TCTHUDAK28) trước -> Nạp Danh sách học viên (Mẫu 1) sau
        var ws2 = new CohortWorkspace();
        importer.ImportCsvText(ws2, SampleDataSeeder.SampleSubjectGradeAccessTinHocK28ACsv, "BangDiemAccess");
        importer.ImportCsvText(ws2, SampleDataSeeder.SampleStudentRosterTinHocK28ACsv, "DanhSachHocVien");

        Assert.Single(ws2.Classes);
        Assert.Equal("Trung cấp Tin học ứng dụng A khóa 28", ws2.Classes[0].Name);
        Assert.Equal(18, ws2.Classes[0].Students.Count);
        Assert.Equal("Xã Hòa Trạch, Quảng Trị", ws2.Classes[0].Students.First(s => s.StudentCode == "TC04K28A01").PermanentAddress);
    }

    [Fact]
    public void ExportMultipleSubjectsToSingleExcel_CreatesSeparateSheetPerSubjectAndRoundTrips()
    {
        var ws = new CohortWorkspace();
        SampleDataSeeder.SeedRealisticCohortData(ws);

        // Lớp Trung cấp Tin học ứng dụng A khóa 28 có 3 môn A, B, C: HQT CSDL ACCESS, TIN HỌC VĂN PHÒNG, LẬP TRÌNH CƠ BẢN
        var tinHocClass = ws.Classes.First(c => c.Name.Contains("Tin học ứng dụng", StringComparison.OrdinalIgnoreCase));
        Assert.Equal(3, tinHocClass.Subjects.Count);

        var tempMultiPath = Path.Combine(Path.GetTempPath(), $"sctccd_multi_abc_{Guid.NewGuid():N}.xlsx");
        try
        {
            ExcelImportService.ExportMultipleSubjectsToSingleExcel(
                tinHocClass,
                tinHocClass.Subjects,
                tempMultiPath,
                new AppSettings(),
                MultiSubjectSheetLayout.Standard30ColGradeList,
                includeStudentRosterSheet: false,
                includeSemesterSummarySheet: false);

            Assert.True(File.Exists(tempMultiPath));

            using (var wb = new XLWorkbook(tempMultiPath))
            {
                Assert.Equal(3, wb.Worksheets.Count);
                Assert.Equal("HQT CSDL ACCESS", wb.Worksheets.ElementAt(0).Name);
                Assert.Equal("TIN HỌC VĂN PHÒNG", wb.Worksheets.ElementAt(1).Name);
                Assert.Equal("LẬP TRÌNH CƠ BẢN", wb.Worksheets.ElementAt(2).Name);

                // Kiểm tra tiêu đề chuẩn Mẫu 2 trên từng sheet
                Assert.Contains("BẢNG ĐIỂM MÔN D-HQTCSDLACES-HQT CSDL ACCESS", wb.Worksheet(1).Cell(3, 1).GetString());
                Assert.Contains("BẢNG ĐIỂM MÔN D-THVP-TIN HỌC VĂN PHÒNG", wb.Worksheet(2).Cell(3, 1).GetString());
                Assert.Contains("BẢNG ĐIỂM MÔN D-LTCB-LẬP TRÌNH CƠ BẢN", wb.Worksheet(3).Cell(3, 1).GetString());
            }

            // Kiểm tra đọc ngược lại file Excel 3 sheet vừa xuất vào workspace mới
            var reimportedWs = new CohortWorkspace();
            var importer = new ExcelImportService();
            var res = importer.ImportFiles(reimportedWs, [tempMultiPath]);

            Assert.Single(reimportedWs.Classes);
            Assert.Equal(3, reimportedWs.Classes[0].Subjects.Count);
            Assert.Equal(18 * 3, res.ImportedGradeRecords);
        }
        finally
        {
            if (File.Exists(tempMultiPath)) File.Delete(tempMultiPath);
        }
    }

    [Fact]
    public void SemesterSynthesis_DetectsRetakeStudentsAndBuildsAllFile2Reports()
    {
        var ws = new CohortWorkspace();
        SampleDataSeeder.SeedRealisticCohortData(ws);

        var k29b = ws.Classes.First(c => c.Name.Contains("KHÓA 29", StringComparison.OrdinalIgnoreCase));
        var report = GradeCalculator.BuildSemesterSynthesis(k29b, "Học kì 1 (Năm thứ 1)");

        Assert.Equal(6, report.Subjects.Count);
        Assert.Equal(19, report.TotalCredits);
        Assert.NotEmpty(report.RetakeGroups);
        Assert.Contains(report.RetakeGroups, g => g.Students.Any(s => s.Student.StudentCode == "TC10K29B06"));

        var tempOut = Path.Combine(Path.GetTempPath(), $"sctccd_file2_test_{Guid.NewGuid():N}.xlsx");
        try
        {
            BuiltInReportEngine.ExportAllInOneWorkbookFile2(k29b, "Học kì 1 (Năm thứ 1)", new AppSettings(), tempOut);
            Assert.True(File.Exists(tempOut));

            using var wb = new XLWorkbook(tempOut);
            Assert.Equal(10, wb.Worksheets.Count);
        }
        finally
        {
            if (File.Exists(tempOut)) File.Delete(tempOut);
        }
    }

    [Fact]
    public void CustomTemplateEngine_ImportsTemplateMapsFieldsAndPreservesFooter()
    {
        var tempTplPath = Path.Combine(Path.GetTempPath(), $"custom_tpl_{Guid.NewGuid():N}.xlsx");
        var tempOutPath = Path.Combine(Path.GetTempPath(), $"custom_out_{Guid.NewGuid():N}.xlsx");

        try
        {
            using (var wb = new XLWorkbook())
            {
                var sheet = wb.Worksheets.Add("PhieuDiem");
                sheet.Cell("A1").Value = "Lớp: {{ClassName}}";
                sheet.Cell("A3").Value = "TT";
                sheet.Cell("B3").Value = "Mã SV";
                sheet.Cell("C3").Value = "Họ và tên";
                sheet.Cell("D3").Value = "Điểm tổng kết";
                sheet.Cell("A4").Value = 1;
                sheet.Cell("C6").Value = "CHỮ KÝ TRƯỞNG KHOA";
                wb.SaveAs(tempTplPath);
            }

            var tpl = CustomTemplateEngine.CreateFromExcelFile(tempTplPath, "Mẫu Khoa Tự Tạo");
            tpl.DataStartRow = 4;
            tpl.ExistingSampleRowCount = 1;
            tpl.InsertRowsPreservingFooter = true;
            tpl.ColumnMappings =
            [
                new() { ColumnLetter = "A", FieldKey = "STT" },
                new() { ColumnLetter = "B", FieldKey = "StudentCode" },
                new() { ColumnLetter = "C", FieldKey = "FullName" },
                new() { ColumnLetter = "D", FieldKey = "Summary1" }
            ];

            var ws = new CohortWorkspace();
            SampleDataSeeder.SeedRealisticCohortData(ws);
            var tinHoc = ws.Classes[0]; // 18 học viên
            var subject = tinHoc.Subjects[0]; // HQT CSDL ACCESS

            CustomTemplateEngine.ExportPopulatedExcel(tpl, tinHoc, subject, subject.Semester, new AppSettings(), tempOutPath);
            Assert.True(File.Exists(tempOutPath));

            using var outWb = new XLWorkbook(tempOutPath);
            var outSheet = outWb.Worksheet("PhieuDiem");
            Assert.Contains(tinHoc.Name, outSheet.Cell("A1").GetString());
            Assert.Equal("TC04K28A01", outSheet.Cell("B4").GetString());
            Assert.Equal(7.7, outSheet.Cell("D4").GetDouble());

            // 18 học viên chèn từ dòng 4 -> dòng chữ ký ở C6 được đẩy xuống C23 nguyên vẹn!
            Assert.Equal("CHỮ KÝ TRƯỞNG KHOA", outSheet.Cell(6 + 17, 3).GetString());
        }
        finally
        {
            if (File.Exists(tempTplPath)) File.Delete(tempTplPath);
            if (File.Exists(tempOutPath)) File.Delete(tempOutPath);
        }
    }

    [Fact]
    public async Task GitHubUpdateService_HandlesVersionComparisonAnd404Gracefully()
    {
        Assert.True(GitHubUpdateService.CompareSemanticVersions("v1.3.0", "1.2.0") > 0);
        Assert.Equal(0, GitHubUpdateService.CompareSemanticVersions("v1.2.0", "1.2.0"));

        var fake404Client = new HttpClient(new StubHttpHandler(HttpStatusCode.NotFound, "{}"));
        var svc404 = new GitHubUpdateService(fake404Client);
        var res404 = await svc404.CheckForUpdatesAsync("laandayo", "SCTCCD", "1.2.0");
        Assert.True(res404.HasNoReleasesYet);
        Assert.False(res404.IsUpdateAvailable);

        const string releasePayload = """
        {
          "tag_name": "v1.3.0",
          "name": "SCTCCD v1.3.0",
          "body": "Cập nhật tính năng bulk import",
          "assets": [
            {
              "name": "SCTCCD-Setup-v1.3.0.exe",
              "size": 45000000,
              "browser_download_url": "https://github.com/laandayo/SCTCCD/releases/download/v1.3.0/SCTCCD-Setup-v1.3.0.exe"
            }
          ]
        }
        """;
        var fake200Client = new HttpClient(new StubHttpHandler(HttpStatusCode.OK, releasePayload));
        var svc200 = new GitHubUpdateService(fake200Client);
        var res200 = await svc200.CheckForUpdatesAsync("laandayo", "SCTCCD", "1.2.0");
        Assert.True(res200.IsUpdateAvailable);
        Assert.Equal("1.3.0", res200.LatestVersion);
        Assert.Equal("SCTCCD-Setup-v1.3.0.exe", res200.AssetName);
    }

    private sealed class StubHttpHandler(HttpStatusCode status, string json) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            return Task.FromResult(new HttpResponseMessage(status)
            {
                Content = new StringContent(json, Encoding.UTF8, "application/json")
            });
        }
    }
}
