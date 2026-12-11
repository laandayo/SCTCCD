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
        Assert.False(string.IsNullOrWhiteSpace(AppMetadata.Version));
    }

    [Fact]
    public void GradeCalculator_CalculatesWeightedTestAverageAndFinalSummaryExact()
    {
        var subject = new SubjectModule
        {
            Name = "Chế biến món ăn Á-Âu",
            TestWeight = 0.4,
            ExamWeight = 0.6
        };

        // Nguyễn Viết Hoàng Anh (File 1): HS1 = 8, HS2 = 7, 8 -> TBKT = (8 + 14 + 16)/5 = 7.6; Thi = 7 -> TKM = 0.4*7.6 + 0.6*7 = 7.24 -> 7.2
        var grade = new StudentSubjectGrade
        {
            StudentCode = "TC10K28A03",
            Mark11 = 8,
            Mark21 = 7,
            Mark22 = 8,
            Exam1 = 7
        };

        GradeCalculator.RecalculateGrade(grade, subject);

        Assert.Equal(7.6, grade.TestAverage);
        Assert.Equal(7.2, grade.Summary1);
        Assert.True(GradeCalculator.IsEligibleForExam(grade));
        Assert.Equal("Bảy phẩy hai", GradeCalculator.ScoreToVietnameseWords(grade.Summary1));
        Assert.Equal("Tám phẩy năm", GradeCalculator.ScoreToVietnameseWords(8.5));
    }

    [Fact]
    public void ExcelImportService_MergesFile3AndFile1ByStudentCodeWithoutLoss()
    {
        var ws = new CohortWorkspace();
        var importer = new ExcelImportService();

        var r3 = importer.ImportCsvText(ws, SampleDataSeeder.SampleFile3K28ACsv, "File3");
        var r1 = importer.ImportCsvText(ws, SampleDataSeeder.SampleFile1K28ACsv, "File1", "Học kỳ II (Năm thứ nhất)");

        Assert.Single(ws.Classes);
        var k28a = ws.Classes[0];
        Assert.Equal(35, k28a.Students.Count);
        Assert.Single(k28a.Subjects);

        var st1 = k28a.Students.First(s => s.StudentCode == "TC10K28A01");
        Assert.Equal("Phạm Tuấn", st1.FirstName);
        Assert.Equal("Anh", st1.LastName);
        Assert.Equal("0829722357", st1.Phone);

        var g1 = k28a.Subjects[0].Grades.First(g => g.StudentCode == "TC10K28A01");
        Assert.Equal(8.0, g1.TestAverage);
        Assert.Equal(8.5, g1.Exam1);
        Assert.Equal(8.3, g1.Summary1);

        Assert.True(r3.ImportedStudents == 35);
        Assert.True(r1.ImportedGradeRecords == 35);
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

        // Kiểm tra xuất sổ điểm tổng hợp 10 Sheet (File 2)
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
            var k28a = ws.Classes[0];
            var subject = k28a.Subjects[0];

            CustomTemplateEngine.ExportPopulatedExcel(tpl, k28a, subject, subject.Semester, new AppSettings(), tempOutPath);
            Assert.True(File.Exists(tempOutPath));

            using var outWb = new XLWorkbook(tempOutPath);
            var outSheet = outWb.Worksheet("PhieuDiem");
            Assert.Contains(k28a.Name, outSheet.Cell("A1").GetString());
            Assert.Equal("TC10K28A01", outSheet.Cell("B4").GetString());
            Assert.Equal(8.3, outSheet.Cell("D4").GetDouble());

            // Có 35 học sinh chèn từ dòng 4 -> dòng chữ ký ban đầu ở C6 được đẩy xuống C40 nguyên vẹn!
            Assert.Equal("CHỮ KÝ TRƯỞNG KHOA", outSheet.Cell(6 + 34, 3).GetString());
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
        Assert.True(GitHubUpdateService.CompareSemanticVersions("v1.2.0", "1.0.0") > 0);
        Assert.Equal(0, GitHubUpdateService.CompareSemanticVersions("v1.0.0", "1.0.0"));

        var fake404Client = new HttpClient(new StubHttpHandler(HttpStatusCode.NotFound, "{}"));
        var svc404 = new GitHubUpdateService(fake404Client);
        var res404 = await svc404.CheckForUpdatesAsync("laandayo", "SCTCCD", "1.0.0");
        Assert.True(res404.HasNoReleasesYet);
        Assert.False(res404.IsUpdateAvailable);

        const string releasePayload = """
        {
          "tag_name": "v1.1.0",
          "name": "SCTCCD v1.1.0",
          "body": "Cập nhật tính năng mẫu biểu",
          "assets": [
            {
              "name": "SCTCCD-Setup-v1.1.0.exe",
              "size": 45000000,
              "browser_download_url": "https://github.com/laandayo/SCTCCD/releases/download/v1.1.0/SCTCCD-Setup-v1.1.0.exe"
            }
          ]
        }
        """;
        var fake200Client = new HttpClient(new StubHttpHandler(HttpStatusCode.OK, releasePayload));
        var svc200 = new GitHubUpdateService(fake200Client);
        var res200 = await svc200.CheckForUpdatesAsync("laandayo", "SCTCCD", "1.0.0");
        Assert.True(res200.IsUpdateAvailable);
        Assert.Equal("1.1.0", res200.LatestVersion);
        Assert.Equal("SCTCCD-Setup-v1.1.0.exe", res200.AssetName);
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
